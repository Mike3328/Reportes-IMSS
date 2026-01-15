from django.shortcuts import render, redirect
from django.conf import settings
from django.http import FileResponse, Http404
from django.contrib.auth.decorators import login_required
from django.contrib import messages
import os
import json
from .forms import UploadFileForm  # Importamos tu nuevo formulario
from django.core.management import call_command
import datetime
from django.http import JsonResponse
from django.views.decorators.csrf import csrf_exempt
from .tasks import procesar_reporte_imss
from celery.result import AsyncResult
import uuid

@login_required
def dashboard(request):
    """
    Muestra el tablero, maneja la subida, valida y EJECUTA el pipeline.
    """
    base_dir = settings.BASE_DIR
    data_dir = os.path.join(base_dir, "reportes", "data")
    json_path = os.path.join(data_dir, "concentracion_mensual_anual.json")
    
    if not os.path.exists(data_dir):
        os.makedirs(data_dir)

    if request.method == 'POST':
        form = UploadFileForm(request.POST, request.FILES)
        if form.is_valid():
            # 1. Generar UID único para esta ejecución
            report_uid = str(uuid.uuid4())

            # 2. Definir carpeta aislada: /media/reportes/{uid}/
            base_report_dir = os.path.join(settings.MEDIA_ROOT, 'reportes', report_uid)
            if not os.path.exists(base_report_dir):
                os.makedirs(base_report_dir)

            # 3. Guardar el archivo fuente en su carpeta privada
            archivo = request.FILES['archivo_pdf']
            ruta_destino = os.path.join(base_report_dir, "fuente.pdf")
            
            with open(ruta_destino, 'wb+') as destination:
                for chunk in archivo.chunks():
                    destination.write(chunk)
            
            # 4. EJECUCIÓN DEL PIPELINE ETL
            try:
                # Disparamos la tarea de Celery pasando el UID
                # Usamos .delay para que sea asíncrono y no congele el navegador
                procesar_reporte_imss.delay(uid=report_uid)
                
                messages.success(request, f"✅ Reporte recibido (ID: {report_uid}). Procesando en segundo plano...")
                
            except Exception as e:
                messages.error(request, f"⚠️ Error al iniciar proceso: {str(e)}")
            
            return redirect('dashboard')
    else:
        form = UploadFileForm()

    # 3. Renderizado de Datos (Lectura del JSON resultante)
    context = {"form": form}
    
    if os.path.exists(json_path):
        try:
            with open(json_path, 'r', encoding='utf-8') as f:
                data = json.load(f)
            
            # Timestamp para feedback visual
            timestamp = os.path.getmtime(json_path)
            fecha_actualizacion = datetime.datetime.fromtimestamp(timestamp)
            
            context.update({
                "semanas_acumuladas": data.get("semanas_acumuladas", 0),
                "derecho_a_pension": data.get("derecho_a_pension", False),
                "conservacion_derechos": data.get("conservacion_de_derechos", False),
                "salario_promedio": data.get("salario_promedio", 0),
                "semanas_conservacion": data.get("semanas_conservacion_de_derechos", 0),
                "existe_reporte": True,
                "ultima_actualizacion": fecha_actualizacion
            })
        except Exception as e:
            context["error"] = f"Error leyendo datos: {e}"
    else:
        context["existe_reporte"] = False
        
    return render(request, "reportes/dashboard.html", context)

@login_required
def descargar_excel(request):
    """
    Envía el archivo final.xlsx al navegador para su descarga.
    """
    excel_path = os.path.join(settings.BASE_DIR, "reportes", "data", "final.xlsx")
    
    if os.path.exists(excel_path):
        response = FileResponse(open(excel_path, 'rb'), as_attachment=True, filename='Calculo_Pension.xlsx')
        return response
    else:
        raise Http404("El archivo Excel no existe.")
    

@csrf_exempt
def upload_reporte_api(request):
    if request.method == 'POST':
        if 'archivo_pdf' not in request.FILES:
            return JsonResponse({"status": "error", "message": "Falta archivo_pdf"}, status=400)

        archivo = request.FILES['archivo_pdf']
        
        # 1. GENERAR UUID ÚNICO
        report_uid = str(uuid.uuid4())
        
        # 2. CREAR CARPETA AISLADA
        # Usamos MEDIA_ROOT/reportes/<uid>/
        base_dir = os.path.join(settings.MEDIA_ROOT, 'reportes', report_uid)
        if not os.path.exists(base_dir):
            os.makedirs(base_dir)
            
        # 3. GUARDAR EL ARCHIVO CON NOMBRE ESTÁNDAR
        ruta_destino = os.path.join(base_dir, "fuente.pdf")
        
        with open(ruta_destino, 'wb+') as dest:
            for chunk in archivo.chunks():
                dest.write(chunk)

        # 4. DISPARAR CELERY CON EL UID
        # Ya no pasamos rutas, solo el ID. La tarea sabrá dónde buscar.
        task = procesar_reporte_imss.delay(uid=report_uid)

        return JsonResponse({
            "status": "success", 
            "task_id": task.id,
            "report_uid": report_uid,  # Devolvemos el UID al usuario para que pueda consultar después
            "message": "Recibido. Procesando en background."
        }, status=202)
    
    return JsonResponse({"status": "error"}, status=405)


# ---------------------------------------------------
# NUEVOS ENDPOINTS DE CONSULTA (GET)
# ---------------------------------------------------

def check_task_status(request, task_id):
    """
    GET /api/status/<task_id>/
    Permite al Frontend saber si el reporte ya está listo.
    """
    task_result = AsyncResult(task_id)
    
    response = {
        "task_id": task_id,
        "status": task_result.status,
    }

    # Si ya terminó exitosamente
    if task_result.status == 'SUCCESS':
        # task_result.result es lo que retornamos en tasks.py: 
        # {"status": "success", "uid": "...", "message": "..."}
        result_data = task_result.result
        
        # Pasamos el resultado completo al frontend para que tenga el UID
        response["result"] = result_data
    
    # Si falló
    elif task_result.status == 'FAILURE':
        response["error"] = str(task_result.result)
        
    return JsonResponse(response)

def get_reporte_json(request, uid):  # <--- Recibimos el UID de la URL
    """
    GET /api/reporte/<uid>/json/
    Recupera el JSON de resultados desde la carpeta aislada del UUID.
    """
    # 1. Construir la ruta a la carpeta segura del UUID
    base_dir = os.path.join(settings.MEDIA_ROOT, 'reportes', uid)
    json_path = os.path.join(base_dir, "concentracion_mensual_anual.json")
    
    # 2. Verificar existencia y responder
    if os.path.exists(json_path):
        try:
            with open(json_path, 'r', encoding='utf-8') as f:
                data = json.load(f)
            # Agregamos el UID al response para confirmar que es el correcto
            data['report_uid'] = uid 
            return JsonResponse(data)
        except Exception as e:
            return JsonResponse({"error": f"Error leyendo el archivo: {str(e)}"}, status=500)
    else:
        return JsonResponse({
            "error": "Reporte no encontrado o proceso en curso.",
            "uid_solicitado": uid
        }, status=404)

# reportes/views.py

def get_reporte_excel(request, uid):
    """
    GET /api/reporte/<uid>/excel/
    Descarga el archivo 'final.xlsx' generado en la carpeta del UUID.
    """
    # 1. Ruta base aislada
    base_report_dir = os.path.join(settings.MEDIA_ROOT, 'reportes', uid)
    
    # 2. Buscamos 'final.xlsx' (Tu nombre original)
    excel_path = os.path.join(base_report_dir, "final.xlsx")
    
    if os.path.exists(excel_path):
        return FileResponse(
            open(excel_path, 'rb'), 
            as_attachment=True, 
            filename='final.xlsx'  # Se descarga tal cual
        )
    else:
        return JsonResponse({
            "error": "El archivo final.xlsx no existe. Verifica que el proceso haya terminado.",
            "uid_solicitado": uid
        }, status=404)