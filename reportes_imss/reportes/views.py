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

@login_required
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
            # 1. Limpieza y Guardado físico
            archivo = request.FILES['archivo_pdf']
            ruta_destino = os.path.join(data_dir, "fuente.pdf")
            
            if os.path.exists(ruta_destino):
                os.remove(ruta_destino)
                
            with open(ruta_destino, 'wb+') as destination:
                for chunk in archivo.chunks():
                    destination.write(chunk)
            
            # 2. EJECUCIÓN DEL PIPELINE ETL ⚡
            try:
                # Llamamos al comando maestro. Si el archivo es basura, 
                # el comando lanzará ValueError y caeremos en el 'except'.
                call_command('generar_salarios')
                
                messages.success(request, "✅ Reporte procesado exitosamente. Datos actualizados.")
                
            except Exception as e:
                # Capturamos errores de validación (Sanity Check) o técnicos
                messages.error(request, f"⚠️ Error al procesar: {str(e)}")
            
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
        
        # Guardar archivo
        base_dir = settings.BASE_DIR
        data_dir = os.path.join(base_dir, "reportes", "data")
        if not os.path.exists(data_dir): os.makedirs(data_dir)
        ruta = os.path.join(data_dir, "fuente.pdf")
        if os.path.exists(ruta): os.remove(ruta)

        with open(ruta, 'wb+') as dest:
            for chunk in archivo.chunks(): dest.write(chunk)

        # Disparar Celery
        task = procesar_reporte_imss.delay()

        return JsonResponse({
            "status": "success", 
            "task_id": task.id,
            "message": "Recibido. Procesando en background."
        }, status=202)
    
    return JsonResponse({"status": "error"}, status=405)


# ---------------------------------------------------
# NUEVOS ENDPOINTS DE CONSULTA (GET)
# ---------------------------------------------------

def check_task_status(request, task_id):
    """
    GET /api/status/<task_id>/
    """
    task_result = AsyncResult(task_id)
    
    response = {
        "task_id": task_id,
        "status": task_result.status,
    }

    # Si ya terminó exitosamente, mandamos el resultado
    if task_result.status == 'SUCCESS':
        response["result"] = task_result.result
    
    # 🔥 CORRECCIÓN: Si falló, mandamos la Causa del error (Traceback/Exception)
    elif task_result.status == 'FAILURE':
        # Convertimos la excepción en string para que el JSON la pueda llevar
        response["error"] = str(task_result.result)
        
    return JsonResponse(response)

def get_reporte_json(request):
    """
    GET /api/reporte/json/
    Devuelve el contenido del JSON generado (si existe).
    """
    base_dir = settings.BASE_DIR
    json_path = os.path.join(base_dir, "reportes", "data", "concentracion_mensual_anual.json")
    
    if os.path.exists(json_path):
        with open(json_path, 'r', encoding='utf-8') as f:
            data = json.load(f)
        return JsonResponse(data)
    else:
        return JsonResponse({"error": "El reporte aún no ha sido generado."}, status=404)

def get_reporte_excel(request):
    """
    GET /api/reporte/excel/
    Descarga el archivo Excel final (si existe).
    """
    base_dir = settings.BASE_DIR
    excel_path = os.path.join(base_dir, "reportes", "data", "final.xlsx")
    
    if os.path.exists(excel_path):
        return FileResponse(open(excel_path, 'rb'), as_attachment=True, filename='Calculo_Pension.xlsx')
    else:
        return JsonResponse({"error": "El archivo Excel no existe."}, status=404)