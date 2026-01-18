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
from drf_spectacular.utils import extend_schema, OpenApiParameter, OpenApiTypes
from rest_framework.decorators import api_view, parser_classes
from rest_framework.parsers import MultiPartParser
from rest_framework.response import Response


@login_required
def dashboard(request):
    """
    Muestra el tablero limpio. 
    Ya no carga datos antiguos. Toda la interacción es vía AJAX.
    """
    # Solo inicializamos el formulario vacío
    form = UploadFileForm()

    # El contexto inicia "vacío" de datos, esperando que el usuario suba algo
    context = {
        "form": form,
        "existe_reporte": False, # Forzamos a que inicie oculto
        "ultima_actualizacion": None
    }
        
    return render(request, "reportes/dashboard.html", context)
    

@extend_schema(
    summary="Subir PDF de Semanas Cotizadas",
    description="Recibe el PDF, genera un UUID y lanza la tarea asíncrona.",
    request={
        'multipart/form-data': {
            'type': 'object',
            'properties': {
                'archivo_pdf': {
                    'type': 'string',
                    'format': 'binary',
                    'description': 'Archivo PDF del IMSS (Max 10MB)'
                }
            },
            'required': ['archivo_pdf']
        }
    },
    responses={202: OpenApiTypes.OBJECT, 400: OpenApiTypes.OBJECT}
)
@api_view(['POST'])
@parser_classes([MultiPartParser])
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


@extend_schema(
    summary="Obtener Resultados JSON",
    parameters=[
        OpenApiParameter(name='uid', description='UUID del reporte', required=True, type=str, location=OpenApiParameter.PATH)
    ],
    responses={200: OpenApiTypes.OBJECT}
)
@api_view(['GET'])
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


@extend_schema(
    summary="Descargar Excel",
    parameters=[
        OpenApiParameter(name='uid', description='UUID del reporte', required=True, type=str, location=OpenApiParameter.PATH)
    ],
    responses={(200, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'): OpenApiTypes.BINARY}
)
@api_view(['GET'])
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