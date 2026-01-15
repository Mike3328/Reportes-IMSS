from config import celery_app
from django.core.management import call_command
import logging

# Configuramos un logger para ver lo que pasa en la consola de Celery
logger = logging.getLogger(__name__)

@celery_app.task(bind=True)
def procesar_reporte_imss(self, uid):
    """
    Tarea asíncrona que SOLO orquesta.
    Recibe el UID y llama al comando 'generar_salarios' que contiene toda la lógica.
    """
    logger.info(f"Task {self.request.id}: 🚀 Iniciando pipeline para reporte {uid}...")

    try:
        # Django buscará automáticamente 'generar_salarios.py' en management/commands/
        # y le pasará el argumento --uid
        call_command('generar_salarios', uid=str(uid))
        
        logger.info(f"Task {self.request.id}: ✅ PROCESO COMPLETADO para {uid}")
        return {"status": "success", "uid": uid, "message": "Reporte generado correctamente"}

    except Exception as e:
        logger.error(f"Task {self.request.id}: ❌ Error crítico en {uid}: {str(e)}")
        # Re-lanzamos el error para que Celery lo marque como FALLIDO
        raise e