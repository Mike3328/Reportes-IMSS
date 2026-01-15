from django import forms
import os

class UploadFileForm(forms.Form):
    archivo_pdf = forms.FileField(
        label="Selecciona el reporte de semanas cotizadas (PDF)",
        # AGREGAMOS 'required': True AQUÍ ABAJO 
        widget=forms.ClearableFileInput(attrs={
            'class': 'form-control', 
            'accept': '.pdf',
            'required': True 
        })
    )

    def clean_archivo_pdf(self):
        """Validación de seguridad para el archivo."""
        archivo = self.cleaned_data.get('archivo_pdf')

        # El 'if archivo' es clave: Si el usuario no subió nada (None),
        # no entramos a revisar tamaño ni extensión, evitando errores falsos.
        if archivo:
            # 1. Validar extensión
            nombre, extension = os.path.splitext(archivo.name)
            if extension.lower() != '.pdf':
                raise forms.ValidationError("❌ Solo se permiten archivos PDF.")

            # 2. Validar tamaño (Ejemplo: Máximo 10 MB)
            limit_mb = 10
            if archivo.size > limit_mb * 1024 * 1024:
                raise forms.ValidationError(f"❌ El archivo es muy pesado (Máx {limit_mb}MB).")

        return archivo