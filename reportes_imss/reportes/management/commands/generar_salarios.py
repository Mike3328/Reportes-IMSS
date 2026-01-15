from django.core.management.base import BaseCommand
from django.conf import settings
import os
import csv
import json
import math
import calendar
import datetime as dt
from datetime import datetime, timedelta
import pandas as pd
import tabula
from openpyxl.utils import get_column_letter
from openpyxl.styles import numbers

class Command(BaseCommand):
    help = 'Ejecuta el Pipeline completo: PDF -> CSV Diario -> Cálculos -> Excel Final'

    def add_arguments(self, parser):
        # Argumento obligatorio para aislar la ejecución
        parser.add_argument(
            '--uid', 
            type=str, 
            required=True, 
            help='UUID único del reporte para evitar colisiones'
        )
        # Opcional: Si quieres pasar la fecha de nacimiento por comando
        parser.add_argument(
            '--birthdate',
            type=str,
            help='Fecha de nacimiento YYYY-MM-DD'
        )

    # ==========================================
    # PUNTO DE ENTRADA (Manejador principal)
    # ==========================================
    def handle(self, *args, **kwargs):
        uid = kwargs['uid']  # Recibimos el UUID
        self.stdout.write(f"🚀 Iniciando pipeline para reporte {uid}...")

        # --- 1. DEFINICIÓN DE RUTAS DINÁMICAS (Fix del Bug) ---
        # Usamos MEDIA_ROOT para archivos generados, no BASE_DIR (buena práctica Django)
        # Estructura: /media/reportes/<UUID>/
        base_report_dir = os.path.join(settings.MEDIA_ROOT, 'reportes', uid)

        # Crear la carpeta única si no existe (aunque la View ya debería haberlo hecho)
        os.makedirs(base_report_dir, exist_ok=True)
        
        # Mapa de archivos apuntando a la carpeta aislada
        self.files = {
            # Asumimos que la View guardó el PDF aquí con este nombre
            "pdf_fuente": os.path.join(base_report_dir, "fuente.pdf"),
            
            # Todos los temporales viven en la carpeta del UUID
            "csv_crudo": os.path.join(base_report_dir, "tabula_output.csv"),
            "csv_salarios": os.path.join(base_report_dir, "salarios_limpios.csv"),
            "csv_diario": os.path.join(base_report_dir, "salarios_diarios.csv"),
            "txt_500_semanas": os.path.join(base_report_dir, "status_500.txt"),
            "json_resumen": os.path.join(base_report_dir, "concentracion_mensual_anual.json"),
            
            # El Excel final también vive aquí
            "excel_final": os.path.join(base_report_dir, "final.xlsx")
        }
        
        self.stdout.write(f"📂 Trabajando en directorio aislado: {base_report_dir}")
        
        # --- EJECUCIÓN DEL PIPELINE (Sin cambios en la lógica interna) ---
        self.step_1_extraction()     
        self.step_2_daily_expansion()  
        self.step_3_calculations()     
        self.step_4_excel_generation() 
        
        self.stdout.write(self.style.SUCCESS(f"✅ PROCESO {uid} COMPLETADO EXITOSAMENTE"))

    # ==========================================
    # LÓGICA PASO 1: EXTRACCIÓN (PDF -> CSV) + VALIDACIÓN
    # ==========================================
    def step_1_extraction(self):
        self.stdout.write("--> [1/4] Extrayendo datos del PDF...")
        
        # 1. Extracción Física con Tabula
        tabula.convert_into(
            self.files["pdf_fuente"], 
            self.files["csv_crudo"], 
            output_format="csv", 
            pages='all',
            silent=True
        )

        # 2. Parsing y Validación Lógica
        record_of_records = []
        records = []
        current_employer = None
        
        with open(self.files["csv_crudo"], "r", encoding="utf-8") as file:
            reader = csv.reader(file)
            all_rows = list(reader)

            # --- A. VALIDACIÓN DE CONTENIDO (SANITY CHECK NUEVO) ---
            es_valido = False
            for row in all_rows[:40]: # Revisamos primeras 40 lineas
                texto_linea = " ".join(row).upper()
                if "SEGURO SOCIAL" in texto_linea or "SEMANAS COTIZADAS" in texto_linea or "NOMBRE DEL PATRÓN" in texto_linea:
                    es_valido = True
                    break
            
            if not es_valido:
                # Borramos archivos temporales si es inválido
                if os.path.exists(self.files["csv_crudo"]): os.remove(self.files["csv_crudo"])
                msg = "El archivo PDF no parece ser un Reporte de Semanas Cotizadas válido (no encontré encabezados del IMSS)."
                self.stderr.write(self.style.ERROR(f"❌ {msg}"))
                raise ValueError(msg) # Esto disparará la alerta ROJA en la web
            
            self.stdout.write(self.style.SUCCESS("✅ Archivo validado: Estructura IMSS detectada."))
            # -------------------------------------------------------

            # --- B. PROCESAMIENTO DE DATOS (TU LÓGICA ORIGINAL) ---
            for row in all_rows:
                if not row: continue
                
                if row[0].startswith("Nombre del patrón"):
                    if current_employer is not None:
                        record_of_records.append(records)
                        records = []
                    current_employer = row[1] if len(row) > 1 else "Desconocido"
                
                elif row[0] in ["ALTA", "REINGRESO", "BAJA", "MODIFICACION DE SALARIO"]:
                    movement_type = row[0]
                    try:
                        movement_date = datetime.strptime(row[1], "%d/%m/%Y")
                    except ValueError:
                        continue
                    try:
                        salary = float(row[2].replace("$", "").replace(",", ""))
                    except (ValueError, IndexError):
                        salary = 0.0
                    records.append((current_employer, movement_type, movement_date, salary))
            
            if records: record_of_records.append(records)

        # 3. Calcular Periodos
        periods = []
        for set_of_records in record_of_records:
            start_date = None
            end_date = None
            last_record = None
            for record in set_of_records:
                employer, movement_type, movement_date, salary = record
                if last_record is None:
                    if movement_type in ["ALTA", "MODIFICACION DE SALARIO", "REINGRESO"]:
                        start_date = movement_date
                        end_date = datetime.now()
                    elif movement_type == "BAJA":
                        end_date = movement_date
                else:
                    if movement_type in ["REINGRESO", "MODIFICACION DE SALARIO", "ALTA"]:
                        start_date = movement_date
                
                if start_date and end_date:
                    periods.append((employer, start_date, end_date, salary))
                    end_date = start_date - timedelta(days=1)
                last_record = record

        # 4. Generar CSV Intermedio
        valid_periods = [p for p in periods if p[1] is not None]
        with open(self.files["csv_salarios"], "w", encoding="utf-8") as file:
            file.write("EMPLEADOR,INICIO,FIN,SALARIO\n")
            for p in valid_periods:
                emp = p[0].replace(',', '') if p[0] else "Sin Nombre"
                file.write(f"{emp},{p[1].strftime('%Y-%m-%d')},{p[2].strftime('%Y-%m-%d')},{p[3]}\n")

    # ==========================================
    # LÓGICA PASO 2: EXPANSIÓN DIARIA (TU ORIGINAL)
    # ==========================================
    def step_2_daily_expansion(self):
        self.stdout.write("--> [2/4] Generando reporte diario...")
        
        data = pd.read_csv(self.files["csv_salarios"])
        data["INICIO"] = pd.to_datetime(data["INICIO"])
        data["FIN"] = pd.to_datetime(data["FIN"])

        start_date = data["INICIO"].min()
        end_date = datetime.today()
        date_range = pd.date_range(start_date, end_date, freq="D")

        employment_details = []
        for single_date in date_range:
            daily = data[(data["INICIO"] <= single_date) & (data["FIN"] >= single_date)]
            if not daily.empty:
                empleadores = ", ".join(daily["EMPLEADOR"].astype(str).unique())
                salarios = ", ".join(daily["SALARIO"].astype(str))
                total_salary = daily["SALARIO"].sum()
                employment_details.append({
                    "DATE": single_date,
                    "EMPLEADOR": empleadores,
                    "SALARIO": salarios,
                    "TOTAL_SALARY": total_salary
                })
            else:
                employment_details.append({
                    "DATE": single_date, "EMPLEADOR": "", "SALARIO": "", "TOTAL_SALARY": 0
                })

        report = pd.DataFrame(employment_details)
        report.to_csv(self.files["csv_diario"], index=False)

        # Weeks calculation
        unique_weeks = pd.date_range(data["INICIO"].min(), data["FIN"].max(), freq="W-MON")
        total_weeks_worked = 0
        for week in unique_weeks:
            if not data[(data["INICIO"] <= week) & (data["FIN"] >= week)].empty:
                total_weeks_worked += 1
        
        with open(self.files["txt_500_semanas"], "w") as file:
            file.write(str(total_weeks_worked >= 500))

    # ==========================================
    # LÓGICA PASO 3: ESTRUCTURA Y CÁLCULOS (TU ORIGINAL)
    # ==========================================
    def step_3_calculations(self):
        self.stdout.write("--> [3/4] Calculando promedios y conservación de derechos...")
        
        def days_in_year(year):
            return 366 if calendar.isleap(year) else 365
        
        data = pd.read_csv(self.files["csv_diario"])
        data["DATE"] = pd.to_datetime(data["DATE"], errors="coerce")
        data = data.dropna(subset=["DATE"]).reset_index(drop=True)

        most_recent_date = data["DATE"].max()
        hoy_menos_1750_dias = most_recent_date - dt.timedelta(days=1750)

        # Variables de estado
        summary = {"yoy_summary": {most_recent_date.year: {"resumen_mensual": {}}}}
        current_year = most_recent_date.year
        current_month = most_recent_date.month
        
        accumulators = {
            "salario_mes": 0.0, "dias_mes": 0,
            "salario_anual": 0.0, "dias_anual": 0,
            "total_dias": 0, "dias_conservacion": 0,
            "dias_promedio_1750": 0, "salario_promedio_1750": 0.0,
            "promedio_1750_mensual": 0, "promedio_1750_anual": 0
        }

        # Iterar en reverso (reciente -> antiguo)
        for row in data.iloc[::-1].itertuples(index=True):
            # Cambio de año
            if summary["yoy_summary"].get(row.DATE.year) is None:
                # Cerrar año anterior
                summary["yoy_summary"][current_year].update({
                    "dias_del_anio": days_in_year(current_year),
                    "dias_trabajados": accumulators["dias_anual"],
                    "salario_promedio_del_anio": round(accumulators["salario_anual"] / accumulators["dias_anual"], 2) if accumulators["dias_anual"] else 0,
                    "dias_que_aportan_al_promedio": accumulators["promedio_1750_anual"]
                })
                # Reset año
                summary["yoy_summary"][row.DATE.year] = {"resumen_mensual": {}}
                accumulators["salario_anual"] = 0.0
                accumulators["dias_anual"] = 0
                accumulators["promedio_1750_anual"] = 0

            # Cambio de mes
            if current_month != row.DATE.month or current_year != row.DATE.year:
                summary["yoy_summary"][current_year]["resumen_mensual"][current_month] = {
                    "mes": current_month,
                    "dias_del_mes": calendar.monthrange(current_year, current_month)[1],
                    "dias_trabajados": accumulators["dias_mes"],
                    "salario_promedio_del_mes": round(accumulators["salario_mes"] / accumulators["dias_mes"], 2) if accumulators["dias_mes"] else 0,
                    "dias_que_aportan_al_promedio": accumulators["promedio_1750_mensual"],
                    "patrones": [] 
                }
                accumulators["salario_mes"] = 0.0
                accumulators["dias_mes"] = 0
                accumulators["promedio_1750_mensual"] = 0

            # Proceso diario
            total_salary = float(getattr(row, "TOTAL_SALARY", 0) or 0)
            accumulators["salario_mes"] += total_salary
            accumulators["salario_anual"] += total_salary
            accumulators["dias_mes"] += 1
            accumulators["dias_anual"] += 1
            accumulators["total_dias"] += 1

            if row.DATE > hoy_menos_1750_dias:
                accumulators["dias_conservacion"] += 1
                accumulators["promedio_1750_anual"] += 1
                accumulators["promedio_1750_mensual"] += 1
            
            if accumulators["dias_promedio_1750"] < 1750:
                accumulators["dias_promedio_1750"] += 1
                accumulators["salario_promedio_1750"] += total_salary

            current_month = row.DATE.month
            current_year = row.DATE.year

        # Resumen global final
        summary.update({
            "conservacion_de_derechos": accumulators["dias_conservacion"] / 7 > 52,
            "semanas_conservacion_de_derechos": int(accumulators["dias_conservacion"] / 7),
            "salario_promedio": int(accumulators["salario_promedio_1750"] / accumulators["dias_promedio_1750"]) if accumulators["dias_promedio_1750"] else 0,
            "semanas_acumuladas": int(accumulators["total_dias"] / 7),
            "derecho_a_pension": int(accumulators["total_dias"] / 7) > 500
        })

        with open(self.files["json_resumen"], "w") as f:
            json.dump(summary, f, ensure_ascii=False, indent=2)

    # ==========================================
    # LÓGICA PASO 4: EXCEL FINAL CON FÓRMULAS (TU ORIGINAL)
    # ==========================================
    def step_4_excel_generation(self):
        self.stdout.write("--> [4/4] Generando Excel final con fórmulas...")
        
        # Cargar CSV Diario
        df = pd.read_csv(self.files["csv_diario"])
        df.columns = [c.strip().upper() for c in df.columns]
        df["DATE"] = pd.to_datetime(df["DATE"], errors="coerce")
        df["TOTAL_SALARY"] = pd.to_numeric(df["TOTAL_SALARY"], errors="coerce").fillna(0)
        df["TOTAL_SALARY_ROUND"] = df["TOTAL_SALARY"].round(2)
        df = df.sort_values("DATE", ascending=False).reset_index(drop=True)

        # Construir periodos agrupados
        periodos = []
        max_dias = 1750
        dias_restantes = max_dias
        current_salary = None
        period_start = None
        period_end = None
        period_days = 0

        def cerrar_periodo():
            if current_salary is not None and current_salary > 0 and period_start and period_days > 0:
                periodos.append({
                    "INICIO DEL PERIODO": period_end.normalize(),
                    "FIN DEL PERIODO": period_start.normalize(),
                    "SALARIO": float(current_salary)
                })

        for _, row in df.iterrows():
            salary = row["TOTAL_SALARY_ROUND"]
            fecha = row["DATE"]

            if current_salary is None:
                current_salary = salary
                period_start = fecha
                period_end = fecha
                if salary > 0 and dias_restantes > 0:
                    period_days += 1
                    dias_restantes -= 1
                if dias_restantes == 0: break
                continue

            if not math.isclose(salary, current_salary):
                cerrar_periodo()
                current_salary = salary
                period_start = fecha
                period_end = fecha
                period_days = 0
            else:
                period_end = fecha

            if salary > 0 and dias_restantes > 0:
                period_days += 1
                dias_restantes -= 1
            if dias_restantes == 0: break
        
        cerrar_periodo()

        # Exportar a Excel con OpenPyXL
        df_out = pd.DataFrame(periodos)
        path_xlsx = self.files["excel_final"]

        with pd.ExcelWriter(path_xlsx, engine="openpyxl", datetime_format="DD/MM/YYYY") as writer:
            df_out.to_excel(writer, index=False, sheet_name="PERIODOS", columns=["INICIO DEL PERIODO", "FIN DEL PERIODO", "SALARIO"])
            ws = writer.book["PERIODOS"]

            # Insertar Columnas para Fórmulas
            ws.insert_cols(3) # C
            ws["C1"] = "DIAS DEL PERIODO"
            ws.insert_cols(5) # E
            ws["E1"] = "TOTAL"

            for r in range(2, ws.max_row + 1):
                ws[f"C{r}"].value = f"=(B{r}-A{r})+1"
                ws[f"E{r}"].value = f"=C{r}*D{r}"

            # Formatos
            for cell in ws["D"][1:] + ws["E"][1:]:
                cell.number_format = numbers.FORMAT_NUMBER_00
            
            # Ancho de columnas
            for col_idx in range(1, 6):
                ws.column_dimensions[get_column_letter(col_idx)].width = 20