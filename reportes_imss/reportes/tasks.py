from config import celery_app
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
import logging

# Configuramos un logger para ver lo que pasa en la consola de Celery
logger = logging.getLogger(__name__)

@celery_app.task(bind=True)
def procesar_reporte_imss(self):
    """
    Tarea asíncrona que ejecuta el pipeline ETL completo.
    """
    logger.info(f"Task {self.request.id}: 🚀 Iniciando pipeline de análisis...")

    # --- 1. DEFINICIÓN DE RUTAS ---
    base_dir = settings.BASE_DIR
    data_dir = os.path.join(base_dir, "reportes", "data")
    
    files = {
        "pdf_fuente": os.path.join(data_dir, "fuente.pdf"),
        "csv_crudo": os.path.join(data_dir, "tabula_output.csv"),
        "csv_salarios": os.path.join(data_dir, "salarios_limpios.csv"),
        "csv_diario": os.path.join(data_dir, "salarios_diarios.csv"),
        "txt_500_semanas": os.path.join(data_dir, "status_500.txt"),
        "json_resumen": os.path.join(data_dir, "concentracion_mensual_anual.json"),
        "excel_final": os.path.join(data_dir, "final.xlsx")
    }

    try:
        # Ejecutamos los pasos secuencialmente
        step_1_extraction(files)
        step_2_daily_expansion(files)
        step_3_calculations(files)
        step_4_excel_generation(files)
        
        logger.info(f"Task {self.request.id}: ✅ PROCESO COMPLETADO EXITOSAMENTE")
        return {"status": "success", "message": "Reporte generado correctamente"}

    except Exception as e:
        logger.error(f"Task {self.request.id}: ❌ Error: {str(e)}")
        # Importante: Re-lanzar el error para que Celery sepa que falló
        raise e


# ==========================================
# FUNCIONES AUXILIARES (Lógica extraída)
# ==========================================

def step_1_extraction(files):
    logger.info("--> [1/4] Extrayendo datos del PDF...")
    
    tabula.convert_into(
        files["pdf_fuente"], 
        files["csv_crudo"], 
        output_format="csv", 
        pages='all', 
        silent=True
    )

    record_of_records = []
    records = []
    current_employer = None
    
    with open(files["csv_crudo"], "r", encoding="utf-8") as file:
        reader = csv.reader(file)
        all_rows = list(reader)

        # Sanity Check
        es_valido = False
        for row in all_rows[:40]:
            texto_linea = " ".join(row).upper()
            if "SEGURO SOCIAL" in texto_linea or "SEMANAS COTIZADAS" in texto_linea or "NOMBRE DEL PATRÓN" in texto_linea:
                es_valido = True
                break
        
        if not es_valido:
            if os.path.exists(files["csv_crudo"]): os.remove(files["csv_crudo"])
            raise ValueError("El archivo PDF no parece ser un Reporte de Semanas Cotizadas válido.")
        
        # Procesamiento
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

    valid_periods = [p for p in periods if p[1] is not None]
    with open(files["csv_salarios"], "w", encoding="utf-8") as file:
        file.write("EMPLEADOR,INICIO,FIN,SALARIO\n")
        for p in valid_periods:
            emp = p[0].replace(',', '') if p[0] else "Sin Nombre"
            file.write(f"{emp},{p[1].strftime('%Y-%m-%d')},{p[2].strftime('%Y-%m-%d')},{p[3]}\n")

def step_2_daily_expansion(files):
    logger.info("--> [2/4] Generando reporte diario...")
    data = pd.read_csv(files["csv_salarios"])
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
                "DATE": single_date, "EMPLEADOR": empleadores, "SALARIO": salarios, "TOTAL_SALARY": total_salary
            })
        else:
            employment_details.append({
                "DATE": single_date, "EMPLEADOR": "", "SALARIO": "", "TOTAL_SALARY": 0
            })

    report = pd.DataFrame(employment_details)
    report.to_csv(files["csv_diario"], index=False)

    unique_weeks = pd.date_range(data["INICIO"].min(), data["FIN"].max(), freq="W-MON")
    total_weeks_worked = 0
    for week in unique_weeks:
        if not data[(data["INICIO"] <= week) & (data["FIN"] >= week)].empty:
            total_weeks_worked += 1
    
    with open(files["txt_500_semanas"], "w") as file:
        file.write(str(total_weeks_worked >= 500))

def step_3_calculations(files):
    logger.info("--> [3/4] Calculando promedios...")
    
    def days_in_year(year):
        return 366 if calendar.isleap(year) else 365
    
    data = pd.read_csv(files["csv_diario"])
    data["DATE"] = pd.to_datetime(data["DATE"], errors="coerce")
    data = data.dropna(subset=["DATE"]).reset_index(drop=True)

    most_recent_date = data["DATE"].max()
    hoy_menos_1750_dias = most_recent_date - dt.timedelta(days=1750)

    summary = {"yoy_summary": {most_recent_date.year: {"resumen_mensual": {}}}}
    current_year = most_recent_date.year
    current_month = most_recent_date.month
    
    accumulators = {
        "salario_mes": 0.0, "dias_mes": 0, "salario_anual": 0.0, "dias_anual": 0,
        "total_dias": 0, "dias_conservacion": 0, "dias_promedio_1750": 0, "salario_promedio_1750": 0.0,
        "promedio_1750_mensual": 0, "promedio_1750_anual": 0
    }

    for row in data.iloc[::-1].itertuples(index=True):
        if summary["yoy_summary"].get(row.DATE.year) is None:
            summary["yoy_summary"][current_year].update({
                "dias_del_anio": days_in_year(current_year),
                "dias_trabajados": accumulators["dias_anual"],
                "salario_promedio_del_anio": round(accumulators["salario_anual"] / accumulators["dias_anual"], 2) if accumulators["dias_anual"] else 0,
                "dias_que_aportan_al_promedio": accumulators["promedio_1750_anual"]
            })
            summary["yoy_summary"][row.DATE.year] = {"resumen_mensual": {}}
            accumulators["salario_anual"] = 0.0
            accumulators["dias_anual"] = 0
            accumulators["promedio_1750_anual"] = 0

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

    summary.update({
        "conservacion_de_derechos": accumulators["dias_conservacion"] / 7 > 52,
        "semanas_conservacion_de_derechos": int(accumulators["dias_conservacion"] / 7),
        "salario_promedio": int(accumulators["salario_promedio_1750"] / accumulators["dias_promedio_1750"]) if accumulators["dias_promedio_1750"] else 0,
        "semanas_acumuladas": int(accumulators["total_dias"] / 7),
        "derecho_a_pension": int(accumulators["total_dias"] / 7) > 500
    })

    with open(files["json_resumen"], "w", encoding='utf-8') as f:
        json.dump(summary, f, ensure_ascii=False, indent=2)

def step_4_excel_generation(files):
    logger.info("--> [4/4] Generando Excel final...")
    df = pd.read_csv(files["csv_diario"])
    df.columns = [c.strip().upper() for c in df.columns]
    df["DATE"] = pd.to_datetime(df["DATE"], errors="coerce")
    df["TOTAL_SALARY"] = pd.to_numeric(df["TOTAL_SALARY"], errors="coerce").fillna(0)
    df["TOTAL_SALARY_ROUND"] = df["TOTAL_SALARY"].round(2)
    df = df.sort_values("DATE", ascending=False).reset_index(drop=True)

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

    df_out = pd.DataFrame(periodos)
    with pd.ExcelWriter(files["excel_final"], engine="openpyxl", datetime_format="DD/MM/YYYY") as writer:
        df_out.to_excel(writer, index=False, sheet_name="PERIODOS", columns=["INICIO DEL PERIODO", "FIN DEL PERIODO", "SALARIO"])
        ws = writer.book["PERIODOS"]
        ws.insert_cols(3); ws["C1"] = "DIAS DEL PERIODO"
        ws.insert_cols(5); ws["E1"] = "TOTAL"
        for r in range(2, ws.max_row + 1):
            ws[f"C{r}"].value = f"=(B{r}-A{r})+1"
            ws[f"E{r}"].value = f"=C{r}*D{r}"
        for cell in ws["D"][1:] + ws["E"][1:]: cell.number_format = numbers.FORMAT_NUMBER_00
        for col_idx in range(1, 6): ws.column_dimensions[get_column_letter(col_idx)].width = 20