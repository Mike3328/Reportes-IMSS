import datetime as dt
import pandas as pd
import math
import calendar
import json


def days_in_year(year):
    return 366 if calendar.isleap(year) else 365


def _split_empleadores(value):
    """
    Devuelve lista de empleadores.
    - Si es NaN/None -> []
    - Si es str -> split por ","
    - Si es otro tipo -> [str(value)]
    """
    if pd.isna(value):
        return []
    if isinstance(value, str):
        parts = [p.strip() for p in value.split(",") if p.strip() != ""]
        return parts
    return [str(value)]


def _split_salarios(value):
    """
    Devuelve lista de floats de salarios.
    - Si es NaN/None -> []
    - Si es str -> intenta split por coma y castear a float (ignora tokens inválidos)
    - Si es numérico -> [float(value)]
    - Si es otro tipo -> intenta float(value), si falla -> []
    """
    if pd.isna(value):
        return []
    if isinstance(value, str):
        # Permite ';' accidental y espacios
        cleaned = value.replace(";", ",")
        tokens = [t.strip() for t in cleaned.split(",") if t.strip() != ""]
        out = []
        for t in tokens:
            try:
                out.append(float(t))
            except Exception:
                # ignora tokens no numéricos
                pass
        return out
    # numérico o castear
    try:
        return [float(value)]
    except Exception:
        return []


def generate_mothly_report(input_csv: str, report_csv: str, nacimiento: dt.datetime):
    cuando_tendra_60 = nacimiento + dt.timedelta(days=60 * 365.25)  # se conserva si lo usas después

    data = pd.read_csv(input_csv)

    # Asegura DATE como datetime
    data["DATE"] = pd.to_datetime(data["DATE"], errors="coerce")
    data = data.dropna(subset=["DATE"]).reset_index(drop=True)

    # Más reciente / más antigua independiente del orden del CSV
    most_recent_date = data["DATE"].max()
    least_recent_date = data["DATE"].min()

    hoy_menos_1750_dias = most_recent_date - dt.timedelta(days=1750)

    current_date = most_recent_date
    current_year = current_date.year
    current_month = current_date.month

    summary = {
        "yoy_summary": {
            current_year: {
                "resumen_mensual": {},
            },
        },
        "conservacion_de_derechos": False,
    }

    patrones_y_salarios_del_mes = []
    salario_acumulado_del_mes = 0.0
    dias_acumulados_del_mes = 0

    salario_acumulado_anual = 0.0
    dias_acumulados_anual = 0

    dias_trabajados_totales = 0
    dias_para_conservacion_de_derechos = 0
    salario_acumulado_promedio_1750 = 0.0
    conteo_dias_promedio_1750 = 0

    # conteos mensuales/anuales de aportación al promedio 1750
    conteo_dias_promedio_1750_anual = 0
    conteo_dias_promedio_1750_mensual = 0

    # Asegura que exista dias_del_mes para el primer mes
    dias_del_mes = calendar.monthrange(current_year, current_month)[1]

    # Itera del más antiguo al más reciente con iloc[::-1]
    for row in data.iloc[::-1].itertuples(index=True):
        # Cambio de año (cuando pasas a un nuevo 'row.DATE.year')
        if summary["yoy_summary"].get(row.DATE.year) is None:
            # Cierra año anterior
            summary["yoy_summary"][current_year]["dias_del_anio"] = days_in_year(current_year)
            summary["yoy_summary"][current_year]["dias_trabajados"] = dias_acumulados_anual
            summary["yoy_summary"][current_year]["salario_promedio_del_anio"] = (
                round(salario_acumulado_anual / dias_acumulados_anual, 2)
                if dias_acumulados_anual
                else 0
            )
            summary["yoy_summary"][current_year]["dias_que_aportan_al_promedio"] = conteo_dias_promedio_1750_anual

            # Inicializa año nuevo
            summary["yoy_summary"][row.DATE.year] = {
                "resumen_mensual": {},
            }

            salario_acumulado_anual = 0.0
            dias_acumulados_anual = 0
            conteo_dias_promedio_1750_anual = 0

            patrones_y_salarios_anuales = []  # (no se usaba posteriormente, lo dejamos por consistencia)

        # Cambio de mes
        if current_month != row.DATE.month or current_year != row.DATE.year:
            dias_del_mes = calendar.monthrange(current_year, current_month)[1]
            summary["yoy_summary"][current_year]["resumen_mensual"][current_month] = {
                "mes": current_month,
                "dias_del_mes": dias_del_mes,
                "dias_trabajados": dias_acumulados_del_mes,
                "salario_promedio_del_mes": (
                    round(salario_acumulado_del_mes / dias_acumulados_del_mes, 2)
                    if dias_acumulados_del_mes
                    else 0
                ),
                "dias_que_aportan_al_promedio": conteo_dias_promedio_1750_mensual,
                "patrones": patrones_y_salarios_del_mes,
            }
            # Reset mes
            salario_acumulado_del_mes = 0.0
            dias_acumulados_del_mes = 0
            conteo_dias_promedio_1750_mensual = 0
            patrones_y_salarios_del_mes = []

        # Normaliza campos robustamente
        patrones = _split_empleadores(getattr(row, "EMPLEADOR", None))
        salarios_list = _split_salarios(getattr(row, "SALARIO", None))

        # Acumulados (usa TOTAL_SALARY; si viene NaN lo tratamos como 0)
        total_salary = getattr(row, "TOTAL_SALARY", 0)
        try:
            total_salary = float(total_salary)
        except Exception:
            total_salary = 0.0

        salario_acumulado_del_mes += total_salary
        salario_acumulado_anual += total_salary

        # Guarda detalle del día en el mes
        # Nota: guardamos la lista de salarios (ya robusta) y el TOTAL_SALARY del día
        fecha_str = str(row.DATE.date())
        patrones_y_salarios_del_mes.append((fecha_str, patrones, salarios_list, total_salary))

        # Días contados (día trabajado)
        dias_acumulados_anual += 1
        dias_acumulados_del_mes += 1
        dias_trabajados_totales += 1

        # Ventana de 1750 días para conservación y promedio
        if row.DATE > hoy_menos_1750_dias:
            dias_para_conservacion_de_derechos += 1
            conteo_dias_promedio_1750_anual += 1
            conteo_dias_promedio_1750_mensual += 1

        if conteo_dias_promedio_1750 < 1750:
            conteo_dias_promedio_1750 += 1
            salario_acumulado_promedio_1750 += total_salary

        # Avanza punteros de mes/año
        current_month = row.DATE.month
        current_year = row.DATE.year

    # Cierra el último mes
    dias_del_mes = calendar.monthrange(current_year, current_month)[1]
    summary["yoy_summary"][current_year]["resumen_mensual"][current_month] = {
        "mes": current_month,
        "dias_del_mes": dias_del_mes,
        "dias_trabajados": dias_acumulados_del_mes,
        "salario_promedio_del_mes": (
            round(salario_acumulado_del_mes / dias_acumulados_del_mes, 2)
            if dias_acumulados_del_mes
            else 0
        ),
        "dias_que_aportan_al_promedio": conteo_dias_promedio_1750_mensual,
        "patrones": patrones_y_salarios_del_mes,
    }

    # Cierra el último año
    summary["yoy_summary"][current_year]["dias_del_anio"] = days_in_year(current_year)
    summary["yoy_summary"][current_year]["dias_trabajados"] = dias_acumulados_anual
    summary["yoy_summary"][current_year]["salario_promedio_del_anio"] = (
        round(salario_acumulado_anual / dias_acumulados_anual, 2)
        if dias_acumulados_anual
        else 0
    )

    # Resumen global
    summary["conservacion_de_derechos"] = dias_para_conservacion_de_derechos / 7 > 52
    summary["semanas_conservacion_de_derechos"] = int(dias_para_conservacion_de_derechos / 7)

    summary["salario_promedio"] = int(
        salario_acumulado_promedio_1750 / conteo_dias_promedio_1750
    ) if conteo_dias_promedio_1750 else 0
    summary["dias_que_aportan_al_salario_promedio"] = conteo_dias_promedio_1750
    summary["semanas_acumuladas"] = int(dias_trabajados_totales / 7)
    summary["derecho_a_pension"] = int(dias_trabajados_totales / 7) > 500

    return summary


# configuración básica
input_csv = "reportes/lista_por_dia.csv"
report_csv = "reportes/lista_por_mes.csv"
nacimiento = dt.datetime(day=22, month=6, year=1974)

summary = generate_mothly_report(input_csv, report_csv, nacimiento)

with open("reportes/concentracion_mensual_anual.json", "w") as json_file:
    json.dump(summary, json_file, ensure_ascii=False, indent=2)
