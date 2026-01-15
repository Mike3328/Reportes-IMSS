
import os
import math
import pandas as pd
from openpyxl.utils import get_column_letter

INPUT_CSV = "reportes/lista_por_dia.csv"
OUTPUT_XLSX = "reportes/final.xlsx"
MAX_DIAS = 1750

def cargar_ordenar(path_csv):
    df = pd.read_csv(path_csv)
    df.columns = [c.strip().upper() for c in df.columns]

    requeridas = {"DATE", "TOTAL_SALARY"}
    faltantes = requeridas - set(df.columns)
    if faltantes:
        raise ValueError(f"Faltan columnas requeridas en el CSV: {sorted(faltantes)}")

    # Fechas
    df["DATE"] = pd.to_datetime(df["DATE"], errors="coerce", utc=False)
    df = df.dropna(subset=["DATE"])

    # Numéricos
    df["TOTAL_SALARY"] = pd.to_numeric(df["TOTAL_SALARY"], errors="coerce").fillna(0)
    # Evitar microcambios por flotantes
    df["TOTAL_SALARY_ROUND"] = df["TOTAL_SALARY"].round(2)

    # Orden: más reciente a más antiguo
    df = df.sort_values("DATE", ascending=False).reset_index(drop=True)
    return df

def construir_periodos(df, max_dias=1750):
    """
    Construye períodos desde la fecha más reciente hacia la más antigua.
    Un período es una racha de filas consecutivas con el mismo TOTAL_SALARY_ROUND.
    Solo se cuentan días cuando salary > 0, hasta llegar a max_dias.
    Si el tope cae a mitad de un período, se trunca.
    Devuelve lista de dicts con: newest (fin), oldest (inicio), salario
    """
    periodos = []
    if df.empty:
        return periodos

    dias_restantes = max_dias

    current_salary = None
    period_start = None  # fecha más reciente del período (fin)
    period_end = None    # fecha más antigua del período (inicio)
    period_days = 0      # contador interno de días válidos (>0)

    def cerrar_periodo_for_excel():
        # Exporta sólo períodos con salario > 0 y al menos 1 día contado
        if (
            current_salary is not None
            and current_salary > 0
            and period_start is not None
            and period_end is not None
            and period_days > 0
        ):
            # Swap para exportar: INICIO = más antigua, FIN = más reciente
            periodos.append({
                "INICIO": period_end.normalize(),    # más antigua
                "FIN": period_start.normalize(),     # más reciente
                "SALARIO": float(current_salary),
            })

    for _, row in df.iterrows():
        salary = row["TOTAL_SALARY_ROUND"]
        fecha = row["DATE"]

        if current_salary is None:
            # Primer registro
            current_salary = salary
            period_start = fecha  # más reciente
            period_end = fecha    # más antigua (por ahora igual)
            if salary > 0 and dias_restantes > 0:
                period_days += 1
                dias_restantes -= 1
            if dias_restantes == 0:
                break
            continue

        if not math.isclose(salary, current_salary):
            # Cierra período previo
            cerrar_periodo_for_excel()
            # Nuevo período
            current_salary = salary
            period_start = fecha
            period_end = fecha
            period_days = 0
        else:
            # Mismo salario: extendemos hacia atrás (más antiguo)
            period_end = fecha

        # Contabilizar día si salary > 0
        if salary > 0 and dias_restantes > 0:
            period_days += 1
            dias_restantes -= 1

        if dias_restantes == 0:
            break

    # Cierra el último período si aplica
    cerrar_periodo_for_excel()
    return periodos

def exportar_excel_con_formulas(periodos, path_xlsx):
    """
    Estructura final:
    A: INICIO DEL PERIODO (fecha más antigua, DD/MM/YYYY)
    B: FIN DEL PERIODO (fecha más reciente, DD/MM/YYYY)
    C: DIAS DEL PERIODO = (B - A) + 1
    D: SALARIO
    E: TOTAL = C * D
    """
    os.makedirs(os.path.dirname(path_xlsx), exist_ok=True)

    # DataFrame base (sin días ni total; irán como fórmulas)
    df_out = pd.DataFrame(periodos, columns=["INICIO", "FIN", "SALARIO"])
    df_out.rename(columns={
        "INICIO": "INICIO DEL PERIODO",
        "FIN": "FIN DEL PERIODO",
        "SALARIO": "SALARIO",
    }, inplace=True)

    with pd.ExcelWriter(
        path_xlsx,
        engine="openpyxl",
        datetime_format="DD/MM/YYYY",
        date_format="DD/MM/YYYY",
    ) as writer:
        # Exportamos A, B, D; luego insertaremos C y E para fórmulas
        cols_order = ["INICIO DEL PERIODO", "FIN DEL PERIODO", "SALARIO"]
        df_out.to_excel(writer, index=False, sheet_name="PERIODOS", columns=cols_order)

        ws = writer.book["PERIODOS"]

        # Insertar C (DIAS) y E (TOTAL)
        ws.insert_cols(3)  # nueva columna C
        ws["C1"] = "DIAS DEL PERIODO"
        ws.insert_cols(5)  # nueva columna E
        ws["E1"] = "TOTAL"

        # Rango de filas con datos
        max_row = ws.max_row
        for r in range(2, max_row + 1):
            # C(r) = (B - A) + 1, ahora que A=inicio (antigua) y B=fin (reciente)
            ws[f"C{r}"].value = f"=(B{r}-A{r})+1"
            # E(r) = C * D
            ws[f"E{r}"].value = f"=C{r}*D{r}"

        # Formatos
        from openpyxl.styles import numbers
        date_fmt = "DD/MM/YYYY"

        for col_letter in ("A", "B"):
            for cell in ws[col_letter][1:]:
                cell.number_format = date_fmt

        for col_letter in ("D", "E"):
            for cell in ws[col_letter][1:]:
                cell.number_format = numbers.FORMAT_NUMBER_00

        # Auto ancho simple
        for col_idx in range(1, ws.max_column + 1):
            col_letter = get_column_letter(col_idx)
            max_len = 0
            for cell in ws[col_letter]:
                val = "" if cell.value is None else str(cell.value)
                max_len = max(max_len, len(val))
            ws.column_dimensions[col_letter].width = min(max_len + 2, 40)

def main():
    df = cargar_ordenar(INPUT_CSV)
    periodos = construir_periodos(df, MAX_DIAS)
    exportar_excel_con_formulas(periodos, OUTPUT_XLSX)

    print(f"Períodos exportados: {len(periodos)}")
    print(f"Archivo generado: {OUTPUT_XLSX}")

if __name__ == "__main__":
    main()