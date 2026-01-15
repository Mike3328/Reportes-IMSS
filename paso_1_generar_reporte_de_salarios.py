import csv
import tabula
from datetime import datetime, timedelta


def parse_csv(file_path):
    record_of_records = []
    records = []
    current_employer = None
    with open(file_path, "r", encoding="utf-8") as file:
        reader = csv.reader(file)
        for row in reader:
            if row and row[0].startswith("Nombre del patrón"):
                if current_employer is not None:
                    record_of_records.append(records)
                    records = []
                current_employer = row[1]
            elif row and row[0] in [
                "ALTA",
                "REINGRESO",
                "BAJA",
                "MODIFICACION DE SALARIO",
            ]:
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
        record_of_records.append(records)
    return record_of_records


def calculate_periods(employers):
    periods = []
    start_date = None
    end_date = None

    for set_of_records in employers:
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
    return periods


def generate_output(periods, output_file):
    periods = [
        period for period in periods if period[1] is not None
    ]  # Ensure no NoneType in start_date
    output = "EMPLEADOR,INICIO,FIN,SALARIO\n"
    for period in periods:
        employer, start_date, end_date, salary = period
        output += f"{employer.replace(',', '')},{start_date.strftime('%Y-%m-%d')},{end_date.strftime('%Y-%m-%d')},{salary}\n"

    with open(output_file, "w", encoding="utf-8") as file:
        file.write(output)


# Main script
source_file = "reportes/fuente.pdf"
file_path = "reportes/crudo.csv"
output_file = "reportes/lista_de_salarios.csv"

# convert PDF into CSV file
tabula.convert_into(source_file, file_path, output_format="csv", pages='all')


records = parse_csv(file_path)
periods = calculate_periods(records)

generate_output(periods, output_file)