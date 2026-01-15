import pandas as pd
from datetime import datetime, timedelta


def generate_employment_report(input_csv, report_csv, result_txt):
    # Load the CSV file
    data = pd.read_csv(input_csv)

    # Convert INICIO and FIN to datetime
    data["INICIO"] = pd.to_datetime(data["INICIO"])
    data["FIN"] = pd.to_datetime(data["FIN"])

    # Generate the full date range from the oldest start date to today
    start_date = data["INICIO"].min()
    end_date = datetime.today()
    date_range = pd.date_range(start_date, end_date, freq="D")

    # Initialize a dataframe for the daily report
    report = pd.DataFrame(date_range, columns=["DATE"])

    # Initialize an empty list to store the employment details
    employment_details = []

    # Calculate employment details for each day
    for single_date in date_range:
        daily_data = data[
            (data["INICIO"] <= single_date) & (data["FIN"] >= single_date)
        ]
        if not daily_data.empty:
            empleadores = ", ".join(daily_data["EMPLEADOR"].astype(str))
            salarios = ", ".join(daily_data["SALARIO"].astype(str))
            total_salary = daily_data["SALARIO"].sum()
            employment_details.append(
                {
                    "DATE": single_date,
                    "EMPLEADOR": empleadores,
                    "SALARIO": salarios,
                    "TOTAL_SALARY": total_salary,
                }
            )
        else:
            employment_details.append(
                {"DATE": single_date, "EMPLEADOR": "", "SALARIO": "", "TOTAL_SALARY": 0}
            )

    # Convert employment details to dataframe
    employment_df = pd.DataFrame(employment_details)

    # Merge the date range with the employment details
    report = report.merge(employment_df, on="DATE", how="left")

    # Save the report to CSV
    report.to_csv(report_csv, index=False)

    # Calculate the total number of unique work weeks
    unique_weeks = pd.date_range(data["INICIO"].min(), data["FIN"].max(), freq="W-MON")
    total_weeks_worked = 0

    for week in unique_weeks:
        if not data[(data["INICIO"] <= week) & (data["FIN"] >= week)].empty:
            total_weeks_worked += 1

    # Determine if the total weeks worked exceed 500
    achieved_500_weeks = total_weeks_worked >= 500

    # Save the result
    with open(result_txt, "w") as file:
        file.write(str(achieved_500_weeks))


# Example usage
input_csv = "reportes/lista_de_salarios.csv"  # replace with the path to your input CSV file
report_csv = "reportes/lista_por_dia.csv"  # replace with the desired path for the report CSV file
result_txt = (
    "reportes/achieved_500_weeks.txt"  # replace with the desired path for the result text file
)

generate_employment_report(input_csv, report_csv, result_txt)

# el bato nació en 22 de junio de 1974
