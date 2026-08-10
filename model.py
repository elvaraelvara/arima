import pandas as pd
import numpy as np
from dateutil.relativedelta import relativedelta
from pandas.tseries.offsets import MonthEnd
from pmdarima import auto_arima


def ensure_end_of_month(date_value):
    return pd.to_datetime(date_value) + MonthEnd(0)


def generate_forecast_from_excel(
    input_file_path,
    output_file_path,
    threshold=0.05,
    max_iterations=10,
    reduce_data_by=2,
    forecast_horizon=36
):
    input_data = pd.read_excel(input_file_path)

    if "Date" not in input_data.columns:
        raise ValueError("Column 'Date' is required in the Excel file.")

    input_data["Date"] = pd.to_datetime(input_data["Date"], errors="coerce")

    if input_data["Date"].isna().all():
        raise ValueError("Column 'Date' is invalid or could not be parsed.")

    input_data = input_data.sort_values("Date").reset_index(drop=True)

    columns = [col for col in input_data.columns if col != "Date"]

    if len(columns) == 0:
        raise ValueError("No variable columns were found besides 'Date'.")

    forecast_results = []

    for col in columns:
        print(f"\n=== Processing column: {col} ===")

        iteration = 1
        data_length = len(input_data)
        final_forecast_df = None
        continue_iterations = True

        input_data[col] = pd.to_numeric(input_data[col], errors="coerce")

        if input_data[col].isna().all():
            print(f"Column {col} skipped: all values are NA or non-numeric.")
            continue

        cleaned_data_full = input_data.loc[input_data[col].notna(), ["Date", col]].copy()
        if cleaned_data_full.empty:
            print(f"Column {col} skipped: no valid data.")
            continue

        col_last_date = cleaned_data_full["Date"].max()
        forecast_start_date = ensure_end_of_month(col_last_date + relativedelta(months=1))

        while continue_iterations and iteration <= max_iterations:
            if iteration == 1:
                current_data = input_data.copy()
            else:
                new_data_length = data_length - reduce_data_by * (iteration - 1)
                if new_data_length < 12:
                    print("Data length is too short to reduce further.")
                    break
                current_data = input_data.iloc[:new_data_length].copy()
                print(f"Iteration {iteration} - Using {new_data_length} observations")

            current_data[col] = pd.to_numeric(current_data[col], errors="coerce")
            cleaned_data = current_data.loc[current_data[col].notna(), ["Date", col]].copy()

            if len(cleaned_data) < 12:
                print(f"Not enough valid observations for {col}.")
                break

            ts_data = cleaned_data[col].values

            try:
                model = auto_arima(
                    ts_data,
                    seasonal=False,
                    suppress_warnings=True,
                    error_action="ignore",
                    stepwise=True
                )

                forecast, conf_int = model.predict(
                    n_periods=forecast_horizon,
                    return_conf_int=True,
                    alpha=0.05
                )

                forecast_vector = np.array(forecast)

                if len(forecast_vector) >= 2:
                    row_differences = np.abs(np.diff(forecast_vector))
                    max_row_diff = np.max(row_differences)
                    avg_row_diff = np.mean(row_differences)

                    print(
                        f"Iteration {iteration} - "
                        f"Max difference: {round(max_row_diff, 4)} - "
                        f"Average difference: {round(avg_row_diff, 4)}"
                    )

                    if max_row_diff >= threshold or iteration == max_iterations:
                        forecast_dates = [
                            ensure_end_of_month(forecast_start_date + relativedelta(months=i))
                            for i in range(forecast_horizon)
                        ]

                        final_forecast_df = pd.DataFrame({
                            "Date": forecast_dates,
                            "Forecast": forecast_vector,
                            "Lower_95": conf_int[:, 0],
                            "Upper_95": conf_int[:, 1],
                            "Variable": col,
                            "Iteration_Used": iteration
                        })

                        continue_iterations = False
                    else:
                        print("Forecast is too flat, retrying with reduced data...")
                        iteration += 1
                        continue
                else:
                    print("Forecast vector is too short.")
                    break

            except Exception as e:
                print(f"Error processing {col} on iteration {iteration}: {str(e)}")
                break

            iteration += 1

        if final_forecast_df is not None:
            forecast_results.append(final_forecast_df)
            print(f"Final forecast for {col} added.")
        else:
            print(f"No forecast generated for {col}.")

    if len(forecast_results) == 0:
        raise ValueError("No forecasts were successfully generated.")

    forecast_output = pd.concat(forecast_results, ignore_index=True)

    with pd.ExcelWriter(output_file_path, engine="xlsxwriter", datetime_format="yyyy-mm-dd") as writer:
        input_data.to_excel(writer, sheet_name="INPUT_DATA", index=False)
        forecast_output.to_excel(writer, sheet_name="OUTPUT_FORECAST", index=False)

        workbook = writer.book

        header_format = workbook.add_format({
            "bold": True,
            "font_color": "white",
            "bg_color": "#1F4E78",
            "border": 1,
            "align": "center",
            "valign": "vcenter"
        })

        cell_format = workbook.add_format({
            "border": 1,
            "align": "left",
            "valign": "vcenter"
        })

        number_format = workbook.add_format({
            "border": 1,
            "num_format": "0.########",
            "align": "right",
            "valign": "vcenter"
        })

        integer_format = workbook.add_format({
            "border": 1,
            "num_format": "0",
            "align": "center",
            "valign": "vcenter"
        })

        date_format = workbook.add_format({
            "border": 1,
            "num_format": "yyyy-mm-dd hh:mm:ss",
            "align": "center",
            "valign": "vcenter"
        })

        def beautify_sheet(sheet_name, df, date_cols=None, numeric_cols=None, integer_cols=None):
            worksheet = writer.sheets[sheet_name]
            date_cols = date_cols or []
            numeric_cols = numeric_cols or []
            integer_cols = integer_cols or []

            for col_num, value in enumerate(df.columns):
                worksheet.write(0, col_num, value, header_format)

            worksheet.freeze_panes(1, 0)
            worksheet.autofilter(0, 0, len(df), len(df.columns) - 1)

            for idx, col in enumerate(df.columns):
                max_len = max(
                    len(str(col)),
                    df[col].astype(str).map(len).max() if len(df) > 0 else 0
                )
                max_len = min(max_len + 2, 40)

                if col in date_cols:
                    worksheet.set_column(idx, idx, 22, date_format)
                elif col in integer_cols:
                    worksheet.set_column(idx, idx, 14, integer_format)
                elif col in numeric_cols:
                    worksheet.set_column(idx, idx, 16, number_format)
                else:
                    worksheet.set_column(idx, idx, max_len, cell_format)

        beautify_sheet(
            "INPUT_DATA",
            input_data,
            date_cols=["Date"],
            numeric_cols=[c for c in input_data.columns if c != "Date"]
        )

        beautify_sheet(
            "OUTPUT_FORECAST",
            forecast_output,
            date_cols=["Date"],
            numeric_cols=["Forecast", "Lower_95", "Upper_95"],
            integer_cols=["Iteration_Used"]
        )

    print(f"Forecast results saved to: {output_file_path}")
    return output_file_path