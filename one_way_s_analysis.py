from project_paths import result_path

if __name__ == "__main__":
    print("Loading xlwings and pandas...", flush=True)

import xlwings as xw
import pandas as pd
from pathlib import Path


def split_cell_reference(cell_ref):
    sheet_name, cell = cell_ref.split("!")
    sheet_name = sheet_name.replace("'", "")
    return sheet_name, cell


def run_one_way_sensitivity_analysis(
    parameters,
    input_excel="261003_Use MatrixMultiply.xlsx",
    output_excel="one_way_sensitivity_results.xlsx",
    visible=True
):
    """
    One-way sensitivity analysis.

    For each parameter:
        - set all parameters to mean
        - set selected parameter to min
        - calculate outputs
        - set selected parameter to mean
        - calculate outputs
        - set selected parameter to max
        - calculate outputs

    Output:
        Excel file with two sheets:
        1. Incremental Cost
        2. Incremental QALY
    """

    file_path = Path(__file__).parent / input_excel
    output_path = result_path(output_excel)

    print("Starting Excel...", flush=True)
    app = xw.App(visible=visible, add_book=False)
    print(f"Opening {file_path.name}...", flush=True)
    wb = app.books.open(str(file_path))

    cost_results = []
    qaly_results = []

    try:
        # =====================================================
        # STEP 1: SET ALL PARAMETERS TO MEAN VALUES
        # =====================================================

        print("Setting baseline inputs and calculating...", flush=True)
        for param_name, (cell_ref, values) in parameters.items():
            min_val, mean_val, max_val = values
            sheet_name, cell = split_cell_reference(cell_ref)

            wb.sheets[sheet_name].range(cell).value = mean_val

        wb.app.calculate()

        # =====================================================
        # STEP 2: LOOP THROUGH PARAMETERS ONE AT A TIME
        # =====================================================

        for i, (param_name, (cell_ref, values)) in enumerate(parameters.items(), start=1):

            min_val, mean_val, max_val = values
            sheet_name, cell = split_cell_reference(cell_ref)

            cost_row = {
                "Parameter": param_name
            }

            qaly_row = {
                "Parameter": param_name
            }

            test_values = {
                "Min": min_val,
                "Mean": mean_val,
                "Max": max_val
            }

            print("-" * 60)
            print(f"Running parameter {i} / {len(parameters)}: {param_name}")
            print("-" * 60)

            for label, test_value in test_values.items():

                # Reset all parameters to mean first
                for reset_name, (reset_cell_ref, reset_values) in parameters.items():
                    _, reset_mean, _ = reset_values
                    reset_sheet_name, reset_cell = split_cell_reference(reset_cell_ref)

                    wb.sheets[reset_sheet_name].range(reset_cell).value = reset_mean

                # Change only the selected parameter
                wb.sheets[sheet_name].range(cell).value = test_value

                # Recalculate workbook
                wb.app.calculate()

                # Read outputs
                incremental_cost = wb.sheets["Summary"].range("C7").value
                incremental_qaly = wb.sheets["Summary"].range("I7").value

                cost_row[label] = incremental_cost
                qaly_row[label] = incremental_qaly

                print(
                    f"{label}: "
                    f"value = {test_value}, "
                    f"Incremental Cost = {incremental_cost}, "
                    f"Incremental QALY = {incremental_qaly}"
                )

            cost_results.append(cost_row)
            qaly_results.append(qaly_row)

        # Create input parameter table
        input_parameter_results = []

        for param_name, (cell_ref, values) in parameters.items():
            min_val, mean_val, max_val = values

            input_parameter_results.append({
                "Parameter": param_name,
                "Cell": cell_ref,
                "Min Input": min_val,
                "Mean Input": mean_val,
                "Max Input": max_val
            })

        input_parameter_df = pd.DataFrame(input_parameter_results)



        # =====================================================
        # STEP 3: SAVE RESULTS TO EXCEL
        # =====================================================

        cost_df = pd.DataFrame(cost_results)
        qaly_df = pd.DataFrame(qaly_results)

        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            cost_df.to_excel(
                writer,
                sheet_name="Incremental Cost",
                index=False
            )

            qaly_df.to_excel(
                writer,
                sheet_name="Incremental QALY",
                index=False
            )

            input_parameter_df.to_excel(
                writer,
                sheet_name="Input Parameters",
                index=False
            )
        print("\nOne-way sensitivity analysis finished.")
        print(f"Results saved to:\n{output_path}")

    finally:
        wb.close()
        app.quit()
        print("\nExcel closed.")


# =========================================================
# SET MARKOV CHAIN PARAMETERS HERE
# =========================================================

parameters_oneway = {
    "Genetic testing cost-Proband": ("Genetic!AF4", [10_000, 21_300, 27_000]),
    "Family variant testing": ("Genetic!AF5", [2_000, 3_100, 4_500]),
    "Beta Blocker": ("Genetic!AF8", [800, 1_095, 1_200]),
    "ICD implant": ("Genetic!AF9", [200_000, 296_000, 600_000]),
    "ICD follow-up": ("Genetic!AF10", [2_000, 3_200, 6_000]),
    "Discount Rate": ("Genetic!AF11", [0, 3, 6]),
    "Relative per Proband": ("Genetic!AF1", [2, 4, 20]),
    "Gene positivity rate": ("Genetic!AH1", [0.6, 0.75, 0.9]),
    "Gene false positive rate": ("Genetic!AJ1", [0.05, 0.10, 0.15]),
    "Pretest Probability-Relative": ("Genetic!AF2", [0.3, 0.50, 0.8]),
    "Minor symptom rate": ("Genetic!M2", [0.01, 0.05, 0.1]),
    "Major symptom rate": ("Genetic!N2", [0.001, 0.008, 0.016]),
    "Death Rate LQTS Baseline": ("Genetic!O2", [0.003, 0.004, 0.01]),
    "Beta Blocker Effectiveness": ("Genetic!N7", [0.3, 0.5, 0.7]),
    "ICD Effectiveness": ("Genetic!N8", [0.81, 0.9, 0.99]),
    "QALY-Beta block": ("Genetic!AI4", [0.95, 0.96, 0.97]),
    "QALY-ICD": ("Genetic!AI5", [0.93, 0.94, 0.95]),
}

if __name__ == "__main__":
    run_one_way_sensitivity_analysis(
        parameters=parameters_oneway,
        input_excel="261228_Use MatrixMultiply.xlsx",
        output_excel="261228_one_way_sensitivity_results.xlsx",
        visible=True
    )
