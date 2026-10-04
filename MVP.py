from project_paths import result_path
import xlwings as xw
from pathlib import Path
from itertools import product
import csv


def generate_param_combinations(parameters):
    """
    Generator version.
    It does NOT store all combinations in memory.
    It yields one combination at a time.
    """

    parameter_names = list(parameters.keys())
    parameter_cells = [parameters[name][0] for name in parameter_names]
    parameter_values = [parameters[name][1] for name in parameter_names]

    for combo_id, combination in enumerate(product(*parameter_values), start=1):

        combo = {}

        for name, cell, value in zip(parameter_names, parameter_cells, combination):
            combo[name] = (cell, value)

        yield combo_id, combo


def split_cell_reference(cell_ref):
    sheet_name, cell = cell_ref.split("!")
    sheet_name = sheet_name.replace("'", "")
    return sheet_name, cell


def run_excel_parameter_analysis(parameters, test=True):
    file_path = Path(__file__).parent / "260508_Use MatrixMultiply.xlsx"
    output_path = result_path("parameter_analysis_results.csv")

    app = xw.App(visible=True, add_book=False)
    wb = app.books.open(str(file_path))

    parameter_names = list(parameters.keys())

    try:
        with open(output_path, mode="w", newline="") as file:
            writer = csv.writer(file)

            header = (
                ["combination_id"]
                + parameter_names
                + ["Incremental Cost", "Incremental QALY"]
            )

            writer.writerow(header)

            for combo_id, combo in generate_param_combinations(parameters):

                if test and combo_id > 10:
                    break

                # Change parameter values
                row_values = []

                for param_name in parameter_names:
                    cell_ref, value = combo[param_name]
                    sheet_name, cell = split_cell_reference(cell_ref)

                    wb.sheets[sheet_name].range(cell).value = value

                    row_values.append(value)

                # Recalculate Excel workbook
                wb.app.calculate()

                # Read outputs
                incremental_cost = wb.sheets["Summary"].range("C7").value
                incremental_qaly = wb.sheets["Summary"].range("I7").value

                # Save result immediately to CSV
                writer.writerow(
                    [combo_id]
                    + row_values
                    + [incremental_cost, incremental_qaly]
                )

                print(
                    f"{combo_id}: "
                    f"Incremental Cost = {incremental_cost}, "
                    f"Incremental QALY = {incremental_qaly}"
                )

        print(f"\nResults saved to: {output_path}")

    finally:
        input("Press Enter to close Excel...")
        wb.close()
        app.quit()


parameters = {
    "Genetic testing cost-Proband": ("Genetic!AF4", [12000, 32000]),
    "Family variant testing": ("Genetic!AF5", [2500, 6000]),
    "Beta Balocker": ("Genetic!AF8", [800, 1200]),
    "ICD implant": ("Genetic!AF9", [200000, 600000]),
    "ICD follow-up": ("Genetic!AF10", [2000, 6000]),
    "Discount Rate": ("Genetic!AF11", [1, 3]),
    "Relative per Proband": ("Genetic!AF1", [1, 10]),
    "Gene positivity rate": ("Genetic!AH1", [0.6, 0.9]),
    "Gene false positive rate": ("Genetic!AJ1", [0.05, 0.15]),
    "Pretest Probability-Relative": ("Genetic!AF2", [0.3, 0.8]),
    "Minor symptom rate": ("Genetic!M5", [0, 0.1]),
    "Major symptom rate": ("Genetic!N2", [0, 0.016]),
    "Death Rate LQTS Baseline": ("Genetic!O2", [0.003, 0.005]),
    "Beta Blocker Effectiveness": ("Genetic!N7", [0.3, 0.7]),
    "ICD Effectiveness": ("Genetic!N8", [0.7, 0.99]),
    "QALY-Beta block": ("Genetic!AI4", [0.94, 0.99]),
    "QALY-ICD": ("Genetic!AI5", [0.9, 0.95]),
}


run_excel_parameter_analysis(parameters, test=True)
