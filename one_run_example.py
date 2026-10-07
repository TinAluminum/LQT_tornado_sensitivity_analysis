"""Run one scenario through Excel, using the sensitivity script's mean inputs.

Run this file directly. Requires Microsoft Excel and xlwings.
The original workbook is closed without saving input changes.
"""

import ast
from pathlib import Path

import xlwings as xw


def load_mean_inputs():
    # Read the dictionary without importing/running the sensitivity analysis.
    source = Path(__file__).with_name("one_way_s_analysis.py")
    tree = ast.parse(source.read_text(encoding="utf-8-sig"))
    for statement in tree.body:
        if isinstance(statement, ast.Assign) and any(
            isinstance(target, ast.Name) and target.id == "parameters_oneway"
            for target in statement.targets
        ):
            parameters = ast.literal_eval(statement.value)
            return {
                name: (cell_ref, values[1])
                for name, (cell_ref, values) in parameters.items()
            }
    raise ValueError("parameters_oneway dictionary was not found")


def run_one_scenario():
    inputs = load_mean_inputs()
    workbook_path = Path(__file__).with_name("261003_Use MatrixMultiply.xlsx")
    with xw.App(visible=True, add_book=False) as app:
        workbook = app.books.open(str(workbook_path))
        try:
            for name, (cell_ref, value) in inputs.items():
                sheet, cell = cell_ref.split("!")
                workbook.sheets[sheet.strip("'")].range(cell).value = value
                print(f"{name}: {cell_ref} = {value}")

            # Excel performs the Markov transitions, costs and QALY calculations.
            app.calculate()
            summary = workbook.sheets["Summary"]
            cost = summary.range("C7").value
            qaly = summary.range("I7").value
            icer = cost / qaly if qaly is not None and abs(qaly) >= 1e-9 else None
            results = {"Incremental Cost": cost, "Incremental QALY": qaly, "ICER": icer}
            print(results)
            return results
        finally:
            workbook.close()


if __name__ == "__main__":
    run_one_scenario()
