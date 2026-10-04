from project_paths import result_path
import xlwings as xw
from pathlib import Path
from itertools import product
import csv
import random
import pandas as pd
import math
import threading


# =====================================================
# HELPER: RECALL OLD CSV
# =====================================================

def get_last_completed_run(output_csv):
    """
    Returns last completed run_id from CSV.
    Returns 0 if file doesn't exist.
    """

    output_path = result_path(output_csv)

    if not output_path.exists():
        return 0

    try:
        df = pd.read_csv(output_path)

        if len(df) == 0:
            return 0
        print("len of old csv:", len(df))
        return int(df["run_id"].max())

    except Exception:
        return 0

# =====================================================
# HELPER: SPLIT CELL REFERENCE
# =====================================================

def split_cell_reference(cell_ref):
    """
    Example:
    'Genetic!AF4' -> ('Genetic', 'AF4')
    """
    sheet_name, cell = cell_ref.split("!")
    sheet_name = sheet_name.replace("'", "")
    return sheet_name, cell


# =====================================================
# GENERATOR 1: EXHAUSTIVE MIN/MAX SWEEP
# =====================================================

def generate_param_combinations(parameters):
    """
    Exhaustive parameter sweep.
    Uses every value listed for every parameter.
    """

    parameter_names = list(parameters.keys())
    parameter_cells = [parameters[name][0] for name in parameter_names]
    parameter_values = [parameters[name][1] for name in parameter_names]

    for combo_id, combination in enumerate(product(*parameter_values), start=1):

        combo = {}

        for name, cell, value in zip(parameter_names, parameter_cells, combination):
            combo[name] = (cell, value)

        yield combo_id, combo


# =====================================================
# GENERATOR 2: MONTE CARLO
# =====================================================

def generate_monte_carlo_inputs(
    parameters,
    selected_parameters,
    num_trials=1000,
    distribution="triangular"
):
    """
    Monte Carlo generator.

    parameters format:
    {
        "Parameter Name": ("Sheet!Cell", [min, mean, max])
    }

    selected_parameters:
    [
        "Parameter 1",
        "Parameter 2"
    ]

    distribution:
    - "uniform"
    - "triangular"
    - "normal"
    """

    for trial_id in range(1, num_trials + 1):

        combo = {}

        for name in selected_parameters:

            cell_ref, values = parameters[name]
            min_val, mean_val, max_val = values

            if distribution == "uniform":
                value = random.uniform(min_val, max_val)

            elif distribution == "triangular":
                value = random.triangular(
                    min_val,
                    max_val,
                    mean_val
                )

            elif distribution == "normal":
                std = (max_val - min_val) / 6
                value = random.gauss(mean_val, std)

                # Keep value inside min/max
                value = max(min_val, min(value, max_val))

            else:
                raise ValueError(f"Unknown distribution: {distribution}")

            combo[name] = (cell_ref, value)

        yield trial_id, combo


# =====================================================
# MAIN EXCEL RUNNER
# =====================================================


def run_excel_parameter_analysis(
    parameters,
    mode="sweep",
    selected_parameters=None,
    num_trials=1000,
    distribution="triangular",
    test=True,
    batch_size=10,
    output_csv="full_sweep_results.csv",
    resume=True
):
    # =====================================================
    # STOP FLAG
    # =====================================================

    stop_requested = False

    def listen_for_stop():
        nonlocal stop_requested

        input("\nPress ENTER at any time to safely stop...\n")

        stop_requested = True

    stop_thread = threading.Thread(
        target=listen_for_stop,
        daemon=True
    )

    stop_thread.start()

    # =====================================================
    # FILE PATHS
    # =====================================================

    file_path = Path(__file__).parent / "260508_Use MatrixMultiply.xlsx"
    output_path = result_path(output_csv)

    # =====================================================
    # DETERMINE GENERATOR + TOTAL RUNS
    # =====================================================

    if mode == "sweep":

        generator = generate_param_combinations(parameters)

        parameter_names = list(parameters.keys())

        total_runs = 1

        for name in parameter_names:
            total_runs *= len(parameters[name][1])

    elif mode == "monte_carlo":

        if selected_parameters is None:
            raise ValueError(
                "For Monte Carlo, selected_parameters must be provided."
            )

        generator = generate_monte_carlo_inputs(
            parameters=parameters,
            selected_parameters=selected_parameters,
            num_trials=num_trials,
            distribution=distribution
        )

        parameter_names = selected_parameters

        total_runs = num_trials

    else:
        raise ValueError(
            "mode must be either 'sweep' or 'monte_carlo'."
        )

    # =====================================================
    # TEST MODE
    # =====================================================

    if test:
        total_runs = min(10, total_runs)

    # =====================================================
    # RESUME LOGIC
    # =====================================================

    last_completed_run = 0

    if resume:
        last_completed_run = get_last_completed_run(output_csv)

    print(f"\nResuming from run_id {last_completed_run + 1}")

    remaining_runs = total_runs - last_completed_run

    total_batches = math.ceil(remaining_runs / batch_size)

    # =====================================================
    # OPEN EXCEL
    # =====================================================

    app = xw.App(visible=True, add_book=False)

    wb = app.books.open(str(file_path))

    try:

        # =====================================================
        # FILE MODE
        # =====================================================

        file_mode = "a" if resume and last_completed_run > 0 else "w"

        with open(output_path, mode=file_mode, newline="") as file:

            writer = csv.writer(file)

            header = (
                    ["run_id"]
                    + parameter_names
                    + ["Incremental Cost", "Incremental QALY"]
            )

            # Write header only for new file
            if file_mode == "w":
                writer.writerow(header)

            batch_rows = []
            batch_print_lines = []

            batch_number = 1

            # =====================================================
            # MAIN LOOP
            # =====================================================

            for run_id, combo in generator:

                # =============================================
                # SAFE STOP
                # =============================================

                if stop_requested:

                    print("\nSAFE STOP REQUESTED")

                    if batch_rows:
                        writer.writerows(batch_rows)

                        file.flush()

                        print(
                            f"Saved partial batch with "
                            f"{len(batch_rows)} rows."
                        )

                    print("Program stopped safely.")

                    break

                # Skip already completed runs
                if run_id <= last_completed_run:
                    continue

                # Test mode stop
                if test and run_id > 10:
                    break

                row_values = []

                # =====================================================
                # WRITE PARAMETERS TO EXCEL
                # =====================================================

                for param_name in parameter_names:
                    cell_ref, value = combo[param_name]

                    sheet_name, cell = split_cell_reference(cell_ref)

                    wb.sheets[sheet_name].range(cell).value = value

                    row_values.append(value)

                # =====================================================
                # RECALCULATE EXCEL
                # =====================================================

                wb.app.calculate()

                # =====================================================
                # READ OUTPUTS
                # =====================================================

                incremental_cost = (
                    wb.sheets["Summary"].range("C7").value
                )

                incremental_qaly = (
                    wb.sheets["Summary"].range("I7").value
                )

                # =====================================================
                # STORE ROW
                # =====================================================

                row = (
                        [run_id]
                        + row_values
                        + [incremental_cost, incremental_qaly]
                )

                batch_rows.append(row)

                batch_print_lines.append(
                    f"{run_id}: "
                    f"Incremental Cost = {incremental_cost}, "
                    f"Incremental QALY = {incremental_qaly}"
                )

                # =====================================================
                # SAVE BATCH
                # =====================================================

                if len(batch_rows) >= batch_size:

                    writer.writerows(batch_rows)

                    file.flush()

                    percent_done = int(
                        (run_id / total_runs) * 100
                    )

                    print("-" * 60)

                    print(
                        f"Batch {batch_number} / {total_batches} saved "
                        f"({percent_done}% done)"
                    )

                    print("-" * 60)

                    for line in batch_print_lines:
                        print(line)

                    print("-" * 60)

                    batch_rows = []

                    batch_print_lines = []

                    batch_number += 1

            # =====================================================
            # SAVE REMAINING ROWS
            # =====================================================

            if batch_rows:
                writer.writerows(batch_rows)

                file.flush()

                print("\nSaved remaining rows.")

        print(f"\nResults saved to:\n{output_path}")

    finally:

        wb.close()

        app.quit()

        print("\nExcel closed.")

# --------------------------------
# RUNNING
# --------------------------------

"""

parameters_mc = {
    "Genetic testing cost-Proband":
        ("Genetic!AF4", [12000, 160000, 32000]),

    "ICD implant":
        ("Genetic!AF9", [200000, 296000, 600000]),
}

run_excel_parameter_analysis(
    parameters=parameters_mc,
    mode="monte_carlo",
    selected_parameters=[
        "Genetic testing cost-Proband",
        "ICD implant"
    ],
    num_trials=1000,
    distribution="triangular",
    test=False,
    batch_size=100,
    output_csv="monte_carlo_results.csv"
)

"""

parameters_sweep = {

    "Genetic testing cost-Proband":
        ("Genetic!AF4", [12000, 32000]),

    "Family variant testing":
        ("Genetic!AF5", [2500, 6000]),

    "Beta Balocker":
        ("Genetic!AF8", [800, 1200]),

    "ICD implant":
        ("Genetic!AF9", [200000, 600000]),

    "ICD follow-up":
        ("Genetic!AF10", [2000, 6000]),

    "Discount Rate":
        ("Genetic!AF11", [1, 3]),

    "Relative per Proband":
        ("Genetic!AF1", [1, 10]),

    "Gene positivity rate":
        ("Genetic!AH1", [0.6, 0.9]),

    "Gene false positive rate":
        ("Genetic!AJ1", [0.05, 0.15]),

    "Pretest Probability-Relative":
        ("Genetic!AF2", [0.3, 0.8]),

    "Minor symptom rate":
        ("Genetic!M5", [0, 0.1]),

    "Major symptom rate":
        ("Genetic!N2", [0, 0.016]),

    "Death Rate LQTS Baseline":
        ("Genetic!O2", [0.003, 0.005]),

    "Beta Blocker Effectiveness":
        ("Genetic!N7", [0.3, 0.7]),

    "ICD Effectiveness":
        ("Genetic!N8", [0.7, 0.99]),

    "QALY-Beta block":
        ("Genetic!AI4", [0.95, 0.99]),

    "QALY-ICD":
        ("Genetic!AI5", [0.93, 0.95]),
}

run_excel_parameter_analysis(
    parameters=parameters_sweep,
    mode="sweep",
    test=False,
    batch_size=100,
    output_csv="full_sweep_results_12May26.csv"
)