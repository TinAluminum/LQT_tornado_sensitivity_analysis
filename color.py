from project_paths import result_path
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill


# ==========================================
# LOAD CSV
# ==========================================

csv_file = result_path("full_sweep_results_12May26.csv")

df = pd.read_csv(csv_file)

# Save as Excel first
excel_file = result_path("full_sweep_results_12May26.xlsx")

df.to_excel(excel_file, index=False)

# ==========================================
# OPEN EXCEL FILE
# ==========================================

wb = load_workbook(excel_file)
ws = wb.active

# ==========================================
# COLORS
# ==========================================

green_fill = PatternFill(
    start_color="90EE90",
    end_color="90EE90",
    fill_type="solid"
)

red_fill = PatternFill(
    start_color="FF7F7F",
    end_color="FF7F7F",
    fill_type="solid"
)

# ==========================================
# PARAMETER MIN/MAX
# ==========================================

parameters = {
    "Genetic testing cost-Proband": [12000, 32000],
    "Family variant testing": [2500, 6000],
    "Beta Balocker": [800, 1200],
    "ICD implant": [200000, 600000],
    "ICD follow-up": [2000, 6000],
    "Discount Rate": [1, 3],
    "Relative per Proband": [1, 10],
    "Gene positivity rate": [0.6, 0.9],
    "Gene false positive rate": [0.05, 0.15],
    "Pretest Probability-Relative": [0.3, 0.8],
    "Minor symptom rate": [0, 0.1],
    "Major symptom rate": [0, 0.016],
    "Death Rate LQTS Baseline": [0.003, 0.005],
    "Beta Blocker Effectiveness": [0.3, 0.7],
    "ICD Effectiveness": [0.7, 0.99],
    "QALY-Beta block": [0.94, 0.99],
    "QALY-ICD": [0.9, 0.95],
}

# ==========================================
# COLOR CELLS
# ==========================================

header_row = 1

for col in ws.iter_cols(min_row=1, max_row=1):

    header = col[0].value

    if header in parameters:

        min_val = parameters[header][0]
        max_val = parameters[header][1]

        column_letter = col[0].column_letter

        for row in range(2, ws.max_row + 1):

            cell = ws[f"{column_letter}{row}"]

            if cell.value == min_val:
                cell.fill = green_fill

            elif cell.value == max_val:
                cell.fill = red_fill

# ==========================================
# SAVE
# ==========================================

wb.save(excel_file)

print("Finished formatting Excel file.")