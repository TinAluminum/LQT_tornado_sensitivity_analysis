import xlwings as xw
from pathlib import Path

file_path = Path(__file__).parent / "261003_Use MatrixMultiply.xlsx"

app = xw.App(visible=True, add_book=False)
wb = app.books.open(str(file_path))

summary = wb.sheets["Summary"]

print("Summary!C7 =", summary.range("C7").value)
print("Summary!I7 =", summary.range("I7").value)

print("\nNearby Summary cells:")
for cell in ["C6", "C7", "C8", "D7", "I6", "I7", "I8"]:
    print(cell, "=", summary.range(cell).value)

input("Press Enter to close...")
wb.close()
app.quit()