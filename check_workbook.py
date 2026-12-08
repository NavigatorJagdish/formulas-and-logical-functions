from pathlib import Path
from openpyxl import load_workbook

path = Path(__file__).with_name("Logical Functions & Lookup.xlsx")
formulas = load_workbook(path, read_only=True)
results = load_workbook(path, read_only=True, data_only=True)
try:
    cases = [
        ("Q4", "H18", "VLOOKUP", "Finance"),
        ("Q5", "F18", "VLOOKUP", 0.10),
        ("Q7", "F18", "INDEX", 72000),
        ("Q8", "E18", "XLOOKUP", "IT"),
    ]
    for sheet, address, function, expected in cases:
        formula = formulas[sheet][address].value
        actual = results[sheet][address].value
        assert function in formula and actual == expected, (sheet, address, formula, actual)
        print(f"{sheet} {address}: {actual}")
finally:
    formulas.close()
    results.close()
