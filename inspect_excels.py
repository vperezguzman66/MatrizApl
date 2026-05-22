from pathlib import Path
from openpyxl import load_workbook

base = Path(r"c:\ProyectosNTT\MatrizApl\Documentos")
files = [
    base / "AplicacionesBanco.xlsx",
    base / "Matriz_de_Conocimientos.xlsx",
]

for file in files:
    print(f"FILE: {file.name}")
    workbook = load_workbook(file, read_only=True, data_only=True)
    print("SHEETS:", workbook.sheetnames)
    for sheet_name in workbook.sheetnames:
        worksheet = workbook[sheet_name]
        print(f"  SHEET: {sheet_name}")
        for index, row in enumerate(worksheet.iter_rows(values_only=True), start=1):
            print(f"    {index}: {row}")
            if index >= 8:
                break
    print("-" * 80)
