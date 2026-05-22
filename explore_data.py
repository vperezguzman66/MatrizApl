#!/usr/bin/env python3
from openpyxl import load_workbook
from pathlib import Path

wb = load_workbook(Path('Documentos/AplicacionesBanco.xlsx'), data_only=True, read_only=True)

print('=== HOJAS DISPONIBLES ===')
for sheet in wb.sheetnames:
    print(f'  - {sheet}')

print('\n=== ESTRUCTURA MATRIZ (primeras 3 filas) ===')
ws_matriz = wb['Matriz']
for i, row in enumerate(ws_matriz.iter_rows(min_row=1, max_row=3, values_only=True), 1):
    cols = list(row)[:12] if row else []
    print(f'  Fila {i}: {cols}')

print('\n=== ESTRUCTURA DETALLE ===')
ws_detalle = wb['Detalle']
print('Encabezados (fila 1):')
row1 = next(ws_detalle.iter_rows(min_row=1, max_row=1, values_only=True))
print(f'  {row1}')
print('Primeros 3 datos (filas 2-4):')
for i, row in enumerate(ws_detalle.iter_rows(min_row=2, max_row=4, values_only=True), 1):
    print(f'  Fila {i+1}: {row}')

print('\n=== CONTEO TOTAL DE FILAS ===')
print(f'Matriz: {ws_matriz.max_row} filas')
print(f'Detalle: {ws_detalle.max_row} filas')
