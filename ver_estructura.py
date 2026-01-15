import openpyxl

# Revisar estructura de un archivo
archivo = 'InformeVentas_Marzo14.01.2026_20_00_59.xlsx'
wb = openpyxl.load_workbook(archivo)
ws = wb.active

print("="*80)
print(f"Estructura del archivo: {archivo}")
print("="*80)

print("\nPrimeras 10 filas:")
for i, row in enumerate(list(ws.iter_rows(values_only=True))[:10], 1):
    print(f"Fila {i}: {row}")

print("\n" + "="*80)
print(f"Total de filas: {ws.max_row}")
print(f"Total de columnas: {ws.max_column}")
