import sys

from openpyxl import load_workbook

# Uso: python apply_mkt_codes.py Consolidador_Facturacion.xlsx
#
# Antepone el código de la pestaña mkt (columna B, "716 - SCOOTER HIGH-PERFORMANCE") al
# nombre de segmento en Gamma_Catalogo!E (Mks description), que hoy está sin código
# ("SCOOTER HIGH-PERFORMANCE"). Como Consolidado y Resumen leen Mks description por
# fórmula desde Gamma_Catalogo, basta con tocar el catálogo y recalcular después.

WORKBOOK = sys.argv[1] if len(sys.argv) > 1 else "Consolidador_Facturacion.xlsx"

wb = load_workbook(WORKBOOK)

mkt_ws = wb["mkt"]
code_by_name = {}
for row in mkt_ws.iter_rows(values_only=True):
    coded, name = row[1], row[2]
    if coded and name and " - " in str(coded):
        code_by_name[name] = coded

gcat_ws = wb["Gamma_Catalogo"]
updated = 0
missing = set()
for row in gcat_ws.iter_rows(min_row=3):
    cell = row[4]  # columna E: Mks description
    name = cell.value
    if name is None:
        continue
    if name in code_by_name:
        if cell.value != code_by_name[name]:
            cell.value = code_by_name[name]
            updated += 1
    else:
        missing.add(name)

wb.save(WORKBOOK)
print(f"listo: {updated} filas de Gamma_Catalogo con código antepuesto en Mks description")
if missing:
    print(f"ADVERTENCIA: sin código en mkt para estos nombres: {sorted(missing)}")
print("Ahora corre recalc.py y build_resumen.py (y recalc.py otra vez).")
