import sys

from openpyxl import load_workbook

# Uso: python load_brasil_proformas.py Consolidador_Facturacion.xlsx archivo_proformas_detallado.xlsx pf1 pf2 ...
#
# Lee el archivo detallado de Brasil (todas las proformas, columnas Proforma | Tscode |
# Cliente | Qty | Ipcode | Description | Invoiced | Sales force | Unit price, encabezado
# en la fila 4) y escribe en la pestaña Brasil del libro solo las filas de los números de
# proforma dados, reemplazando lo que hubiera ahí. Después de esto corre recalc.py.

BRASIL_CAP = 900  # debe coincidir con BRASIL_CAP de build_consolidador.py
HEADER_ROW = 4


def main():
    args = sys.argv[1:]
    if len(args) < 3:
        print("Uso: python load_brasil_proformas.py Consolidador_Facturacion.xlsx archivo_detallado.xlsx pf1 pf2 ...")
        sys.exit(1)

    workbook_path, source_path, *pf_args = args
    target_pfs = {int(pf) for pf in pf_args}

    src_wb = load_workbook(source_path, data_only=True)
    src_ws = src_wb.active

    rows = []
    for row in src_ws.iter_rows(min_row=HEADER_ROW + 1, values_only=True):
        pf = row[0]
        if pf in target_pfs:
            # Proforma, Tscode, Cliente, Qty, Ipcode, Description, Invoiced, Sales force, Unit price
            rows.append((row[0], row[1], row[2], row[3], row[4], row[5], row[7], row[8]))

    found_pfs = {r[0] for r in rows}
    missing = target_pfs - found_pfs
    if missing:
        print(f"ADVERTENCIA: no se encontraron filas para estas proformas: {sorted(missing)}")

    if len(rows) > BRASIL_CAP:
        print(f"ADVERTENCIA: {len(rows)} filas superan la capacidad actual ({BRASIL_CAP}). Avisa para ampliarla.")

    wb = load_workbook(workbook_path)
    ws = wb["Brasil"]

    last_row = max(ws.max_row, 1 + BRASIL_CAP)
    for r in range(2, last_row + 1):
        for c in range(1, 9):
            ws.cell(row=r, column=c).value = None

    for i, row in enumerate(rows, start=2):
        for c, value in enumerate(row, start=1):
            ws.cell(row=i, column=c, value=value)

    wb.save(workbook_path)
    print(f"listo: {len(rows)} filas de {len(found_pfs)} proforma(s) escritas en Brasil de {workbook_path}")
    print("Ahora corre recalc.py (y build_resumen.py si quieres el resumen) sobre este archivo.")


if __name__ == "__main__":
    main()
