import sys
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Uso: python build_resumen.py Consolidador_Facturacion.xlsx
# Requiere que el libro ya tenga Brasil/Suiza_DE_CN_ID con datos y haya sido
# recalculado (recalc.py) al menos una vez, para poder leer los valores de Consolidado.
#
# Genera el Resumen como tabla de fórmulas que imita el layout de tabla dinámica pedido:
# filas agrupadas por R/C (subtotal) y, dentro de cada R/C, por Mks description (orden
# alfabético); columnas = mercado; última fila = Gran total. Es "Sum of Quantity" — no
# incluye Amount.
IN_OUT = sys.argv[1] if len(sys.argv) > 1 else "Consolidador_Facturacion.xlsx"

FONT_NAME = "Arial"
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(name=FONT_NAME, bold=True, color="FFFFFF")
SUBTOTAL_FILL = PatternFill("solid", fgColor="D9E1F2")
BOLD = Font(name=FONT_NAME, bold=True)
thin = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)


def style_header(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER


def style_subtotal(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = BOLD
        cell.fill = SUBTOTAL_FILL
        cell.border = BORDER


df_full = pd.read_excel(IN_OUT, sheet_name="Consolidado", header=0)
CONSOL_LAST_ROW = 1 + len(df_full)
df = df_full[df_full["cliente"].notna()]

mercados = sorted(df["mercado"].dropna().unique())
rc_values = sorted(df["R/C"].dropna().unique())
segmentos_por_rc = {
    rc: sorted(df[df["R/C"] == rc]["Mks description"].dropna().unique())
    for rc in rc_values
}

wb = load_workbook(IN_OUT)
if "Resumen" in wb.sheetnames:
    del wb["Resumen"]
ws = wb.create_sheet("Resumen")

ws["A1"] = "Piezas facturadas por mercado, categoría (R/C) y segmento (Mks description)"
ws["A1"].font = Font(name=FONT_NAME, italic=True, color="7F7F7F")

grand_total_col = len(mercados) + 2

ws.cell(row=3, column=1, value="Sum of Quantity")
ws.cell(row=3, column=2, value="Column Labels")

HEADER_ROW = 4
ws.cell(row=HEADER_ROW, column=1, value="Row Labels")
for j, mercado in enumerate(mercados, start=2):
    ws.cell(row=HEADER_ROW, column=j, value=mercado)
ws.cell(row=HEADER_ROW, column=grand_total_col, value="Grand Total")
style_header(ws, HEADER_ROW, grand_total_col)


def col_rng(col):
    return f"Consolidado!${col}$2:${col}${CONSOL_LAST_ROW}"


mercado_rng = col_rng("A")
qty_rng = col_rng("F")
rc_rng = col_rng("M")
mks_rng = col_rng("N")

r = HEADER_ROW + 1
for rc in rc_values:
    ws.cell(row=r, column=1, value=rc)
    for j, mercado in enumerate(mercados, start=2):
        ws.cell(
            row=r, column=j,
            value=f'=SUMIFS({qty_rng},{mercado_rng},{get_column_letter(j)}${HEADER_ROW},{rc_rng},$A{r})'
        )
    ws.cell(row=r, column=grand_total_col, value=f'=SUMIFS({qty_rng},{rc_rng},$A{r})')
    style_subtotal(ws, r, grand_total_col)
    r += 1

    for seg in segmentos_por_rc[rc]:
        ws.cell(row=r, column=1, value=seg)
        for j, mercado in enumerate(mercados, start=2):
            ws.cell(
                row=r, column=j,
                value=(
                    f'=SUMIFS({qty_rng},{mercado_rng},{get_column_letter(j)}${HEADER_ROW},'
                    f'{rc_rng},"{rc}",{mks_rng},$A{r})'
                )
            )
        ws.cell(row=r, column=grand_total_col, value=f'=SUMIFS({qty_rng},{rc_rng},"{rc}",{mks_rng},$A{r})')
        r += 1

last_row = r - 1
total_row = r
ws.cell(row=total_row, column=1, value="Grand Total")
for j, mercado in enumerate(mercados, start=2):
    ws.cell(row=total_row, column=j, value=f'=SUMIFS({qty_rng},{mercado_rng},{get_column_letter(j)}${HEADER_ROW})')
ws.cell(row=total_row, column=grand_total_col, value=f"=SUM({qty_rng})")
style_subtotal(ws, total_row, grand_total_col)

widths = [26] + [14] * len(mercados) + [14]
for i, w in enumerate(widths, start=1):
    ws.column_dimensions[get_column_letter(i)].width = w
ws.freeze_panes = f"B{HEADER_ROW + 1}"

wb.save(IN_OUT)
print("saved", IN_OUT, "mercados:", len(mercados), "R/C:", len(rc_values))
