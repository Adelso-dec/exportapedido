from openpyxl import load_workbook
from pathlib import Path

p = Path('Excel') / 'ImportPedidos.xlsx'
wb = load_workbook(p, data_only=True)
ws = wb.active
print('max_row', ws.max_row, 'max_col', ws.max_column)
for r in range(ws.max_row - 10, ws.max_row + 1):
    values = [ws.cell(row=r, column=c).value for c in range(1, ws.max_column + 1)]
    print(r, values)
non_empty = [r for r in range(1, ws.max_row + 1) if any(ws.cell(row=r, column=c).value not in (None, '') for c in range(1, ws.max_column + 1))]
print('non_empty rows count:', len(non_empty))
print('last non_empty row:', non_empty[-1] if non_empty else None)
if non_empty:
    last = non_empty[-1]
    q = ws.cell(row=last, column=8).value
    print('tipo quantidade linha last:', type(q).__name__, q)
