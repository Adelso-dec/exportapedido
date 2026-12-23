from pathlib import Path
from openpyxl import load_workbook

path = Path('Excel') / 'Pedido_31838128001205_8569152.xlsx'
wb = load_workbook(path, data_only=True)
ws = wb.active

print('Sheet:', ws.title)
print('max_row=', ws.max_row, 'max_col=', ws.max_column)
print('Blank row analysis:')
for r in range(1, ws.max_row + 1):
    values = [cell.value for cell in ws[r]]
    if all(v in (None, '') for v in values):
        print(' blank row', r)
    elif any(v in (None, '') for v in values):
        print(' partial row', r, 'values=', values)

print('\nRow samples:')
for r in range(1, min(ws.max_row, 30) + 1):
    values = tuple(cell.value for cell in ws[r])
    print(r, values)
