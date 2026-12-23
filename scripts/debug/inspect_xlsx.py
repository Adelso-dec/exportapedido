from pathlib import Path
from openpyxl import load_workbook
p = Path('Excel') / 'Pedido_31838128001205_8569152.xlsx'
print('File:', p)
print('Exists:', p.exists())
wb = load_workbook(p, data_only=True)
print('Sheets:', wb.sheetnames)
ws = wb.active
print('max_row=', ws.max_row, 'max_col=', ws.max_column)
for i, row in enumerate(ws.iter_rows(values_only=True), 1):
    print(i, row)
    if i >= 10:
        break
