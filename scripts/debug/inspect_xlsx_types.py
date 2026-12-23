from pathlib import Path
from openpyxl import load_workbook

for name in ['default.xlsx', 'Pedido_31838128001205_8569152.xlsx']:
    path = Path('Excel') / name
    wb = load_workbook(path, data_only=True)
    ws = wb.active
    print('FILE:', name)
    print('Sheet:', ws.title)
    print('max_row=', ws.max_row, 'max_col=', ws.max_column)
    print('header=', tuple(cell.value for cell in ws[1]))
    print('first row types:')
    for cell in ws[2]:
        print(cell.coordinate, repr(cell.value), cell.data_type)
    print('all values row2:', tuple(cell.value for cell in ws[2]))
    print('')
