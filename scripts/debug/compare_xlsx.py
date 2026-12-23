from pathlib import Path
from zipfile import ZipFile
from openpyxl import load_workbook

files = [Path('Excel') / 'default.xlsx', Path('Excel') / 'Pedido_31838128001205_8569152.xlsx']
for f in files:
    print('='*80)
    print('FILE:', f)
    print('EXISTS:', f.exists(), 'SIZE:', f.stat().st_size)
    with ZipFile(f, 'r') as z:
        names = z.namelist()
        print('ZIP ENTRIES:', len(names))
        for name in names:
            print(' ', name)
    wb = load_workbook(f, data_only=True)
    print('SHEETS:', wb.sheetnames)
    print('ACTIVE:', wb.active.title)
    try:
        print('DEFINED NAMES:', [dn.name for dn in wb.defined_names.definedName])
    except Exception as e:
        print('DEFINED NAMES ERROR:', e)
    print('PROPERTIES:', wb.properties)
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        print('SHEET:', sheet_name, 'max_row=', ws.max_row, 'max_col=', ws.max_column)
        rows = []
        for i, row in enumerate(ws.iter_rows(values_only=True), 1):
            rows.append(row)
            if i >= 10:
                break
        for i, row in enumerate(rows, 1):
            print(' ROW', i, row)
    print('\n')

# Compare specific header rows
print('='*80)
print('HEADER COMPARISON')
for f in files:
    wb = load_workbook(f, data_only=True)
    ws = wb.active
    header = tuple(ws.iter_rows(min_row=1, max_row=1, values_only=True))[0]
    print(f.name, 'header len', len(header), 'header', header)

print('\n')
print('DONE')
