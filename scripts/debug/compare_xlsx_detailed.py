from pathlib import Path
from zipfile import ZipFile
from openpyxl import load_workbook

files = [Path('Excel') / 'default.xlsx', Path('Excel') / 'Pedido_31838128001205_8569152.xlsx']
for f in files:
    print('='*80)
    print('FILE:', f.name)
    print('PATH:', f)
    print('SIZE:', f.stat().st_size)
    with ZipFile(f, 'r') as z:
        names = z.namelist()
        print('ZIP ENTRIES:', len(names))
        for name in names:
            print('  ', name)
    wb = load_workbook(f, data_only=True)
    print('SHEETS:', wb.sheetnames)
    print('ACTIVE SHEET:', wb.active.title)
    print('PROPERTIES:')
    props = wb.properties
    print('  creator=', props.creator)
    print('  lastModifiedBy=', props.lastModifiedBy)
    print('  created=', props.created)
    print('  modified=', props.modified)
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        print('---')
        print('SHEET:', sheet_name)
        print(' max_row=', ws.max_row, 'max_col=', ws.max_column)
        header = tuple(ws.iter_rows(min_row=1, max_row=1, values_only=True))[0]
        print(' header len=', len(header), 'header=', header)
        print(' first 10 rows:')
        for i, row in enumerate(ws.iter_rows(min_row=1, max_row=min(10, ws.max_row), values_only=True), start=1):
            print('  ', i, row)
        print(' blank rows count=', sum(1 for r in ws.iter_rows(min_row=1, max_row=ws.max_row, values_only=True)
                                        if all(c is None or c == '' for c in r)))
print('='*80)
print('DIFFERENCES:')
# compare header rows and sheet names
wb1 = load_workbook(files[0], data_only=True)
wb2 = load_workbook(files[1], data_only=True)
print('sheet names:', wb1.sheetnames, wb2.sheetnames)
print('default header:', tuple(wb1.active.iter_rows(min_row=1, max_row=1, values_only=True))[0])
print('pedido header:', tuple(wb2.active.iter_rows(min_row=1, max_row=1, values_only=True))[0])
print('default rows/cols:', wb1.active.max_row, wb1.active.max_column)
print('pedido rows/cols:', wb2.active.max_row, wb2.active.max_column)
