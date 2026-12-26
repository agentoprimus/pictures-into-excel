# Small workbooks written by different programs and with awkward layouts -> DIR/layouts/*.xlsx (names in column B from row 2, 4 photos)
import sys, os, io, re, zipfile, subprocess, openpyxl, xlsxwriter
from openpyxl.comments import Comment
from openpyxl.worksheet.table import Table
D = sys.argv[1] + '/layouts'; os.makedirs(D, exist_ok=True); names = [f'photo_{n}.jpg' for n in range(4)]
def base(comment=False, table=False, merged=False, cols=False):
    wb = openpyxl.Workbook(); s = wb.active; s.append(['id', 'photo'])
    for n, x in enumerate(names): s.append([n, x])
    if comment: s['A2'].comment = Comment('hi', 'me')
    if table: s.add_table(Table(displayName='T', ref='A1:B5'))
    if merged: s.merge_cells('D7:E8')
    if cols:
        s.column_dimensions.group('D', 'H', hidden=False); s.column_dimensions['D'].width = 9
    s.oddFooter.center.text = 'page &P'; s.print_options.gridLines = True; return wb
base().save(f'{D}/plain.xlsx'); base(comment=True).save(f'{D}/comment.xlsx'); base(table=True).save(f'{D}/table.xlsx'); base(merged=True).save(f'{D}/merged.xlsx'); base(cols=True).save(f'{D}/cols.xlsx')
w = xlsxwriter.Workbook(f'{D}/xlsxwriter.xlsx'); s = w.add_worksheet('Survey'); s.write_row(0, 0, ['id', 'photo']); s.freeze_panes(1, 0)
for n, x in enumerate(names): s.write_number(n+1, 0, n); s.write_url(n+1, 1, 'https://example.org/att/' + x, string=x)
w.close()
w = xlsxwriter.Workbook(f'{D}/constmem.xlsx', {'constant_memory': True}); s = w.add_worksheet(); s.write_row(0, 0, ['id', 'photo'])
for n, x in enumerate(names): s.write_row(n+1, 0, [n, 'https://example.org/api/' + x.upper() + '?format=json'])
w.close()
def edit(src, dst, fn):
    with zipfile.ZipFile(f'{D}/{src}') as a, zipfile.ZipFile(f'{D}/{dst}', 'w', zipfile.ZIP_DEFLATED) as b:
        for n in a.namelist(): b.writestr(n, fn(n, a.read(n).decode()) if n.endswith(('.xml', '.rels')) else a.read(n))
edit('plain.xlsx', 'norefs.xlsx', lambda n, x: re.sub(r'(<(?:row|c)) r="[^"]*"', r'\1', x) if 'sheet1.xml' in n else x)
def prefix(n, x):
    if not n.startswith('xl/') or n.endswith('.rels') or 'theme' in n: return x
    x = re.sub(r'<(/?)(?![?!])(?!\w+:)', r'<\1x:', x); return x.replace(' xmlns="http://schemas.openxmlformats.org/spreadsheetml', ' xmlns:x="http://schemas.openxmlformats.org/spreadsheetml')
edit('plain.xlsx', 'prefixed.xlsx', prefix)
subprocess.run(['soffice', '--headless', '--convert-to', 'xlsx:Calc MS Excel 2007 XML', '--outdir', D + '/lo', f'{D}/comment.xlsx'], capture_output=True); os.replace(D + '/lo/comment.xlsx', D + '/libreoffice.xlsx'); os.rmdir(D + '/lo')
