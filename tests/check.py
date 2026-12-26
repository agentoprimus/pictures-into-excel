# python3 check.py DIR N : compares book.xlsx with out.xlsx, decodes the row number from every inserted picture, and opens it in LibreOffice
import sys, io, re, zipfile, subprocess, os, openpyxl
from PIL import Image
D, N = sys.argv[1], int(sys.argv[2]); A, B = zipfile.ZipFile(f'{D}/book.xlsx'), zipfile.ZipFile(f'{D}/out.xlsx')
a, b = {n: A.read(n) for n in A.namelist()}, {n: B.read(n) for n in B.namelist()}
print('parts lost:', [n for n in a if n not in b]); print('parts changed:', [n for n in a if n in b and a[n] != b[n]]); print('parts added:', len(set(b) - set(a)))
strip = lambda x: re.sub(rb' (ht|customHeight)="[^"]*"', b'', re.sub(rb'<cols>.*?</cols>', b'', x))
S = 'xl/worksheets/sheet1.xml'; print('sheet same apart from sizes:', strip(a[S]) == strip(b[S]))
def decode(im):
    w, h = im.size; v = [im.convert('L').getpixel((w*(2*i+1)//6, h//2)) for i in range(3)]; return sum(round((x-40)/25) * 8**i for i, x in enumerate(v))
def verify(path, label):
    ws = openpyxl.load_workbook(path)['Data & more']; good, bad, other = 0, [], 0
    for im in ws._images:
        f = im.anchor._from
        if f.col != 5: other += 1; continue
        n = decode(Image.open(io.BytesIO(im._data()))); good += (n == ws.cell(f.row+1, 1).value and ws.cell(f.row+1, 2).value.lower() == f'photo_{n}.jpg'); 
        if n != ws.cell(f.row+1, 1).value: bad.append((f.row+1, n))
    print(label, 'right row:', good, 'wrong:', bad[:5], 'other pictures:', other, '| formula', ws['D2'].value, '| filter', ws.auto_filter.ref, '| freeze', ws.freeze_panes, '| cond', len(ws.conditional_formatting), '| comment', bool(ws['A3'].comment), '| width E', ws.column_dimensions['E'].width)
verify(f'{D}/out.xlsx', 'our file:')
os.makedirs(f'{D}/lo', exist_ok=True)
r = subprocess.run(['soffice', '--headless', '--convert-to', 'xlsx', '--outdir', f'{D}/lo', f'{D}/out.xlsx'], capture_output=True, text=True, timeout=300); print('LibreOffice:', r.returncode, r.stdout.strip()[-60:], r.stderr.strip()[-200:])
verify(f'{D}/lo/out.xlsx', 'after LibreOffice:')
