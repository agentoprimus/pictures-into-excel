# Test data: python3 make.py OUTDIR N  -> book.xlsx, photos.zip (stored, phone-size JPEGs whose 3 colour bands encode the row)
import sys, os, io, random, zipfile, openpyxl
from PIL import Image, ImageDraw
from openpyxl.styles import PatternFill, Font
from openpyxl.formatting.rule import CellIsRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table
from openpyxl.comments import Comment
from openpyxl.drawing.image import Image as XI
out, N = sys.argv[1], int(sys.argv[2]); os.makedirs(out, exist_ok=True); random.seed(1)
code = lambda n: [(40 + (n // 8**i % 8) * 25) for i in range(3)]
noise = Image.frombytes('RGB', (4000, 3000), random.randbytes(36000000)).resize((4000, 3000))
order = list(range(N)); random.shuffle(order)
with zipfile.ZipFile(f'{out}/photos.zip', 'w', zipfile.ZIP_STORED) as z:
    for n in order:
        im = noise.copy() if n % 5 else noise.transpose(Image.ROTATE_90)   # every 5th is upright
        d = ImageDraw.Draw(im); w, h = im.size
        for i, c in enumerate(code(n)): d.rectangle([w*i//3, h//4, w*(i+1)//3, h*3//4], fill=(c, c, c))
        b = io.BytesIO(); im.save(b, 'JPEG', quality=38); z.writestr(f'user/attachments/{n:04d}-uuid/Photo_{n}.JPG', b.getvalue())
wb = openpyxl.Workbook(); s = wb.active; s.title = 'Data & more'
s.append(['id', 'photo', 'price', 'total', 'note'])
for n in range(N): s.append([n, f'photo_{n}.jpg', n + .5, f'=C{n+2}*2', f'Zeile {n} äöü <&>'])
s.append([N, 'missing.jpg', 1, 2, 'no such picture'])
for c in s[1]: c.font = Font(bold=True); c.fill = PatternFill('solid', fgColor='FFDD00')
s.auto_filter.ref = f'A1:E{N+2}'; s.freeze_panes = 'A2'; s.column_dimensions['E'].width = 40
s.conditional_formatting.add(f'C2:C{N+1}', CellIsRule(operator='greaterThan', formula=['100'], fill=PatternFill('solid', bgColor='FF9999')))
v = DataValidation(type='list', formula1='"a,b"'); s.add_data_validation(v); v.add('H2'); s['A3'].comment = Comment('a comment', 'me')
logo = io.BytesIO(); Image.new('RGB', (60, 30), 'red').save(logo, 'PNG'); logo.seek(0); s.add_image(XI(logo), 'J1')
t = wb.create_sheet('Second'); t.append(['k', 'v']); t.append(['x', 1]); t.add_table(Table(displayName='T1', ref='A1:B2')); t['D1'] = "='Data & more'!C2"; t['F1'].hyperlink = 'https://example.org/'
wb.save(f'{out}/book.xlsx'); print(os.path.getsize(f'{out}/photos.zip') / 1e6, 'MB zip')
