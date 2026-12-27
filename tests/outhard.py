# Workbooks for outhard.mjs: python3 outhard.py FOLDER (needs xlsxwriter 3.1.8+, openpyxl, Pillow)
import sys, io, datetime, xlsxwriter, openpyxl
from openpyxl.drawing.image import Image as OImage
from PIL import Image
d = sys.argv[1]
def pic(n):
    b = io.BytesIO(); Image.new('RGB', (100, 100), (n, 90, 200)).save(b, 'PNG'); open(f'{d}/{n}.bin', 'wb').write(b.getvalue()); b.seek(0); return b
def book(name, f, **o):
    w = xlsxwriter.Workbook(f'{d}/{name}.xlsx', o); s = w.add_worksheet('S'); f(w, s); w.close()
put = lambda s, r, c, n, **o: s.insert_image(r, c, f'{n}.png', {'image_data': pic(n), **o})
# openpyxl keeps the size of a picture in a hidden row, so it lies on top of the next rows
w = openpyxl.Workbook(); s = w.active; s.append(['SKU'])
for i in range(2, 7):
    s.cell(i, 1, f'SKU{i}'); s.row_dimensions[i].height = 80; im = OImage(pic(i)); s.add_image(im, f'C{i}')
s.row_dimensions[4].hidden = True; w.save(f'{d}/hidden.xlsx')
def hiddenmoved(w, s):  # xlsxwriter puts the picture of a hidden row onto the next visible one
    for i in range(1, 6): s.set_row(i, 80, None, {'hidden': i == 3}); s.write(i, 0, f'SKU{i + 1}'); put(s, i, 2, i + 1)
def above(w, s):  # the picture of hidden row 4 starts a little above it, so only a strip of it is left
    for i in range(1, 6): s.set_row(i, 80); s.write(i, 0, f'SKU{i + 1}')
    for i in (1, 2, 3, 4): put(s, i, 2, i + 1)
def half(w, s):  # exactly half on row 2 without a name, half on row 3
    s.set_row(1, 75); s.set_row(2, 75); s.write(2, 0, 'SKU3'); put(s, 1, 2, 2, y_offset=50)
def tidy(w, s):  # pictures a bit taller than their rows
    for i in range(1, 6): s.set_row(i, 70); s.write(i, 0, f'SKU{i + 1}'); put(s, i, 2, i + 1)
def formats(w, s):
    for i, (v, n) in enumerate([(7, '"Art. "000'), (42, '\\P0000'), (70.25, '[h]:mm')], 1): s.set_row(i, 80); s.write(i, 0, v, w.add_format({'num_format': n})); put(s, i, 2, i)
def noname(w, s):  # product 2 has no name; its picture reaches down to product 3
    for i in (1, 2, 3): r = 1 + (i - 1) * 7; put(s, r, 2, i, y_scale=1.46); i != 2 and s.write(r, 0, f'SKU{i}')
def hanging(w, s):
    for i in (1, 2, 3): s.set_row(i, 90); i != 2 and s.write(i, 0, f'SKU{i}')
    put(s, 2, 2, 2, y_offset=50)
def values(w, s):
    f = lambda x: w.add_format({'num_format': x})
    cells = [(121, '00000'), (datetime.datetime(2026, 1, 1), 'dd.mm.yyyy'), (datetime.datetime(2026, 3, 4, 15, 30), 'yyyy-mm-dd hh:mm'), (12.5, '0.00'), (5, '#,##0 "days"'), (7, 'General')]
    for i, (v, n) in enumerate(cells, 1): s.set_row(i, 80); s.write(i, 0, v, f(n)); put(s, i, 2, i)
    s.set_row(7, 80); s.write_formula(7, 0, '=NA()', None, '#N/A'); put(s, 7, 2, 7)
def clash(w, s):
    for i, n in enumerate(['SKU/1', 'SKU?1', 'SKU_1', 'x' * 100 + 'a', 'x' * 100 + 'b', 'same', 'same'], 1): s.set_row(i, 80); s.write(i, 0, n); put(s, i, 2, i)
def image(w, s):
    for i in (1, 2, 3): s.set_row(i, 80); s.write(i, 0, f'SKU{i}')
    s.write_blank(2, 1, None, w.add_format({'bold': True})); put(s, 1, 2, 1); s.write_formula(2, 2, '=_xlfn.IMAGE("https://example.org/a.png")', None, '#VALUE!'); s.write_formula(3, 2, '=_xlfn.DISPIMG("ID_1",1)', None, '=DISPIMG("ID_1",1)')
def group(w, s):  # outhard.mjs makes one group of the two pictures
    for i in (1, 2): s.set_row(i, 90); s.write(i, 0, f'SKU{i}')
    put(s, 1, 2, 1, y_scale=1.7); put(s, 1, 4, 2)
for f in (above, half, tidy, formats, hiddenmoved, noname, hanging, values, clash, image, group): book(f.__name__, f)
def big(w, s):
    for r in range(100000):
        for c in range(20): s.write_number(r, c, r * c + 1)
    for i in range(1000): put(s, i * 7, 21, i % 200 + 20, x_scale=.15, y_scale=.15)
book('big', big, constant_memory=True)
