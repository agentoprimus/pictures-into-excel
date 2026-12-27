# Workbook with awkward names for outpage.mjs: python3 outpage.py FOLDER
import sys, io, xlsxwriter
from PIL import Image, ImageDraw
d = sys.argv[1]
def pic(n, fmt='PNG'):
    im = Image.new('RGB', (160, 120), (30 * n % 255, 90, 200 - 15 * n)); ImageDraw.Draw(im).text((60, 40), str(n), fill='white', font_size=40)
    b = io.BytesIO(); im.save(b, fmt); open(f'{d}/{n}.bin', 'wb').write(b.getvalue()); b.seek(0); return b
w = xlsxwriter.Workbook(f'{d}/awkward.xlsx'); w.add_worksheet('Empty'); s = w.add_worksheet('Stock/2026'.replace('/', ' ')); s.set_default_row(100)
s.write_row(0, 0, ['No', 'SKU', 'Photo']); s.insert_image(0, 5, 'logo.png', {'image_data': pic(99)})
names = ['A/1:x', 'dup', 'DUP', 'dup (2)', 'CON', 'photo.jpg', '../../etc/passwd', 'Größe 7 "blau"', 42, '', 'last...']
for i, n in enumerate(names, 1):
    s.write(i, 0, i); s.write(i, 1, n)
    if i % 2: s.insert_image(i, 2, f'{i}.png', {'image_data': pic(i), 'y_offset': -6})
    else: s.embed_image(i, 2, f'{i}.jpg', {'image_data': pic(i, 'JPEG')})
s.insert_image(12, 2, '13.png', {'image_data': pic(13)}); s.merge_range(12, 1, 16, 1, 'merged'); s.insert_image(14, 3, '14.png', {'image_data': pic(14)})
o = w.add_worksheet('Other'); o.write(0, 0, 'x'); o.insert_image(1, 1, 'o.png', {'image_data': pic(50)})
w.close()
