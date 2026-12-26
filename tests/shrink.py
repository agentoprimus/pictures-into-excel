# A photo of fine lines must become an even grey, not a pattern. python3 shrink.py DIR | shrink.py DIR check
import sys, io, os, zipfile, openpyxl
from PIL import Image, ImageStat
D = sys.argv[1] + '/shrink'
if len(sys.argv) > 2:
    z = zipfile.ZipFile(D + '/out.xlsx'); im = Image.open(io.BytesIO(z.read('xl/media/picture1.jpeg'))).convert('L'); s = ImageStat.Stat(im); print(im.size, 'mean %.0f spread %.1f' % (s.mean[0], s.stddev[0]), 'RIGHT' if s.stddev[0] < 12 and 110 < s.mean[0] < 145 else 'WRONG'); sys.exit()
os.makedirs(D, exist_ok=True); im = Image.new('L', (4000, 3000)); im.putdata([255 if (x // 3 + y // 3) % 2 else 0 for y in range(3000) for x in range(4000)]); im.save(D + '/fine.jpg', quality=95)
wb = openpyxl.Workbook(); wb.active.append(['n', 'photo']); wb.active.append([1, 'fine.jpg']); wb.save(D + '/in.xlsx')
