# Checks the result of odk.mjs on a ZIP from odk_real.js. python3 odk_real_check.py DIR
import sys, io, openpyxl
from PIL import Image
wb = openpyxl.load_workbook(sys.argv[1] + '/odk two.xlsx'); print(wb.sheetnames)
def pics(s, col): return {s.cell(im.anchor._from.row + 1, col).value: round((Image.open(io.BytesIO(im._data())).convert('L').getpixel((9, 9)) - 30) / 10) for im in s._images}
a, b = pics(wb.worksheets[0], 3), pics(wb.worksheets[1], 2); print(a, b)
ok = a == {'1735200000000.jpg': 0, 'signature 1.png': 2, 'a&b(1).jpg': 5} and b == {'1735200000001.jpg': 1, '1735200000003.jpg': 3, '1735200000004.jpg': 4} and wb.worksheets[0]['B4'].value == '007' and wb.worksheets[0]['B3'].value == 'Süd\nzwei'
print('RIGHT' if ok else 'WRONG')
