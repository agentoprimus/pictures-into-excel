# Small data for the page test: same names in per-record folders, spaces, names without ending, a true duplicate, a text file posing as JPEG
import sys, os, io, zipfile, openpyxl
from PIL import Image
D = sys.argv[1] + '/page'
os.makedirs(D, exist_ok=True)

def jpg(n):
    b = io.BytesIO()
    Image.new('RGB', (400, 300), (40 + 30 * n,) * 3).save(b, 'JPEG')
    return b.getvalue()

if len(sys.argv) > 2:  # "check": which record got which picture
    s = openpyxl.load_workbook(D + '/out.xlsx')['Survey']
    got = [(s.cell(i.anchor._from.row + 1, 1).value, round((Image.open(io.BytesIO(i._data())).convert('L').getpixel((5, 5)) - 40) / 30)) for i in s._images]
    print('pictures:', got, 'RIGHT' if got == [('a', 1), ('b', 2), ('c', 3), ('d', 4)] else 'WRONG')
    sys.exit()

wb = openpyxl.Workbook()
wb.active.title = 'Cover'
wb.active.append(['Nothing here'])
t = wb.create_sheet('Survey')
t.append(['name', 'photo', 'photo_URL', '_uuid'])
rows = [('a', 'photo.jpg', 'record-1'), ('b', 'photo.jpg', 'record-2'), ('c', 'My photo 3.jpg', 'record-3'), ('d', 'SKU4', 'record-4'),
        ('e', 'twice.jpg', 'none'), ('f', 'gone.jpg', 'record-6'), ('g', 'fake.jpg', 'record-7'), ('h', None, 'record-8')]
for a, b, u in rows:
    t.append([a, b, b and 'https://example.org/' + b, u])
wb.save(D + '/survey.xlsx')
with zipfile.ZipFile(D + '/media.zip', 'w') as z:
    for p, n in (('me/attachments/x/record-1/photo.jpg', 1), ('me/attachments/x/record-2/photo.jpg', 2), ('me/attachments/x/record-3/My_photo_3.jpg', 3),
                 ('sku4.JPG', 4), ('p/twice.jpg', 5), ('q/twice.jpg', 6)):
        z.writestr(p, jpg(n), zipfile.ZIP_DEFLATED)
    z.writestr('record-7/fake.jpg', 'not a picture')
    z.writestr('__MACOSX/._photo.jpg', 'x')
