# ODK Central's export layout (lib/data/briefcase.js + attachments.js): one CSV per table, pictures in media/. python3 odk.py DIR | odk.py DIR check
import sys, io, csv, zipfile, openpyxl
from PIL import Image
D = sys.argv[1]
if len(sys.argv) > 2:
    wb = openpyxl.load_workbook(D + '/csv.xlsx'); s = wb.worksheets[0]
    got = [[c.value for c in r] for r in s.iter_rows()]; print(wb.sheetnames); assert got[1:5] == [['007', '1.50'], [12, -3.25], ['12345678901234567890', '=1+1'], ['1e5', '2026-12-26']], got[1:5]; assert s['B4'].data_type == 's'; assert got[5][0] == 'a<b>&"c"' and got[6][1] == ' two\nlines ' and len(got[7][0]) == 32767
    for f, n in (('odk one.xlsx', 0), ('odk two.xlsx', 1)):
        s = openpyxl.load_workbook(f'{D}/{f}').worksheets[n]; col = 3 if n == 0 else 1; res = []
        for im in s._images:
            r = im.anchor._from.row + 1; k = round((Image.open(io.BytesIO(im._data())).convert('L').getpixel((9, 9)) - 30) / 10); res.append(s.cell(r, col).value == f'17352000000{k:02d}.jpg')
        print(f, s.title, len(res), 'RIGHT' if res and all(res) else 'WRONG')
    sys.exit()
def table(head, rows): b = io.StringIO(); w = csv.writer(b); w.writerow(head); w.writerows(rows); return b.getvalue()
with zipfile.ZipFile(D + '/odk.zip', 'w', zipfile.ZIP_DEFLATED) as z:
    z.writestr('water points.csv', table(['SubmissionDate', 'village', 'photo', 'meta-instanceID', 'KEY'], [['2026-12-20T10:00:00.000Z', f'V{i}, north', f'17352000000{i:02d}.jpg', f'uuid:rec{i}', f'uuid:rec{i}'] for i in range(5)]))
    z.writestr('water points-damage.csv', table(['dphoto', 'PARENT_KEY', 'KEY'], [[f'17352000000{5 + i:02d}.jpg', f'uuid:rec{i}', f'uuid:rec{i}/damage[1]'] for i in range(3)]))
    for k in range(8): b = io.BytesIO(); Image.new('RGB', (300, 200), (30 + 10 * k,) * 3).save(b, 'JPEG'); z.writestr(f'media/17352000000{k:02d}.jpg', b.getvalue())
