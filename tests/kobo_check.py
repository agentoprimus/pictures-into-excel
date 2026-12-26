# Checks by picture colour that every photo sits in its own record's row. python3 kobo_check.py DIR
import sys, io, openpyxl
from PIL import Image
D = sys.argv[1] + '/kobo'; want = {}
for l in open(D + '/want.txt'):
    root, rest = l.strip().split(' ', 1); name, k = rest.rsplit(' ', 1); want[root, name] = int(k)
wb = openpyxl.load_workbook(D + '/two.xlsx'); bad = 0; seen = set()
for s in wb:
    head = {c.value: c.column for c in s[1]}; rc = next(v for k, v in head.items() if k and k.endswith('meta/rootUuid')); nc = next(v for k, v in head.items() if k in ('Take a photo', 'Photo of the damage'))
    for im in s._images:
        r = im.anchor._from.row + 1; k = round((Image.open(io.BytesIO(im._data())).convert('L').getpixel((20, 20)) - 30) / 10)
        ok = want.get((s.cell(r, rc).value.replace('uuid:', ''), s.cell(r, nc).value)) == k; bad += not ok; seen.add(k)
    print(s.title, 'pictures', len(s._images))
print('RIGHT' if not bad and len(seen) == len(want) else 'WRONG', 'bad', bad, 'placed', len(seen), 'of', len(want))
