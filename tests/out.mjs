// node tests/out.mjs : positions and names with workbooks made by xlsxwriter (PYTHON=... needs version 3.1.8 or newer)
import { execFileSync } from 'child_process'; import fs from 'fs'; import os from 'os'; import path from 'path';
import { Workbook } from '../src/core.mjs'; import { pictures, nameRow } from '../src/out.mjs';
const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'pie-out-'));
execFileSync(process.env.PYTHON || 'python3', ['-c', `
import sys, xlsxwriter
from PIL import Image
d = sys.argv[1]
for i in range(1, 6): Image.new('RGB', (100, 100), (40 * i, 0, 0)).save(f'{d}/p{i}.png')
def book(name, f):
    w = xlsxwriter.Workbook(f'{d}/{name}.xlsx'); s = w.add_worksheet(); f(w, s); w.close()
def tall(w, s):  # one photo per tall row, some shifted a little over the edge
    for i in range(1, 6): s.set_row(i, 90); s.write(i, 0, f'SKU{i}'); s.insert_image(i, 2, f'{d}/p{i}.png', {'y_offset': [0, -8, 10, 25, -20][i - 1]})
def small(w, s):  # photos over five normal rows, name next to the first
    for i in range(1, 6): r = 1 + (i - 1) * 7; s.write(r, 0, f'SKU{i}'); s.insert_image(r, 2, f'{d}/p{i}.png')
def crowded(w, s):  # names in every row: nobody can tell
    for r in range(1, 40): s.write(r, 0, f'SKU{r}')
    s.insert_image(3, 2, f'{d}/p1.png')
def cells(w, s):
    for i in range(1, 6): s.write(i, 0, f'SKU{i}'); s.embed_image(i, 1, f'{d}/p{6 - i}.png')
for f in (tall, small, crowded, cells): book(f.__name__, f)
`, dir]);
let bad = 0; const is = (n, a, b) => { const ok = JSON.stringify(a) === JSON.stringify(b); if (!ok) bad++; console.log(ok ? 'ok  ' : 'FAIL', n, ok ? '' : JSON.stringify(a)); };
const names = f => {
  const book = new Workbook(new Uint8Array(fs.readFileSync(path.join(dir, f + '.xlsx')))), s = book.sheets[0], rows = new Map(book.rows(s).filter(r => r.cells.get(1)).map(r => [r.r, r.cells.get(1)]));
  return pictures(book, s).map(p => { const n = nameRow(p, new Set(rows.keys())), k = [1, 2, 3, 4, 5].find(i => Buffer.from(book.files[p.path]).equals(fs.readFileSync(path.join(dir, `p${i}.png`)))); return `p${k}=${n.row ? rows.get(n.row) : n.why}`; });
};
const straight = [1, 2, 3, 4, 5].map(i => `p${i}=SKU${i}`);
is('one photo per row, some shifted over the edge', names('tall'), straight);
is('photo over several rows, name next to the first', names('small'), straight);
is('names in every row it covers: not guessed', names('crowded'), ['p1=several']);
is('placed in cells', names('cells'), [5, 4, 3, 2, 1].map(i => `p${i}=SKU${6 - i}`));
process.exitCode = bad ? 1 : 0;
