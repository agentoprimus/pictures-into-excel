import fs from 'fs'; import { Workbook, cellName } from '../src/core.mjs';
const D = process.argv[2] + '/layouts', pics = [0, 1, 2, 3].map(n => new Uint8Array(fs.readFileSync(`${D}/p${n}.jpg`)));
fs.mkdirSync(D + '/out', { recursive: true });
for (const f of fs.readdirSync(D).filter(f => f.endsWith('.xlsx'))) try {
  const wb = new Workbook(new Uint8Array(fs.readFileSync(D + '/' + f))), s = wb.sheets[0], list = [];
  for (const { r, cells } of wb.rows(s)) { const m = cellName(cells.get(2) || '').name.match(/^photo_(\d)\.jpg$/); if (m) list.push({ row: r, col: 6, w: 120, h: 90, ext: 'jpeg', bytes: pics[m[1]], name: cells.get(2) }); }
  wb.insert(s, list); fs.writeFileSync(D + '/out/' + f, wb.save()); console.log(f, 'inserted', list.length);
} catch (e) { console.log(f, 'ERROR', e.message); }
