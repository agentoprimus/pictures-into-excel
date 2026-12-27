// Every sample workbook of XlsxWriter's comparison tests (folder as argument): positions compared with XlsxWriter's own scripts where they name a cell.
import fs from 'fs'; import { Workbook } from '../src/core.mjs'; import { pictures } from '../src/out.mjs';
const dir = process.argv[2]; let n = 0, total = 0, none = [];
for (const f of fs.readdirSync(dir).filter(x => x.endsWith('.xlsx')).sort()) {
  const book = new Workbook(new Uint8Array(fs.readFileSync(dir + '/' + f))); let list = [];
  for (const s of book.sheets) list.push(...pictures(book, s).map(p => ({ ...p, sheet: s.name })));
  n++; total += list.length; if (!list.length) none.push(f);
  if (process.argv[3]) console.log(f, list.map(p => `${p.sheet}!${p.col}/${p.row}${p.kind === 'cell' ? 'c' : ''}${p.path ? '' : '?'}`).join(' '));
}
console.log(n, 'workbooks', total, 'pictures; without:', none.join(' '));
