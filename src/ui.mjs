import { Workbook, numToCol } from './core.mjs';
import { run, listPictures } from './run.mjs';
import { readTables } from './csv.mjs';
import { pictures } from './out.mjs';
import { table, photos as drawn, fill } from './example.mjs';
const $ = id => document.getElementById(id), el = (t, txt) => { const e = document.createElement(t); if (txt != null) e.textContent = txt; return e; };
let book = null, wb = null, pics = [], busy = false, url = null, shown = [];
const say = (m, bad) => { $('msg').textContent = m; $('msg').className = bad ? 'bad' : ''; };
const ready = () => { $('go').disabled = busy || !wb || !pics.length; };
const clear = () => { $('result').hidden = true; if (url) URL.revokeObjectURL(url); url = null; for (const u of shown) URL.revokeObjectURL(u); shown = []; $('preview').replaceChildren(); $('more').textContent = ''; };
// The first pictures as they are in the finished file, read from it again
function preview(bytes, sheet, col) {
  if (bytes.length > 3e7) return; const w = new Workbook(bytes), all = pictures(w, w.sheets[sheet]).filter(p => p.path && p.row && p.col === col).sort((a, b) => a.row - b.row);
  for (const p of all.slice(0, 6)) { const d = el('figure'), i = el('img'), u = URL.createObjectURL(new Blob([w.files[p.path]])); shown.push(u); i.src = u; i.alt = ''; d.append(i, el('figcaption', `Row ${p.row}`)); $('preview').append(d); }
  $('more').textContent = all.length > 6 ? `and ${all.length - 6} more` : '';
}

function columns() {
  const rows = wb.rows(wb.sheets[$('sheet').value]), head = new Map(), score = new Map(); let last = 0;
  for (const { cells } of rows) for (const [c, v] of cells) { last = Math.max(last, c); if (!head.has(c)) head.set(c, v); if (/\.(jpe?g|png|webp|gif|bmp)([?#].*)?$/i.test(v.trim())) score.set(c, (score.get(c) || 0) + 1); }
  const label = c => `${numToCol(c)}: ${(head.get(c) || '(empty)').slice(0, 50)}`, best = [...score].sort((a, b) => b[1] - a[1])[0]?.[0];
  $('name').replaceChildren(); $('pic').replaceChildren(new Option(`New column at the end (${numToCol(last + 1)})`, last + 1));
  for (let c = 1; c <= last; c++) if (head.has(c)) $('name').add(new Option(label(c), c, false, c === best)); 
  for (let c = 1; c <= last; c++) $('pic').add(new Option(label(c), c));
  if (!last) say('This sheet is empty. Choose another one.', true); else say(best ? '' : 'I found no column with picture file names. Please choose the right column yourself.');
}
$('book').onchange = async () => {
  clear(); wb = null; $('cols').hidden = true; const f = $('book').files[0]; if (!f) { book = null; return photos(); }
  try { const t = await readTables(f); book = { name: f.name, zip: /\.zip$/i.test(f.name) ? f : null, cut: t?.cut || [], bytes: t ? t.bytes : new Uint8Array(await f.arrayBuffer()) }; wb = new Workbook(book.bytes); if (!wb.sheets.length) throw new Error('I found no sheet with cells in this workbook.'); $('sheet').replaceChildren(...wb.sheets.map((s, i) => new Option(s.name, i))); columns(); $('cols').hidden = false; }
  catch (e) { book = wb = null; say(e.message, true); } await photos();
};
$('sheet').onchange = () => { clear(); columns(); }; for (const i of ['name', 'pic', 'size']) $(i).onchange = clear;
async function photos() {
  clear(); pics = [...$('files').files, ...$('folder').files]; const z = book?.zip; if (z && !pics.some(p => p.name === z.name && p.size === z.size)) pics.push(z); $('count').textContent = '';
  try { if (pics.length) { const n = (await listPictures(pics)).length; $('count').textContent = n ? `${n} picture${n === 1 ? '' : 's'} found.` : 'No pictures found there. Supported: JPG, PNG, WebP, GIF, BMP (iPhone HEIC files are not).'; if (!n) pics = []; } }
  catch (e) { pics = []; $('count').textContent = e.message; } ready();
}
$('files').onchange = $('folder').onchange = photos;
function list(title, items) {
  if (!items.length) return; const d = el('details'), u = el('ul'); d.append(el('summary', `${title}: ${items.length}`), u);
  for (const x of items.slice(0, 200)) u.append(el('li', x)); if (items.length > 200) u.append(el('li', `and ${items.length - 200} more`)); $('lists').append(d);
}
$('go').onclick = async () => {
  clear(); busy = true; ready(); for (const e of document.querySelectorAll('input,select')) e.disabled = true; say('Working…');
  try {
    const r = await run(book.bytes, pics, { sheet: +$('sheet').value, nameCol: +$('name').value, picCol: +$('pic').value, box: +$('size').value }, (n, all) => { if (n % 5 === 0 || n === all) say(`Picture ${n} of ${all}…`); });
    $('lists').replaceChildren(); list('Text longer than an Excel cell can hold, so I cut it', book.cut); $('done').textContent = `${r.inserted} picture${r.inserted === 1 ? '' : 's'} put into the sheet.`;
    const line = m => `Row ${m.row}: ${m.name}` + (m.paths ? ` (${m.paths.slice(0, 4).join(', ')}${m.paths.length > 4 ? ', …' : ''})` : '');
    list('No picture found for', r.missing.map(line)); list('Several pictures have this name, so I left the row empty', r.double.map(line));
    list('A picture with this name is in a different folder than the cell says, so I left the row empty', r.folder.map(line)); list('The only picture with this name belongs to another record, so I left the row empty', r.record.map(line));
    list('The formula has no stored result. Open the workbook in Excel, save it, and try again', r.formula.map(m => `Row ${m.row}`)); list('Could not be read', r.broken.map(m => `Row ${m.row}: ${m.name}`));
    $('save').hidden = !r.inserted;
    if (r.inserted) { url = URL.createObjectURL(new Blob([r.bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' })); $('save').href = url; $('save').download = book.name.replace(/\.\w+$/, m => ' with pictures' + (/^\.xls[xm]$/i.test(m) ? m : '.xlsx')); }
    if (r.inserted) try { preview(r.bytes, +$('sheet').value, +$('pic').value); } catch { /* only a preview */ }
    $('result').hidden = false; say(r.inserted ? '' : 'No picture was put in. The lists below say why. Is it the right column?', !r.inserted);
  } catch (e) { say('Sorry, that did not work: ' + e.message, true); }
  busy = false; for (const e of document.querySelectorAll('input,select')) e.disabled = false; ready();
};
$('try').onclick = async () => {
  if (busy) return; try { fill($('book'), [table()]); fill($('files'), await drawn()); fill($('folder'), []); await $('book').onchange(); $('go').click(); } catch (e) { say('Sorry, that did not work: ' + e.message, true); }
};
ready();
