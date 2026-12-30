import { Workbook, numToCol } from './core.mjs';
import { withPictures, fill } from './example.mjs';
import { pictures, plan, nameRow, mergedRows, columnNames, zipBlob } from './out.mjs';
const $ = id => document.getElementById(id), el = (t, txt) => { const e = document.createElement(t); if (txt != null) e.textContent = txt; return e; };
const TYPES = { jpg: 'image/jpeg', jpeg: 'image/jpeg', png: 'image/png', gif: 'image/gif', webp: 'image/webp', bmp: 'image/bmp', svg: 'image/svg+xml' };
let wb = null, rows = [], list = [], xml = '', counts = [], result = null, title = '', urls = [];
const say = (m, bad) => { $('msg').textContent = m; $('msg').className = bad ? 'bad' : ''; };
const link = (bytes, type) => { const u = URL.createObjectURL(new Blob([bytes], { type })); urls.push(u); return u; };
const plural = (n, w) => `${n} ${w}${n === 1 ? '' : 's'}`;

const heading = () => $('head').checked ? rows.find(r => r.cells.size)?.r : 0;
function sheet() {
  const s = wb.sheets[$('sheet').value]; rows = wb.rows(s); list = pictures(wb, s); xml = wb.text(s.path);
  const first = heading(), head = new Map(), by = new Map(); let best = 0, most = -1;
  for (const { r, cells } of rows) for (const [c, v] of cells) { if (!head.has(c)) { head.set(c, v); by.set(c, new Map()); } if (r !== first) by.get(c).set(r, v); }
  // Suggest the column that gives the most pictures a name of their own
  const cols = [...head.keys()].sort((a, b) => a - b);
  for (const c of cols) { const m = by.get(c), set = new Set(m.keys()), root = mergedRows(xml, c), n = new Set(list.map(p => m.get(nameRow(p, set, root).row)).filter(Boolean)).size; if (n > most) { most = n; best = c; } }
  $('name').replaceChildren(...cols.map(c => new Option(`${numToCol(c)}: ${head.get(c).slice(0, 50)}`, c, false, c === best)));
  show();
}
function show() {
  for (const u of urls) URL.revokeObjectURL(u); urls = []; $('result').hidden = true; $('lists').replaceChildren(); $('preview').replaceChildren(); say('');
  if (!list.length) return say('I found no pictures on this sheet. If the workbook has others, choose another one.', true);
  const c = +$('name').value, s = wb.sheets[$('sheet').value], others = counts.reduce((a, b) => a + b, 0) - counts[$('sheet').value];
  result = plan(list, columnNames(wb, s, rows, c, heading()), s.name, mergedRows(xml, c));
  const named = result.files.filter(f => f.named).length; $('done').textContent = `${plural(result.files.length, 'picture')} found, ${named} with a name`;
  for (const f of result.files.slice(0, 12)) {
    const d = el('figure'), type = TYPES[f.path.split('.').pop().toLowerCase()], i = el(type ? 'img' : 'div', type ? null : 'no preview'); if (type) { i.src = link(wb.files[f.path], type); i.alt = ''; }
    d.append(i, el('figcaption', `${f.name.split('/').pop()}${f.row ? `, row ${f.row}` : ''}`)); $('preview').append(d);
  }
  $('more').textContent = result.files.length > 12 ? `and ${result.files.length - 12} more` : '';
  $('others').textContent = others ? `${plural(others, 'more picture')} on other sheets. Choose them above and save them separately.` : '';
  const where = p => p.row ? `${numToCol(p.col)}${p.row}` : 'not tied to a cell';
  const lines = (t, items, text = where) => { if (!items.length) return; const d = el('details'), u = el('ul'); d.append(el('summary', `${t}: ${items.length}`), u); for (const x of items.slice(0, 200)) u.append(el('li', text(x))); if (items.length > 200) u.append(el('li', `and ${items.length - 200} more`)); $('lists').append(d); };
  lines('No name next to the upper half of these pictures. They go into the folder “without a name”', result.none);
  lines('Next to several names, in a group or near hidden rows, so I did not guess. They go into the folder “without a name”', result.several);
  lines('Different cells give the same file name. Please check which picture is which', result.clash, x => `Row ${x.row}: ${x.text.slice(0, 80)} → ${x.name}`);
  lines('Not saved: linked pictures, results of the IMAGE function, or pictures from WPS Office cells', result.unsaved);
  $('save').hidden = !result.files.length; $('result').hidden = false;
}
$('book').onchange = async () => {
  wb = null; $('cols').hidden = $('result').hidden = true; const f = $('book').files[0]; if (!f) return say('');
  say(f.size > 5e8 ? 'Reading… This file is very large. If the page crashes, your computer has too little free memory for it: split the workbook and try again.' : 'Reading…'); await new Promise(r => setTimeout(r, 30));
  try { title = f.name.replace(/\.\w+$/, ''); wb = new Workbook(new Uint8Array(await f.arrayBuffer())); if (!wb.sheets.length) throw new Error('I found no sheet with cells in this workbook.');
    counts = wb.sheets.map(s => pictures(wb, s).length); const most = Math.max(0, counts.findIndex(x => x > 0));
    $('sheet').replaceChildren(...wb.sheets.map((s, i) => new Option(`${s.name} (${plural(counts[i], 'picture')})`, i, false, i === most))); $('cols').hidden = false; sheet(); }
  catch (e) { wb = null; $('cols').hidden = true; say(e.message, true); }
};
$('try').onclick = async () => { try { fill($('book'), [await withPictures()]); await $('book').onchange(); } catch (e) { say('Sorry, that did not work: ' + e.message, true); } };
$('sheet').onchange = sheet; $('head').onchange = $('name').onchange = show;
$('save').onclick = () => {
  try {
    const u = URL.createObjectURL(zipBlob(result.files, p => wb.files[p])), a = el('a'); urls.push(u); a.href = u; a.download = `${title} pictures.zip`; document.body.append(a); a.click(); a.remove();
  } catch (e) { say('Sorry, that did not work: ' + e.message, true); }
};
