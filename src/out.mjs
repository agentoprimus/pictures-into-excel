// Finds the pictures of a worksheet and the row each one belongs to.
import { attr, readRels, relsOf, resolve, colToNum, numToCol } from './core.mjs';

const EMU_PT = 12700; // per point
const all = (xml, name) => [...(xml || '').matchAll(new RegExp(`<((?:\\w+:)?${name})(\\s[^>]*?)?(?:/>|>([\\s\\S]*?)</\\1>)`, 'g'))].map(m => ({ tag: m[2] || '', body: m[3] || '' }));
const num = (xml, name) => +(xml.match(new RegExp(`<(?:\\w+:)?${name}>\\s*(-?\\d+)`))?.[1] ?? 0);

// Row positions in points, from the stored heights
function rowScale(xml) {
  const std = +(attr(xml.match(/<sheetFormatPr[^>]*>/)?.[0] || '', 'defaultRowHeight') || 15), heights = new Map(); let last = 0;
  for (const m of xml.matchAll(/<row(\s[^>]*?)?\/?>/g)) {
    const t = m[1] || '', r = +(attr(t, 'r') || last + 1), h = /^(1|true)$/.test(attr(t, 'hidden') || '') ? 0 : +(attr(t, 'ht') ?? std); last = r;
    if (h !== std) heights.set(r, h);
  }
  const special = [...heights].sort((a, b) => a[0] - b[0]), sums = [0]; for (const [, h] of special) sums.push(sums.at(-1) + h - std);
  const height = r => heights.get(r) ?? std;
  return {
    height,
    top(row) { let a = 0, b = special.length; while (a < b) { const m = (a + b) >> 1; if (special[m][0] < row) a = m + 1; else b = m; } return (row - 1) * std + sums[a]; },
    // the row that contains the point `y` points below the top of `row`
    at(row, y) { let n = 0; while (y >= height(row) && n++ < 1e5) { y -= height(row); row++; } return row; },
  };
}

// Pictures that lie on top of the cells. unsure: the row cannot be known
function floating(book, sheet, xml) {
  const tag = xml.match(/<drawing\s[^>]*>/); if (!tag) return [];
  const id = attr(tag[0], 'r:id') ?? attr(tag[0], '\\w+:id'), rel = readRels(book.text(relsOf(sheet.path))).find(r => r.id === id); if (!rel) return [];
  const path = resolve(sheet.path, rel.target), dx = (book.text(path) || '').replace(/<(?:\w+:)?Fallback(?:\s[^>]*)?\/>/g, '').replace(/<(\w+:)?Fallback[\s>][\s\S]*?<\/\1Fallback>/g, '');
  const rels = new Map(readRels(book.text(relsOf(path))).map(r => [r.id, r])), scale = rowScale(xml), out = [], belowHidden = new Map();
  for (const kind of ['twoCellAnchor', 'oneCellAnchor', 'absoluteAnchor']) for (const a of all(dx, kind)) {
    const pics = all(a.body, 'pic'); if (!pics.length) continue;
    const from = all(a.body, 'from')[0]?.body, to = all(a.body, 'to')[0]?.body, ext = a.body.match(/<(?:\w+:)?ext\s[^>]*cy="(\d+)"/);
    let row = null, col = null, rows = [], unsure = false;
    if (from) {
      const first = num(from, 'row') + 1; row = first; col = num(from, 'col') + 1;
      const off = Math.min(num(from, 'rowOff') / EMU_PT, scale.height(row));
      const h = to ? scale.top(num(to, 'row') + 1) + Math.min(num(to, 'rowOff') / EMU_PT, scale.height(num(to, 'row') + 1)) - scale.top(row) - off : ext ? +ext[1] / EMU_PT : 0;
      if (h > 0) {
        row = scale.at(first, off + h / 2 - .01); let touched = 0, steps = 0; // exactly half and half: the upper row
        // Every row of which the picture covers at least half, down to the row with its centre. A name further down belongs to the next picture.
        for (let r = first, y = -off; y < h && steps++ < 1e4; y += scale.height(r), r++) {
          const seen = Math.min(h, y + scale.height(r)) - Math.max(0, y); if (seen > 2) touched++;
          if (r === row || (r < row && seen > 0 && seen >= scale.height(r) / 2)) rows.push(r);
        }
        unsure = pics.length > 1 && touched > 1; // a group over several rows
        for (let r = first, n = 0; r <= row && n++ < 1e4; r++) if (scale.height(r) === 0) unsure = true; // lies on a hidden row, so it may be that row's picture
        // Only a strip is left above a hidden row: the rest of the picture is folded away with that row
        const last = to ? num(to, 'row') + 1 : scale.at(first, off + h), y0 = scale.top(row) - scale.top(first) - off, part = Math.min(h, y0 + scale.height(row)) - Math.max(0, y0);
        if (part < scale.height(row) / 2) for (let r = row + 1, n = 0; r <= last && n++ < 1e4; r++) if (scale.height(r) === 0) unsure = true;
      } else rows.push(row);
      if (first > 1 && scale.height(first - 1) === 0) belowHidden.set(first, (belowHidden.get(first) || 0) + 1);
    }
    for (const p of pics) {
      const blip = p.body.match(/<(?:\w+:)?blip\s[^>]*>/)?.[0] || '', r = rels.get(attr(blip, 'r:embed') ?? attr(blip, '\\w+:embed'));
      out.push({ row, col, rows, unsure, first: from ? num(from, 'row') + 1 : null, kind: 'floating', path: r && r.mode !== 'External' ? resolve(path, r.target) : null });
    }
  }
  // Some programs move the pictures of hidden rows to the next visible row. Then nobody can tell which one belongs there.
  for (const p of out) if (belowHidden.get(p.first) > 1) p.unsure = true;
  return out;
}

// Excel 365 "Place in Cell": cell -> metadata -> rich value -> relationship -> file
function inCell(book, sheet, xml) {
  if (!/\svm\s*=/.test(xml)) return [];
  const rels = readRels(book.text(relsOf(book.path))), part = end => { const r = rels.find(x => x.type.endsWith(end)); return r ? resolve(book.path, r.target) : null; };
  const meta = book.text(part('/sheetMetadata')), relPath = part('/richValueRel'), values = book.text(part('/rdRichValue')), shapes = book.text(part('/rdRichValueStructure'));
  if (!meta || !relPath || !values || !shapes) return [];
  const types = all(all(meta, 'metadataTypes')[0]?.body, 'metadataType').map(t => attr(t.tag, 'name'));
  const rich = all(meta, 'futureMetadata').find(f => attr(f.tag, 'name') === 'XLRICHVALUE'), future = all(rich?.body, 'bk').map(b => attr(b.body.match(/<(?:\w+:)?rvb\s[^>]*>/)?.[0] || '', 'i'));
  const cellValues = all(all(meta, 'valueMetadata')[0]?.body, 'bk').map(b => all(b.body, 'rc').find(rc => types[+attr(rc.tag, 't') - 1] === 'XLRICHVALUE'));
  const rv = all(values, 'rv'), st = all(shapes, 's').map(s => all(s.body, 'k').map(k => attr(k.tag, 'n')));
  const ids = [...(book.text(relPath) || '').matchAll(/<(?:\w+:)?rel\s[^>]*>/g)].map(m => attr(m[0], 'r:id') ?? attr(m[0], '\\w+:id'));
  const files = new Map(readRels(book.text(relsOf(relPath))).map(r => [r.id, r])), out = [];
  for (const m of xml.matchAll(/<c\s[^>]*?\bvm\s*=[^>]*>/g)) {
    const ref = attr(m[0], 'r'), rc = cellValues[+attr(m[0], 'vm') - 1], v = rc && rv[+future[+attr(rc.tag, 'v')]]; if (!ref || !v) continue;
    const at = (st[+attr(v.tag, 's')] || []).indexOf('_rvRel:LocalImageIdentifier'); if (at < 0) continue; // other rich values, e.g. stocks
    const r = files.get(ids[+all(v.body, 'v')[at]?.body]);
    out.push({ row: +ref.replace(/\D+/g, ''), rows: [+ref.replace(/\D+/g, '')], col: colToNum(ref.replace(/\d+/g, '')), kind: 'cell', path: r && r.mode !== 'External' ? resolve(relPath, r.target) : null });
  }
  return out;
}

// Cells that show a picture which is not stored like the others: the IMAGE function and the in-cell pictures of WPS Office
function formulaPictures(xml, known) {
  const out = []; if (!/\b(?:IMAGE|DISPIMG)\(/.test(xml)) return out;
  for (const m of xml.matchAll(/<c(\s(?:[^>]*[^>\/])?)>((?:(?!<\/c>)[\s\S])*?)<\/c>/g)) if (/<f[^>]*>[^<]*\b(?:IMAGE|DISPIMG)\(/.test(m[2])) {
    const ref = attr(m[1], 'r'); if (ref && !known.has(ref)) out.push({ row: +ref.replace(/\D+/g, ''), col: colToNum(ref.replace(/\d+/g, '')), rows: [], kind: 'formula', path: null });
  }
  return out;
}

// -> [{ row, col, rows, unsure, kind, path }] from top to bottom; row is null for a picture that is not tied to a cell, path is null for one that cannot be saved
export function pictures(book, sheet) {
  const xml = book.text(sheet.path), cells = inCell(book, sheet, xml), known = new Set(cells.map(p => numToCol(p.col) + p.row));
  return [...floating(book, sheet, xml), ...cells, ...formulaPictures(xml, known)].map(p => ({ ...p, path: p.path && book.files[p.path] ? p.path : null }))
    .sort((a, b) => (a.row ?? Infinity) - (b.row ?? Infinity) || a.col - b.col);
}

const ERROR = /^#(?:N\/A|REF!|VALUE!|NAME\?|DIV\/0!|NULL!|NUM!|SPILL!|CALC!|GETTING_DATA|FIELD!|BLOCKED!|CONNECT!|UNKNOWN!|BUSY!)$/;
// Texts of one column: Map(row -> text) and the original values. Numbers with a format like 00000 and dates look as they do in the sheet; error values are no names.
export function columnNames(book, sheet, rows, col, skipRow) {
  const rels = readRels(book.text(relsOf(book.path))), st = rels.find(r => r.type.endsWith('/styles')), css = st ? book.text(resolve(book.path, st.target)) || '' : '';
  const codes = new Map([...css.matchAll(/<numFmt\s[^>]*>/g)].map(m => [attr(m[0], 'numFmtId'), attr(m[0], 'formatCode')]));
  const xfs = [...(css.match(/<cellXfs[\s\S]*?<\/cellXfs>/)?.[0] || '').matchAll(/<xf\s[^>]*>/g)].map(m => attr(m[0], 'numFmtId') || '0'), styles = new Map(), letters = numToCol(col);
  for (const m of book.text(sheet.path).matchAll(new RegExp(`<c\\s[^>]*?\\br="${letters}(\\d+)"[^>]*>`, 'g'))) { const s = attr(m[0], 's'); if (s && !attr(m[0], 't')) styles.set(+m[1], xfs[+s]); }
  const shift = /date1904="(?:1|true)"/.test(book.text(book.path)) ? 1462 : 0, out = new Map();
  for (const { r, cells } of rows) {
    let v = cells.get(col); if (!v || r === skipRow || ERROR.test(v.trim())) continue;
    const id = styles.get(r), full = (codes.get(id) || '').split(';')[0], code = full.replace(/"[^"]*"|\\.|\[[^\]]*\]|_./g, ''), elapsed = /\[[hms]+\]/i.test(full);
    const zeros = full.match(/^((?:"[^"]*"|\\.)*)(0{2,})((?:"[^"]*"|\\.)*)$/), plain = x => x.replace(/"([^"]*)"|\\(.)/g, (_, a, b) => a ?? b);
    if (id != null && /^\d+(\.\d+)?(E[+-]?\d+)?$/i.test(v)) {
      const n = +v, p = x => String(x).padStart(2, '0');
      if (zeros) v = plain(zeros[1]) + String(Math.round(n)).padStart(zeros[2].length, '0') + plain(zeros[3]);
      else if (!elapsed && /[ymd]/i.test(code) && !/[#0?]/.test(code) || (+id >= 14 && +id <= 17) || +id === 22) {
        const d = new Date(Math.round((n + shift - 25569) * 86400) * 1000);
        if (n >= 61 && !isNaN(d)) v = `${d.getUTCFullYear()}-${p(d.getUTCMonth() + 1)}-${p(d.getUTCDate())}` + (n % 1 ? ` ${p(d.getUTCHours())}-${p(d.getUTCMinutes())}` : '');
      }
    }
    out.set(r, v);
  }
  return out;
}

// Chooses the row whose name a picture gets. rowsWithName: Set of row numbers.
// -> { row } or { why: 'none' | 'several' }: a picture next to two names is not guessed
// A merged cell counts for all its rows: root maps them to the row that holds the text.
export function mergedRows(xml, col) {
  const root = new Map();
  for (const m of xml.matchAll(/<mergeCell\s[^>]*ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/g)) if (colToNum(m[1]) <= col && col <= colToNum(m[3]) && +m[4] - +m[2] < 1e5) for (let r = +m[2] + 1; r <= +m[4]; r++) root.set(r, +m[2]);
  return root;
}
export function nameRow(p, rowsWithName, root = new Map()) {
  if (p.unsure) return { why: 'several' };
  const hits = [...new Set(p.rows.map(r => root.get(r) ?? r))].filter(r => rowsWithName.has(r));
  return hits.length === 1 ? { row: hits[0] } : { why: hits.length ? 'several' : 'none' };
}

const PIC = /\.(jpe?g|png|webp|gif|bmp|tiff?|emf|wmf|svg|heic)$/i;
// A cell's text as a file name that Windows, macOS and Linux accept
export function safeName(text) {
  let s = String(text).normalize('NFC').replace(/[\\/:*?"<>|\u0000-\u001f\u007f\u200e\u200f\u202a-\u202e]+/g, '_').replace(/\s+/g, ' ').trim().replace(PIC, '');
  s = [...s].slice(0, 100).join('').replace(/^\.+/, '').replace(/[. ]+$/, '');
  return /^(con|prn|aux|nul|com\d|lpt\d)$/i.test(s.split('.')[0]) ? '_' + s : s;
}
// names: Map(row -> text). -> { files: [{ name, path, row, col, named }], none, several, unsaved, clash: [{ row, text, name }] }
export function plan(list, names, sheetName, root) {
  const usable = new Map([...names].map(([r, t]) => [r, safeName(t)]).filter(([, t]) => t)), rows = new Set(usable.keys());
  const out = { files: [], none: [], several: [], unsaved: [], clash: [] }, used = new Set(), counter = new Map(), texts = new Map(), key = s => s.toLowerCase();
  for (const [r, t] of usable) { const k = key(t); (texts.get(k) || texts.set(k, new Set()).get(k)).add(names.get(r).trim()); }
  const put = (folder, base, p, named) => {
    const ext = p.path.match(/\.(\w{1,5})$/)?.[1].toLowerCase().replace('jpeg', 'jpg') || 'png', c = key(folder + base + '.' + ext); let n = counter.get(c) || 1, name = n > 1 ? `${base} (${n})` : base;
    // "SKU1 (2)" must not take the name of a row that is really called that
    while (used.has(key(`${folder}${name}.${ext}`)) || (n > 1 && !folder && texts.has(key(name)))) name = `${base} (${++n})`;
    counter.set(c, n); used.add(key(`${folder}${name}.${ext}`)); const file = { name: `${folder}${name}.${ext}`, path: p.path, row: p.row, col: p.col, named }; out.files.push(file);
    // Different cells that give the same file name, for example SKU/1 and SKU?1
    if (named && texts.get(key(base)).size > 1) out.clash.push({ row: p.row, text: names.get(p.row), name: file.name });
  };
  for (const p of list) {
    if (!p.path) { out.unsaved.push(p); continue; }
    const hit = nameRow(p, rows, root); if (hit.row) { put('', usable.get(hit.row), { ...p, row: hit.row }, true); continue; }
    out[hit.why].push(p); put('without a name/', safeName(sheetName) + (p.row ? ` row ${p.row}` : ' no row'), p, false);
  }
  return out;
}

// Stored (not compressed) ZIP. Every picture is handed to the browser once, however often it is used.
const TABLE = Uint32Array.from({ length: 256 }, (_, n) => { for (let k = 0; k < 8; k++) n = n & 1 ? 0xedb88320 ^ (n >>> 1) : n >>> 1; return n; });
export const crc32 = b => { let c = -1; for (let i = 0; i < b.length; i++) c = TABLE[(c ^ b[i]) & 255] ^ (c >>> 8); return ~c >>> 0; };
export function zipBlob(files, bytesOf) {
  const LIMIT = 0xfffffffe, blobs = new Map(), parts = [], central = []; let at = 0, size = 0;
  if (files.length > 65534) throw new Error(`${files.length} pictures are too many for one ZIP file. Split the workbook first.`);
  for (const f of files) {
    if (!blobs.has(f.path)) { const b = bytesOf(f.path); blobs.set(f.path, { blob: new Blob([b]), crc: crc32(b), n: b.length }); }
    const { blob, crc, n } = blobs.get(f.path), name = new TextEncoder().encode(f.name), head = new Uint8Array(30 + name.length), dir = new Uint8Array(46 + name.length), h = new DataView(head.buffer), d = new DataView(dir.buffer);
    // version 2.0, UTF-8 names, stored, 1980-01-01
    h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0x800, true); h.setUint16(12, 33, true); h.setUint32(14, crc, true); h.setUint32(18, n, true); h.setUint32(22, n, true); h.setUint16(26, name.length, true); head.set(name, 30);
    d.setUint32(0, 0x02014b50, true); d.setUint16(4, 20, true); d.setUint16(6, 20, true); d.setUint16(8, 0x800, true); d.setUint16(14, 33, true); d.setUint32(16, crc, true); d.setUint32(20, n, true); d.setUint32(24, n, true); d.setUint16(28, name.length, true); d.setUint32(42, at, true); dir.set(name, 46);
    parts.push(head, blob); central.push(dir); at += head.length + n; size += dir.length;
    if (at + size > LIMIT) throw new Error('The pictures are more than 4 GB together. Split the workbook first.');
  }
  const end = new DataView(new ArrayBuffer(22)); end.setUint32(0, 0x06054b50, true); end.setUint16(8, files.length, true); end.setUint16(10, files.length, true); end.setUint32(12, size, true); end.setUint32(16, at, true);
  return new Blob([...parts, ...central, end.buffer], { type: 'application/zip' });
}
