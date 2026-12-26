import { Workbook, cellName, parts, isPic } from './core.mjs';
import { listZip, readEntry } from './zipread.mjs';
export { Workbook, cellName };
const junk = n => /(^|\/)(__MACOSX\/|\._)/.test(n), stem = k => k.replace(/\.(jpe?g|png|webp|gif|bmp)$/, ''), under = k => k.replace(/\s+/g, '_');

// files: File[] (pictures and/or ZIPs) -> [{ key, folders, root, path, read() }]; root = the folder the user picked, whose name means little
export async function listPictures(files) {
  const out = [], add = (path, read, picked) => { if (!isPic(path) || junk(path)) return; const p = parts(path), key = p.pop(); out.push({ key, root: picked ? p.shift() : undefined, folders: p, path, read }); };
  for (const f of files) {
    if (/\.zip$/i.test(f.name)) for (const e of await listZip(f)) add(e.name, () => readEntry(f, e));
    else add(f.webkitRelativePath || f.name, async () => f, !!f.webkitRelativePath);
  }
  return out;
}
const plainName = k => k.trim().replace(/\s+/g, '_').replace(/[^-\p{L}\p{N}_.]/gu, '');
const idText = v => String(v).trim().toLowerCase().replace(/^uuid:/, '');
// rows: [{ r, cells }]. Returns find(row, value, heading) -> { hit } | { why: 'missing' | 'double' | 'folder' | 'record', paths }
export function matcher(pics, rows) {
  const by = fn => { const m = new Map(); for (const p of pics) { const k = fn(p.key); m.has(k) ? m.get(k).push(p) : m.set(k, [p]); } return m; };
  const exact = by(k => k), und = by(under), bare = by(stem), ids = new Map(), short = new Map();
  // Folder names of 6 or more characters that also stand in a cell tell which row(s) a picture belongs to. Short ones ("1", "2") could be any number.
  for (const { r, cells } of rows) for (const v of cells.values()) { const k = idText(v); const m = k.length >= 6 ? ids : short; (m.get(k) || m.set(k, new Set()).get(k)).add(r); }
  const owners = new Map(pics.map(p => [p, ids.get([...p.folders].reverse().find(f => ids.has(f)))]));
  // A short folder name never chooses a picture. It only stops one from being shared: if the row it points to asks for the same file name, the picture is that row's.
  const wants = new Map(rows.map(({ r, want }) => [r, want]));
  const taken = (h, r, name) => { for (const f of h.folders) { const o = short.get(f); if (o && !o.has(r) && [...o].some(x => wants.get(x) === name)) return true; } return false; };
  return ({ r }, value, heading) => {
    const { name, folders, link } = cellName(value); if (!name) return { why: 'missing' };
    let hits = exact.get(name) || und.get(under(name)) || (isPic(name) || heading || link || folders.length ? null : bare.get(name)) || [];
    // Survey servers drop brackets and the like from file names. Only inside the record's own folder is that safe to match.
    if (!hits.length && !link) hits = pics.filter(p => owners.get(p)?.has(r) && plainName(p.key) === plainName(name));
    if (!hits.length) return { why: 'missing' }; const paths = hits.map(h => h.path);
    if (folders.length) { hits = hits.filter(h => { for (let i = 1; i <= Math.min(folders.length, h.folders.length); i++) if (folders.at(-i) !== h.folders.at(-i)) return false; return true; }); if (!hits.length) return { why: 'folder', paths }; }
    hits = hits.filter(h => owners.get(h) ? owners.get(h).has(r) : !(hits.length === 1 && taken(h, r, name))); if (!hits.length) return { why: 'record', paths };
    const own = hits.filter(h => owners.get(h)); if (own.length) hits = own;
    return hits.length > 1 ? { why: 'double', paths: hits.map(h => h.path) } : { hit: hits[0] };
  };
}
const draw = (img, a, b) => { const c = new OffscreenCanvas(a, b), g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, a, b); g.imageSmoothingQuality = 'high'; g.drawImage(img, 0, 0, a, b); return c; };
// Firefox skips pixels when it shrinks a large photo in one go, which makes text in it unreadable. Halving step by step avoids that, but is slow elsewhere.
// So try it once: a fine black and white pattern must come out as an even grey.
let isCrude; function crude() {
  if (isCrude == null) {
    const c = new OffscreenCanvas(960, 960), g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, 960, 960); g.fillStyle = '#000'; for (let y = 0; y < 320; y++) for (let x = y % 2; x < 320; x += 2) g.fillRect(x * 3, y * 3, 3, 3);
    const d = draw(c, 60, 60).getContext('2d').getImageData(0, 0, 60, 60).data; let lo = 255, hi = 0; for (let i = 0; i < d.length; i += 4) { lo = Math.min(lo, d[i]); hi = Math.max(hi, d[i]); } isCrude = hi - lo > 60;
  }
  return isCrude;
}
async function thumb(blob, box, sharp) {
  const bmp = await createImageBitmap(blob); // applies the photo's own rotation mark
  const k = Math.min(1, box / bmp.width, box / bmp.height), w = Math.max(1, Math.round(bmp.width * k)), h = Math.max(1, Math.round(bmp.height * k));
  const s = Math.min(sharp, bmp.width / w), W = Math.max(1, Math.round(w * s)), H = Math.max(1, Math.round(h * s));
  let cv = bmp; if (crude()) while (cv.width >= 2 * W && cv.height >= 2 * H && cv.width >= 4) cv = draw(cv, Math.max(W, cv.width >> 1), Math.max(H, cv.height >> 1));
  cv = draw(cv, W, H); bmp.close();
  return { w, h, ext: 'jpeg', bytes: new Uint8Array(await (await cv.convertToBlob({ type: 'image/jpeg', quality: .82 })).arrayBuffer()) };
}
// opts: { sheet: index, nameCol, picCol, box: px, sharp } ; several rows may use the same picture
export async function run(bookBytes, files, { sheet = 0, nameCol, picCol, box = 120, sharp = 2 }, progress = () => {}) {
  const wb = new Workbook(bookBytes), sh = wb.sheets[sheet], all = wb.rows(sh), rows = all.filter(x => x.cells.get(nameCol));
  const find = matcher(await listPictures(files), all.map(({ r, cells }) => ({ r, want: cellName(cells.get(nameCol) || '').name, cells: new Map([...cells].filter(([c]) => c !== nameCol)) })));
  const jobs = [], skipped = { missing: [], double: [], folder: [], record: [], formula: all.filter(x => x.empty.has(nameCol)).map(x => ({ row: x.r, name: '' })) }, broken = [], cache = new Map();
  const named = rows.some(x => isPic(cellName(x.cells.get(nameCol)).name));
  for (const [i, row] of rows.entries()) {
    // a heading such as "photo" above names like "x.jpg" must not find photo.jpg, and is not a missing picture
    const name = row.cells.get(nameCol), top = i === 0 && !isPic(cellName(name).name), f = find(row, name, top && named);
    if (f.hit) jobs.push({ row: row.r, name, hit: f.hit }); else if (!(top && f.why === 'missing')) skipped[f.why].push({ row: row.r, name, paths: f.paths });
  }
  const pics = []; let done = 0;
  for (const j of jobs) {
    try { if (!cache.has(j.hit)) cache.set(j.hit, await thumb(await j.hit.read(), box, sharp)); pics.push({ row: j.row, col: picCol, name: j.name, ...cache.get(j.hit) }); }
    catch (e) { broken.push({ row: j.row, name: j.name, why: String(e.message || e) }); }
    progress(++done, jobs.length);
  }
  wb.insert(sh, pics); if (pics.length && typeof DOMParser !== 'undefined') wb.check(sh, pics.length, DOMParser);
  return { bytes: wb.save(), inserted: pics.length, ...skipped, broken };
}
