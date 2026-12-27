// Puts pictures into an .xlsx by editing only the parts that must change; every other part is copied byte for byte.
import { unzipSync, zipSync, strToU8, strFromU8 } from 'fflate';

const EMU = 9525; // per pixel
const esc = s => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const unesc = s => s.replace(/&#x([0-9a-f]+);/gi, (_, h) => String.fromCodePoint(parseInt(h, 16))).replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(+d))
  .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
export const attr = (tag, name) => { const m = tag.match(new RegExp(`(?:^|\\s)${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`)); return m ? unesc(m[1] ?? m[2]) : null; };
export const colToNum = c => [...c].reduce((n, x) => n * 26 + x.charCodeAt(0) - 64, 0);
export const numToCol = n => { let s = ''; while (n > 0) { s = String.fromCharCode(65 + (n - 1) % 26) + s; n = Math.floor((n - 1) / 26); } return s; };

const dir = p => p.slice(0, p.lastIndexOf('/') + 1);
export const relsOf = p => dir(p) + '_rels/' + p.slice(p.lastIndexOf('/') + 1) + '.rels';
export function resolve(base, target) {
  if (target.startsWith('/')) return target.slice(1);
  const out = dir(base).split('/').filter(Boolean);
  for (const x of target.split('/')) { if (x === '..') out.pop(); else if (x && x !== '.') out.push(x); }
  return out.join('/');
}
export const readRels = xml => [...(xml || '').matchAll(/<(?:\w+:)?Relationship\s[^>]*>/g)].map(m => ({ id: attr(m[0], 'Id'), type: attr(m[0], 'Type'), target: attr(m[0], 'Target'), mode: attr(m[0], 'TargetMode') }));
const EMPTY_RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
function addRel(xml, type, target) {
  xml = (xml || EMPTY_RELS).replace(/<Relationships([^>]*)\/>/, '<Relationships$1></Relationships>');
  const ids = new Set(readRels(xml).map(r => r.id)); let n = ids.size + 1; while (ids.has('rId' + n)) n++;
  return ['rId' + n, xml.replace(/<\/Relationships>/, `<Relationship Id="rId${n}" Type="${type}" Target="${esc(target)}"/></Relationships>`)];
}
// Brings a part into one plain form with the same meaning: no comments, no CDATA, and <row> where a program wrote <x:row>.
function main(xml) {
  if (xml == null) return xml;
  xml = xml.replace(/<!--[\s\S]*?-->|<!\[CDATA\[([\s\S]*?)\]\]>/g, (_, c) => c == null ? '' : esc(c));
  const m = xml.match(/<(\w+):(?:worksheet|workbook|sst|Relationships|Types)[\s>]/); if (!m) return xml; const p = m[1];
  if (/\sxmlns\s*=/.test(xml.match(/<\w+:(?:worksheet|workbook|sst|Relationships|Types)[^>]*>/)[0])) throw new Error('This workbook uses a file layout that is not supported.');
  return xml.replace(new RegExp(`<(/?)${p}:`, 'g'), '<$1').replace(new RegExp(`\\sxmlns:${p}\\s*=`), ' xmlns=');
}
// Same text with nested blocks blanked out (equal length), so that a search only finds direct children of <worksheet>.
const topLevel = xml => xml.replace(/<(conditionalFormatting|autoFilter|sortState|customSheetViews|dataValidations|extLst)(?=[\s>])[\s\S]*?<\/\1>/g, (all, n) => n === 'extLst' ? all : ' '.repeat(all.length));
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

export class Workbook {
  constructor(bytes) {
    if (bytes[0] === 0xd0 && bytes[1] === 0xcf) throw new Error('This is an old .xls file or a password-protected workbook. Open it in Excel or LibreOffice and save it as a normal .xlsx without a password.');
    try { this.files = unzipSync(bytes); } catch { throw new Error('This is not an .xlsx workbook, or the file is damaged.'); }
    const root = readRels(this.text('_rels/.rels')).find(r => r.type.endsWith('/officeDocument'));
    if (!root || !this.text(resolve('', root.target))) throw new Error('This is not an .xlsx workbook.');
    if (root.type.includes('purl.oclc.org')) throw new Error('This workbook is saved as "Strict Open XML". Save it as a normal "Excel Workbook (.xlsx)" first.');
    this.path = resolve('', root.target);
    if (!/\.xml$/i.test(this.path)) throw new Error('This kind of workbook (.xlsb) is not supported. Save it as .xlsx first.');
    const rels = readRels(this.text(relsOf(this.path)));
    this.sheets = [...this.text(this.path).matchAll(/<sheet\s[^>]*>/g)].map(m => {
      const id = attr(m[0], 'r:id') ?? attr(m[0], '\\w+:id'); const r = rels.find(x => x.id === id);
      return { name: attr(m[0], 'name'), path: r && resolve(this.path, r.target), type: r?.type };
    }).filter(s => s.type?.endsWith('/worksheet'));
    const ss = rels.find(r => r.type.endsWith('/sharedStrings'));
    this.strings = ss ? [...this.text(resolve(this.path, ss.target)).matchAll(/<si(?:\s[^>]*)?(?:\/>|>([\s\S]*?)<\/si>)/g)].map(m => plain(m[1] || '')) : [];
  }
  text(p) { const f = this.files[p]; return f ? main(strFromU8(f)) : null; }

  // rows -> [{ r, cells: Map(columnNumber -> text) }]
  rows(sheet) {
    const xml = this.text(sheet.path), out = []; let last = 0;
    for (const m of xml.matchAll(/<row(\s[^>]*?)?(?:\/>|>([\s\S]*?)<\/row>)/g)) {
      const r = +(attr(m[1] || '', 'r') || last + 1); last = r; const cells = new Map(), empty = new Set(); let c = 0;
      for (const k of (m[2] || '').matchAll(/<c(\s[^>]*?)?(?:\/>|>([\s\S]*?)<\/c>)/g)) {
        const ref = attr(k[1] || '', 'r'); c = ref ? colToNum(ref.replace(/\d+/g, '')) : c + 1;
        const t = attr(k[1] || '', 't'), v = k[2]?.match(/<v(?:\s[^>]*)?>([\s\S]*?)<\/v>/)?.[1];
        const val = t === 's' ? this.strings[+v] : t === 'inlineStr' ? plain(k[2] || '') : v != null ? unesc(v) : '';
        if (val) cells.set(c, val); else if (/<f[\s>\/]/.test(k[2] || '') && !v && t !== 'str') empty.add(c); // a formula whose result was never stored
      }
      out.push({ r, cells, empty });
    }
    return out;
  }

  // pictures: [{ row, col, bytes, ext: 'jpeg'|'png', w, h, name }], w/h = shown size in pixels
  insert(sheet, pictures, { pad = 3 } = {}) {
    if (!pictures.length) return;
    let xml = this.text(sheet.path);
    const rowH = new Map(), colW = new Map();
    for (const p of pictures) { rowH.set(p.row, Math.max(rowH.get(p.row) || 0, p.h + 2 * pad)); colW.set(p.col, Math.max(colW.get(p.col) || 0, p.w + 2 * pad)); }
    xml = growRows(xml, rowH); xml = growCols(xml, colW);

    // drawing part: extend the sheet's own one, or make a new one
    const srels = relsOf(sheet.path); let drawing;
    const tag = topLevel(xml).match(/<drawing\s[^>]*>/);
    if (tag) {
      const id = attr(tag[0], 'r:id') ?? attr(tag[0], '\\w+:id');
      drawing = resolve(sheet.path, readRels(this.text(srels)).find(r => r.id === id).target);
    } else {
      let n = 1; while (this.files[`xl/drawings/drawing${n}.xml`]) n++; drawing = `xl/drawings/drawing${n}.xml`;
      this.files[drawing] = strToU8('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"></xdr:wsDr>');
      const [id, rels] = addRel(this.text(srels), REL + '/drawing', '/' + drawing); this.files[srels] = strToU8(rels);
      const el = `<drawing xmlns:r="${REL}" r:id="${id}"/>`;
      // the schema fixes the order: <drawing> comes before these
      const tail = xml.lastIndexOf('</sheetData>') >= 0 ? xml.lastIndexOf('</sheetData>') + 12 : xml.search(/<sheetData\s*\/>/);
      const rest = topLevel(xml.slice(tail)), at = rest.search(/<(?:drawingHF|legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)[\s>\/]|<mc:AlternateContent|<\/worksheet>/);
      xml = xml.slice(0, tail + at) + el + xml.slice(tail + at);
      this.contentType(`<Override PartName="/${drawing}" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`, ['PartName', '/' + drawing]);
    }
    this.files[sheet.path] = strToU8(xml);

    let dx = this.text(drawing), drels = this.text(relsOf(drawing));
    if (/<(?:\w+:)?wsDr[^>]*\/>/.test(dx)) dx = dx.replace(/<((?:\w+:)?wsDr)([^>]*)\/>/, '<$1$2></$1>');
    let shape = Math.max(1, ...[...dx.matchAll(/<(?:\w+:)?cNvPr\s[^>]*>/g)].map(m => +attr(m[0], 'id') || 0));
    let media = 1; const known = new Map(), anchors = [];
    // relationships are collected first: rewriting the text once per picture is slow with hundreds of them
    const ids = new Set(readRels(drels).map(r => r.id)); let rid = 0; const relTags = [];
    for (const p of pictures) {
      let id = known.get(p.bytes);
      if (!id) {
        while (this.files[`xl/media/picture${media}.${p.ext}`]) media++;
        const path = `xl/media/picture${media}.${p.ext}`; this.files[path] = p.bytes; media++;
        do rid++; while (ids.has('rId' + rid)); id = 'rId' + rid;
        relTags.push(`<Relationship Id="${id}" Type="${REL}/image" Target="/${path}"/>`); known.set(p.bytes, id);
      }
      shape++;
      const c = p.col - 1, r = p.row - 1;
      anchors.push(`<xdr:twoCellAnchor xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" editAs="twoCell"><xdr:from><xdr:col>${c}</xdr:col><xdr:colOff>${pad * EMU}</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>${pad * EMU}</xdr:rowOff></xdr:from><xdr:to><xdr:col>${c}</xdr:col><xdr:colOff>${(pad + p.w) * EMU}</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>${(pad + p.h) * EMU}</xdr:rowOff></xdr:to><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${shape}" name="Picture ${shape}" descr="${esc(p.name || '')}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r="${REL}" r:embed="${id}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${p.w * EMU}" cy="${p.h * EMU}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>`);
    }
    const end = dx.search(/<\/(?:\w+:)?wsDr>\s*$/); dx = dx.slice(0, end) + anchors.join('') + dx.slice(end);
    this.files[drawing] = strToU8(dx);
    drels = (drels || EMPTY_RELS).replace(/<Relationships([^>]*)\/>/, '<Relationships$1></Relationships>');
    const re = drels.lastIndexOf('</Relationships>'); this.files[relsOf(drawing)] = strToU8(drels.slice(0, re) + relTags.join('') + drels.slice(re));
    for (const ext of new Set(pictures.map(p => p.ext))) this.contentType(`<Default Extension="${ext}" ContentType="image/${ext}"/>`, ['Extension', ext]);
  }
  contentType(el, key) {
    let x = this.text('[Content_Types].xml'); if ([...x.matchAll(/<(?:Default|Override)\s[^>]*>/g)].some(m => attr(m[0], key[0])?.toLowerCase() === key[1].toLowerCase())) return;
    // <Default> elements may stand anywhere among the <Override> ones
    this.files['[Content_Types].xml'] = strToU8(x.replace(/<\/Types>/, el + '</Types>'));
  }
  // Reads the changed parts with the browser's own XML parser. Better no file than a damaged one.
  check(sheet, count, Parser) {
    const doc = p => { const d = new Parser().parseFromString(this.text(p), 'application/xml'); if (d.getElementsByTagName('parsererror').length) throw new Error('This workbook has an unusual structure, so I stopped instead of saving a damaged file.'); return d; };
    const rels = relsOf(sheet.path), ws = doc(sheet.path).documentElement, d = [...ws.children].filter(e => e.localName === 'drawing');
    const id = d[0]?.getAttributeNS(REL, 'id'), r = readRels(this.text(rels)).find(x => x.id === id); doc(rels); doc('[Content_Types].xml');
    const n = r ? [...doc(resolve(sheet.path, r.target)).documentElement.children].filter(e => /Anchor$/.test(e.localName)).length : 0;
    if (d.length !== 1 || n < count) throw new Error('This workbook has an unusual structure, so I stopped instead of saving a damaged file.');
  }
  save() {
    const z = {}; for (const [k, v] of Object.entries(this.files)) z[k] = [v, { level: /\.(jpe?g|png|gif)$/i.test(k) ? 0 : 6 }];
    return zipSync(z);
  }
}
const plain = x => unesc([...x.replace(/<rPh[\s\S]*?<\/rPh>/g, '').matchAll(/<t(?:\s[^>]*?)?(?:\/>|>([\s\S]*?)<\/t>)/g)].map(m => m[1] || '').join(''));

function growRows(xml, need) {
  let last = 0;
  return xml.replace(/<row(\s[^>]*?)?(\/?)>/g, (all, a = '', slash) => {
    last = +(attr(a, 'r') || last + 1); const px = need.get(last); if (!px) return all;
    const pt = Math.min(409, Math.round(px * 0.75 * 100) / 100); if (+(attr(a, 'ht') || 0) >= pt) return all;
    a = a.replace(/\s(?:ht|customHeight)\s*=\s*(?:"[^"]*"|'[^']*')/g, ''); return `<row${a} ht="${pt}" customHeight="1"${slash}>`;
  });
}
function growCols(xml, need) {
  const cur = xml.match(/<cols>([\s\S]*?)<\/cols>/); const list = cur ? [...cur[1].matchAll(/<col\s[^>]*>/g)].map(m => m[0].replace(/\s*\/?>$/, '/>')) : [];
  for (const [n, px] of need) {
    const width = Math.min(255, Math.ceil((px + 5) / 7 * 100) / 100); const i = list.findIndex(c => +attr(c, 'min') <= n && +attr(c, 'max') >= n);
    if (i < 0) { list.push(`<col min="${n}" max="${n}" width="${width}" customWidth="1"/>`); continue; }
    const c = list[i], min = +attr(c, 'min'), max = +attr(c, 'max'); if (+(attr(c, 'width') || 0) >= width && attr(c, 'hidden') !== '1') continue;
    const set = (t, o) => { for (const [k, v] of Object.entries(o)) { t = t.replace(new RegExp(`\\s${k}\\s*=\\s*(?:"[^"]*"|'[^']*')`), ''); if (v != null) t = t.replace(/\s*\/?>$/, ` ${k}="${v}"/>`); } return t; };
    const parts = []; if (min < n) parts.push(set(c, { max: n - 1 })); parts.push(set(c, { min: n, max: n, width, customWidth: 1, hidden: null })); if (max > n) parts.push(set(c, { min: n + 1 }));
    list.splice(i, 1, ...parts);
  }
  list.sort((a, b) => attr(a, 'min') - attr(b, 'min')); const cols = `<cols>${list.join('')}</cols>`;
  return cur ? xml.replace(cur[0], () => cols) : xml.replace(/<sheetData/, () => cols + '<sheetData');
}

const tidy = s => String(s).trim().normalize('NFC').toLowerCase();
export const parts = path => tidy(path).split(/[\\/]+/).filter(Boolean);
export const isPic = n => /\.(jpe?g|png|webp|gif|bmp)$/i.test(n);
// What a cell says: { name, folders, link }. Only real web links lose their "?..." and "#...": "part#2.jpg" is a normal file name.
export function cellName(value) {
  let v = tidy(value); const link = /^https?:\/\//.test(v);
  if (link) { v = v.replace(/^https?:\/\/[^/]*/, '').split(/[?#]/)[0]; try { v = tidy(decodeURIComponent(v)); } catch {} }
  const p = parts(v), name = p.pop() || ''; return { name, folders: link ? [] : p.filter(x => x !== '.' && !/^[a-z]:$/.test(x)), link };
}
