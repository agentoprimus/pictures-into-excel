import { zipSync, strToU8 } from 'fflate';
import { listZip, readEntry } from './zipread.mjs';
import { numToCol } from './core.mjs';

const utf = (enc, b) => new TextDecoder(enc, { fatal: enc === 'utf-8' }).decode(b);
export function decode(b) {
  if (b[0] === 0xff && b[1] === 0xfe) return utf('utf-16le', b); if (b[0] === 0xfe && b[1] === 0xff) return utf('utf-16be', b);
  try { return utf('utf-8', b); } catch { return utf('windows-1252', b); } // what Excel writes on a Western Windows computer
}
// -> array of rows, each an array of strings. The separator is the one that occurs most in the first line outside quotes.
export function parseCsv(text) {
  let sep = null; const hint = text.match(/^sep=(.)\r?\n/i); if (hint) { sep = hint[1]; text = text.slice(hint[0].length); }
  if (!sep) { const n = { ',': 0, ';': 0, '\t': 0, '|': 0 }; let q = false; for (const ch of text) { if (ch === '"') q = !q; else if (!q && ch === '\n') break; else if (!q && ch in n) n[ch]++; } sep = Object.keys(n).reduce((a, b) => n[b] > n[a] ? b : a); }
  const rows = []; let row = [], i = 0; const end = text.length;
  while (i < end) {
    let v = '';
    if (text[i] === '"') { // quoted: ends at the first single quote mark
      for (i++; ;) { const j = text.indexOf('"', i); if (j < 0) throw new Error(`This CSV file has a quote mark that is never closed (row ${rows.length + 1}).`); v += text.slice(i, j); i = j + 1; if (text[i] === '"') { v += '"'; i++; } else break; }
    }
    let j = i; while (j < end && text[j] !== sep && text[j] !== '\n' && text[j] !== '\r') j++;
    row.push(v + text.slice(i, j)); i = j;
    if (text[i] === sep) { i++; if (i >= end) row.push(''); else if (text[i] === '\n' || text[i] === '\r') row.push(''); else continue; }
    if (text[i] === '\r') i++; if (text[i] === '\n') i++; rows.push(row); row = [];
  }
  if (row.length) rows.push(row); return rows;
}
const x = s => s.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]|[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g, '').replace(/_x(?=[0-9a-f]{4}_)/gi, '_x005F_x').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/\r\n?/g, '\n');
// Only plain numbers that look the same afterwards become numbers: 007, 1.50, long ids, dates and "=1+1" stay text.
const isNum = v => v.length < 16 && /^-?\d+(\.\d+)?$/.test(v) && String(Number(v)) === v;
// tables: [{ name, rows }] -> { bytes, cut } ; cut = cells that were longer than Excel allows
export function toXlsx(tables) {
  const names = new Set(), cut = [], files = {}, H = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n', M = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main', R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', P = 'http://schemas.openxmlformats.org/package/2006';
  const sheets = tables.map(({ name, rows }, n) => {
    let base = name.replace(/[[\]:*?/\\\u0000-\u001f]/g, '_').replace(/^'|'$/g, '_').trim() || 'Sheet'; if (/^history$/i.test(base)) base += '_'; let s = base.slice(0, 31);
    for (let k = 2; names.has(s.toLowerCase()); k++) s = base.slice(0, 30 - String(k).length) + '~' + k; names.add(s.toLowerCase());
    if (rows.length > 1048576 || rows.some(r => r.length > 16384)) throw new Error(`The table "${name}" is larger than an Excel sheet can be.`);
    const body = rows.map((r, i) => `<row r="${i + 1}">` + r.map((v, c) => {
      if (v === '') return ''; const ref = numToCol(c + 1) + (i + 1); if (isNum(v)) return `<c r="${ref}"><v>${v}</v></c>`;
      if (v.length > 32767) { cut.push(`${s}, cell ${ref}`); v = v.slice(0, 32767); } return `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${x(v)}</t></is></c>`;
    }).join('') + '</row>');
    files[`xl/worksheets/sheet${n + 1}.xml`] = strToU8(`${H}<worksheet xmlns="${M}"><sheetData>${body.join('')}</sheetData></worksheet>`); return s;
  });
  files['xl/workbook.xml'] = strToU8(`${H}<workbook xmlns="${M}" xmlns:r="${R}"><sheets>${sheets.map((s, i) => `<sheet name="${x(s)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets></workbook>`);
  files['xl/_rels/workbook.xml.rels'] = strToU8(`${H}<Relationships xmlns="${P}/relationships">${sheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${R}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}<Relationship Id="rId${sheets.length + 1}" Type="${R}/styles" Target="styles.xml"/></Relationships>`);
  files['xl/styles.xml'] = strToU8(`${H}<styleSheet xmlns="${M}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`);
  files['_rels/.rels'] = strToU8(`${H}<Relationships xmlns="${P}/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  const T = 'application/vnd.openxmlformats-officedocument.spreadsheetml';
  files['[Content_Types].xml'] = strToU8(`${H}<Types xmlns="${P}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${T}.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="${T}.styles+xml"/>${sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="${T}.worksheet+xml"/>`).join('')}</Types>`);
  return { bytes: zipSync(files), cut };
}
const isCsv = n => /\.(csv|tsv)$/i.test(n), short = n => n.split(/[\\/]/).pop().replace(/\.\w+$/, '');
// A .csv/.tsv file or a ZIP with such files (ODK Central exports one per table, next to a media folder) -> { bytes, cut }, or null for a normal workbook
export async function readTables(file) {
  const read = async (name, blob) => ({ name: short(name), rows: parseCsv(decode(new Uint8Array(await blob.arrayBuffer())).replace(/^\ufeff/, '')) });
  if (isCsv(file.name)) return toXlsx([await read(file.name, file)]);
  if (!/\.zip$/i.test(file.name)) return null;
  const e = (await listZip(file)).filter(z => isCsv(z.name) && !/(^|\/)(__MACOSX|media)\/|(^|\/)\._/.test(z.name)); if (!e.length) throw new Error('I found no CSV table in this ZIP. Choose your Excel or CSV file here, and the ZIP with the pictures in step 2.');
  const t = []; for (const z of e) t.push(await read(z.name, await readEntry(file, z))); return toXlsx(t.sort((a, b) => a.name.length - b.name.length));
}
