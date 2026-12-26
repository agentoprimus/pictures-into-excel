// Reads one file at a time out of a (possibly huge) ZIP without loading the whole ZIP.
const u8 = async (blob, a, b) => new Uint8Array(await blob.slice(a, b).arrayBuffer());
// Names are UTF-8 in most files; older Windows tools use the DOS code page 437.
const DOS = 'ÇüéâäàåçêëèïîìÄÅÉæÆôöòûùÿÖÜ¢£¥₧ƒáíóúñÑªº¿⌐¬½¼¡«»░▒▓│┤╡╢╖╕╣║╗╝╜╛┐└┴┬├─┼╞╟╚╔╩╦╠═╬╧╨╤╥╙╘╒╓╫╪┘┌█▄▌▐▀αßΓπΣσµτΦΘΩδ∞φε∩≡±≥≤⌠⌡÷≈°∙·√ⁿ²■\u00a0';
const zipName = b => { try { return new TextDecoder('utf-8', { fatal: true }).decode(b); } catch { return [...b].map(c => c < 128 ? String.fromCharCode(c) : DOS[c - 128]).join(''); } };
export async function listZip(blob) {
  const tailAt = Math.max(0, blob.size - 65557), tail = await u8(blob, tailAt, blob.size), v = new DataView(tail.buffer);
  let e = tail.length - 22; while (e >= 0 && v.getUint32(e, true) !== 0x06054b50) e--; if (e < 0) throw new Error('This ZIP file is damaged or incomplete.');
  let size = v.getUint32(e + 12, true), at = v.getUint32(e + 16, true);
  if (at === 0xffffffff || size === 0xffffffff || v.getUint16(e + 10, true) === 0xffff) { // ZIP64
    const loc = new DataView((await u8(blob, tailAt + e - 20, tailAt + e)).buffer); if (loc.getUint32(0, true) !== 0x07064b50) throw new Error('This ZIP file is damaged or incomplete.');
    const o = Number(loc.getBigUint64(8, true)), z = new DataView((await u8(blob, o, o + 56)).buffer); size = Number(z.getBigUint64(40, true)); at = Number(z.getBigUint64(48, true));
  }
  const d = await u8(blob, at, at + size), w = new DataView(d.buffer), out = []; let p = 0;
  while (p + 46 <= d.length && w.getUint32(p, true) === 0x02014b50) {
    const flags = w.getUint16(p + 8, true), method = w.getUint16(p + 10, true), nl = w.getUint16(p + 28, true), xl = w.getUint16(p + 30, true), cl = w.getUint16(p + 32, true);
    let csize = w.getUint32(p + 20, true), usize = w.getUint32(p + 24, true), off = w.getUint32(p + 42, true);
    const name = zipName(d.subarray(p + 46, p + 46 + nl));
    for (let x = p + 46 + nl, end = x + xl; x + 4 <= end;) { const id = w.getUint16(x, true), l = w.getUint16(x + 2, true); if (id === 1) { let y = x + 4; if (usize === 0xffffffff) { usize = Number(w.getBigUint64(y, true)); y += 8; } if (csize === 0xffffffff) { csize = Number(w.getBigUint64(y, true)); y += 8; } if (off === 0xffffffff) off = Number(w.getBigUint64(y, true)); } x += 4 + l; }
    if (!name.endsWith('/')) out.push({ name, method, csize, usize, off, encrypted: !!(flags & 1) });
    p += 46 + nl + xl + cl;
  }
  return out;
}
export async function readEntry(blob, e) {
  if (e.encrypted) throw new Error('This ZIP file is protected with a password.');
  const h = new DataView((await u8(blob, e.off, e.off + 30)).buffer), a = e.off + 30 + h.getUint16(26, true) + h.getUint16(28, true), raw = blob.slice(a, a + e.csize);
  if (e.method === 0) return raw; if (e.method !== 8) throw new Error('This ZIP file uses a compression that is not supported.');
  return new Response(raw.stream().pipeThrough(new DecompressionStream('deflate-raw'))).blob();
}
