// The cases an outside review broke. PYTHON=... node tests/outhard.mjs
import { execFileSync } from 'child_process'; import fs from 'fs'; import os from 'os'; import path from 'path'; import { strFromU8, strToU8, unzipSync } from 'fflate';
import { Workbook } from '../src/core.mjs'; import { pictures, plan, mergedRows, columnNames, zipBlob, crc32 } from '../src/out.mjs';
const dir = fs.mkdtempSync(path.join(process.env.WORK || os.tmpdir(), 'pie-hard-')); execFileSync(process.env.PYTHON || 'python3', ['tests/outhard.py', dir]);
let bad = 0; const is = (n, a, b) => { const ok = JSON.stringify(a) === JSON.stringify(b); if (!ok) bad++; console.log(ok ? 'ok  ' : 'FAIL', n, ok ? '' : JSON.stringify(a)); };
const bins = new Map(fs.readdirSync(dir).filter(f => f.endsWith('.bin')).map(f => [fs.readFileSync(path.join(dir, f)).toString('base64'), f.replace('.bin', '')]));
const open = (f, change = x => x) => {
  const book = new Workbook(new Uint8Array(fs.readFileSync(path.join(dir, f + '.xlsx')))), s = book.sheets[0]; change(book);
  const r = plan(pictures(book, s), columnNames(book, s, book.rows(s), 1, 0), s.name, mergedRows(book.text(s.path), 1));
  return { ...r, book, got: r.files.map(x => `${bins.get(Buffer.from(book.files[x.path]).toString('base64'))}=${x.name}`) };
};
const L = 'without a name/S row ';
let r = open('hidden'); is('hidden row: its picture is not guessed', r.got, ['2=SKU2.png', '3=SKU3.png', '4=without a name/Sheet row 5.png', '5=SKU5.png', '6=SKU6.png']);
r = open('hiddenmoved'); is('picture moved out of a hidden row: neither is guessed', r.got.sort(), ['2=SKU2.png', '3=SKU3.png', `4=${L}5.png`, `5=${L}5 (2).png`, '6=SKU6.png']);
const sh = 'xl/worksheets/sheet1.xml', editSheet = f => b => { b.files[sh] = strToU8(f(strFromU8(b.files[sh]))); };
r = open('above', b => { editSheet(x => x.replace('<row r="4"', '<row hidden="1" r="4"'))(b); const p = 'xl/drawings/drawing1.xml'; b.files[p] = strToU8(strFromU8(b.files[p]).replace('<xdr:row>3</xdr:row><xdr:rowOff>0<', '<xdr:row>2</xdr:row><xdr:rowOff>977900<')); });
is('picture starting above its hidden row is not guessed', r.got.filter(x => /^4=/.test(x)).map(x => /without a name/.test(x)), [true]); is('and nobody else is numbered', r.files.some(f => /SKU\d \(2\)/.test(f.name)), false);
is('all other pictures keep their names', r.got.filter(x => !/^4=/.test(x)), ['2=SKU2.png', '3=SKU3.png', '5=SKU5.png']);
is('exactly half and half: not the lower row', open('half').got, [`2=${L}2.png`]);
is('tidy sheet, pictures taller than rows', open('tidy').got, ['2=SKU2.png', '3=SKU3.png', '4=SKU4.png', '5=SKU5.png', '6=SKU6.png']);
is('text around numbers, elapsed time', open('formats').got, ['1=Art. 007.png', '2=P0042.png', '3=70.25.png']);
r = open('noname', b => { editSheet(x => x.replace(/<sheetFormatPr[^>]*>/, '<sheetFormatPr defaultRowHeight="0"/>'))(b); const p = 'xl/drawings/drawing1.xml'; b.files[p] = strToU8(strFromU8(b.files[p]).replace(/<xdr:twoCellAnchor[^>]*>/g, '<xdr:oneCellAnchor>').replace(/<\/xdr:twoCellAnchor>/g, '</xdr:oneCellAnchor>').replace(/<xdr:to>[\s\S]*?<\/xdr:to>/g, '<xdr:ext cx="952500" cy="952500"/>')); }); is('row height 0 everywhere does not hang', r.files.length, 3);
r = open('noname'); is('product without a name does not take the next one', [r.got[0], /^2=without/.test(r.got[1]), r.got[2]], ['1=SKU1.png', true, '3=SKU3.png']);
is('picture hanging into the next row', open('hanging').got, [`2=${L}3.png`]);
r = open('values'); is('numbers and dates as shown, no error values', r.got, ['1=00121.png', '2=2026-01-01.png', '3=2026-03-04 15-30.png', '4=12.5.png', '5=5.png', '6=7.png', `7=${L}8.png`]);
r = open('clash'); is('different cells, same file name: reported', [r.files.length, new Set(r.files.map(f => f.name.toLowerCase())).size, r.clash.map(c => c.row)], [7, 7, [2, 3, 4, 5, 6]]);
r = open('image'); is('IMAGE and DISPIMG are reported', [r.got, r.unsaved.map(p => [p.row, p.col])], [['1=SKU1.png'], [[3, 3], [4, 3]]]);
const dx = 'xl/drawings/drawing1.xml', edit = f => b => { b.files[dx] = strToU8(f(strFromU8(b.files[dx]))); };
r = open('group', edit(x => { const p = x.match(/<xdr:pic>[\s\S]*?<\/xdr:pic>/g); return x.replace(p[0], `<xdr:grpSp>${p[0]}${p[1]}</xdr:grpSp>`).replace(/(<xdr:twoCellAnchor(?:(?!<xdr:twoCellAnchor)[\s\S])*)$/, '</xdr:wsDr>'); })); is('group over two rows is not guessed', [r.files.length, r.several.length], [2, 2]);
r = open('clash', edit(x => x.replace('<xdr:clientData/>', '<mc:Fallback xmlns=""/><xdr:clientData/>').replace(/<xdr:clientData\/>(?=<\/xdr:twoCellAnchor><\/xdr:wsDr>)/, '<mc:Fallback><xdr:pic/></mc:Fallback><xdr:clientData/>'))); is('empty Fallback hides nothing', r.files.length, 7);
let t = Date.now(); r = open('big'); t = Date.now() - t; is(`100,000 rows, 1,000 pictures (${t} ms)`, [r.files.length, r.files.every(f => f.named), t < 8000], [1000, true, true]);
// The ZIP writer
is('crc32', crc32(strToU8('123456789')), 0xcbf43926); const one = new Uint8Array(3e6).fill(7), many = Array.from({ length: 1000 }, (_, i) => ({ name: `Größe ${i}.png`, path: 'a' })), z = zipBlob(many, () => one);
is('1,000 uses of a 3 MB picture', [z.size > 3e9, process.memoryUsage().arrayBuffers < 5e8], [true, true]); const file = path.join(dir, 'z.zip'); fs.writeFileSync(file, Buffer.from(await zipBlob([{ name: 'Größe 7.png', path: 'a' }, { name: 'without a name/b.png', path: 'b' }], p => strToU8('hello ' + p)).arrayBuffer()));
is('readable by Python and fflate', [execFileSync('python3', ['-c', 'import sys,zipfile; z=zipfile.ZipFile(sys.argv[1]); print(z.testzip(), z.namelist(), z.read("Größe 7.png"))', file]).toString().trim(), Object.keys(unzipSync(new Uint8Array(fs.readFileSync(file))))], ["None ['Größe 7.png', 'without a name/b.png'] b'hello a'", ['Größe 7.png', 'without a name/b.png']]);
let msg = ''; try { zipBlob(Array.from({ length: 1500 }, (_, i) => ({ name: i + '.png', path: 'a' })), () => one); } catch (e) { msg = e.message; } is('more than 4 GB: clear message', /4 GB/.test(msg), true);
process.exitCode = bad ? 1 : 0;
