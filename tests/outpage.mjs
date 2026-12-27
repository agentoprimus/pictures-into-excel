// The page itself in a browser: node tests/outpage.mjs ; BROWSER=firefox for Firefox, PYTHON=... with xlsxwriter 3.1.8 or newer
import pw from 'playwright';
import { execFileSync } from 'child_process'; import fs from 'fs'; import os from 'os'; import path from 'path'; import { unzipSync } from 'fflate';
const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'pie-outpage-')); execFileSync(process.env.PYTHON || 'python3', ['tests/outpage.py', dir]);
const b = await pw[process.env.BROWSER || 'chromium'].launch(), p = await b.newPage({ viewport: { width: 820, height: 1000 } }), errors = []; p.on('pageerror', e => errors.push(e.message)); p.on('request', r => { if (!/^(file|blob|data):/.test(r.url())) errors.push('request ' + r.url()); });
let bad = 0; const is = (n, a, c) => { const ok = JSON.stringify(a) === JSON.stringify(c); if (!ok) bad++; console.log(ok ? 'ok  ' : 'FAIL', n, ok ? '' : JSON.stringify(a)); };
await p.goto('file://' + path.resolve('dist/extract-pictures-from-excel.html')); await p.setInputFiles('#book', path.join(dir, 'awkward.xlsx')); await p.waitForSelector('#result:not([hidden])');
is('opens the sheet with pictures', await p.$eval('#sheet', e => e.selectedOptions[0].text), 'Stock 2026 (14 pictures)');
is('leftmost column with a name for most pictures', await p.$eval('#name', e => e.selectedOptions[0].text), 'A: No'); await p.selectOption('#name', '2');
is('heading', await p.textContent('#done'), '14 pictures found, 12 with a name'); if (process.env.SHOT) await p.screenshot({ path: process.env.SHOT, fullPage: true });
const [dl] = await Promise.all([p.waitForEvent('download'), p.click('#save')]); is('file name', dl.suggestedFilename(), 'awkward pictures.zip');
const z = unzipSync(new Uint8Array(fs.readFileSync(await dl.path()))), which = name => { const f = z[name]; return f && +fs.readdirSync(dir).find(x => x.endsWith('.bin') && Buffer.from(f).equals(fs.readFileSync(path.join(dir, x))))?.replace('.bin', ''); };
is('every picture under the right name', Object.fromEntries(Object.keys(z).map(k => [k, which(k)]).sort((a, b) => a[1] - b[1])), { 'A_1_x.png': 1, 'dup.jpg': 2, 'DUP.png': 3, 'dup (2).jpg': 4, '_CON.png': 5, 'photo.jpg': 6, '_.._etc_passwd.png': 7, 'Größe 7 _blau_.jpg': 8, '42.png': 9, 'without a name/Stock 2026 row 11.jpg': 10, 'last.png': 11, 'merged.png': 13, 'merged (2).png': 14, 'without a name/Stock 2026 row 1.png': 99 });
is('tells about other sheets', await p.textContent('#others'), '1 more picture on other sheets. Choose them above and save them separately.');
await p.uncheck('#head'); is('unticking the headings keeps the column', [await p.$eval('#name', e => e.value), await p.textContent('#done')], ['2', '14 pictures found, 13 with a name']);
if (process.env.BIG) { const t = Date.now(); await p.setInputFiles('#book', process.env.BIG); await p.waitForFunction(() => /^1000 pictures/.test(document.getElementById('done').textContent) && !document.getElementById('result').hidden, null, { timeout: 120000 }); const [d2] = await Promise.all([p.waitForEvent('download'), p.click('#save')]); is(`big workbook (${Date.now() - t} ms)`, Object.keys(unzipSync(new Uint8Array(fs.readFileSync(await d2.path())))).length, 1000); }
is('no errors, no requests', errors, []); await b.close(); process.exitCode = bad ? 1 : 0;
