// Runs every workbook in DIR/in through the built page with the pictures in DIR/ph, writes DIR/out. node odd.mjs DIR
import pw from 'playwright';
const chromium = pw[process.env.BROWSER || 'chromium'];
import fs from 'fs';
const D = process.argv[2], b = await chromium.launch(), c = await b.newContext({ acceptDownloads: true });
const ph = fs.readdirSync(D + '/ph').filter(f => /^p\d/.test(f)).map(f => D + '/ph/' + f), url = 'file://' + new URL('../dist/pictures-into-excel.html', import.meta.url).pathname;
async function go(book, files, out, col) {
  const p = await c.newPage(), err = []; p.on('pageerror', e => err.push(e.message)); await p.goto(url);
  await p.setInputFiles('#book', book); await p.waitForFunction(() => !document.getElementById('cols').hidden || document.getElementById('msg').textContent);
  if (col) await p.selectOption('#name', String(col)); await p.setInputFiles('#files', files); await p.waitForFunction(() => document.getElementById('count').textContent);
  let r = '(button off) ' + await p.innerText('#msg');
  if (!await p.isDisabled('#go')) {
    await p.click('#go'); await p.waitForFunction(() => !document.getElementById('go').disabled, null, { timeout: 200000 });
    r = await p.evaluate(() => { document.querySelectorAll('details').forEach(d => { d.open = true; }); const x = document.getElementById('result'); return document.getElementById('msg').innerText + ' | ' + (x.hidden ? '' : x.innerText.replace(/\n+/g, ' / ')); });
    if (out && await p.isVisible('#save')) { const [d] = await Promise.all([p.waitForEvent('download'), p.click('#save')]); await d.saveAs(out); }
  }
  console.log(book.split('/').pop(), '|', r.slice(0, 420), err.join(';')); await p.close();
}
for (const f of fs.readdirSync(D + '/in')) await go(`${D}/in/${f}`, ph, `${D}/out/${f}`, 2);
for (const n of ['sku', 'hash', 'kobo', 'cp']) if (fs.existsSync(`${D}/b/${n}.xlsx`)) await go(`${D}/b/${n}.xlsx`, `${D}/b/${n}.zip`, null, n === 'sku' ? 2 : 0);
await b.close();
