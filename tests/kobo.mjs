// Puts the photos of kobo.py into both sheets through the built page, the second run on the result of the first. node kobo.mjs DIR
import pw from 'playwright';
const chromium = pw[process.env.BROWSER || 'chromium'];
const D = process.argv[2] + '/kobo', b = await chromium.launch(), p = await (await b.newContext({ acceptDownloads: true })).newPage(); p.on('pageerror', e => console.log('ERROR', e.message));
for (const [i, from, to] of [[0, 'export.xlsx', 'one.xlsx'], [1, 'one.xlsx', 'two.xlsx']]) {
  await p.goto('file://' + new URL('../dist/pictures-into-excel.html', import.meta.url).pathname); await p.setInputFiles('#book', `${D}/${from}`);
  await p.waitForFunction(() => !document.getElementById('cols').hidden); await p.selectOption('#sheet', String(i)); await p.setInputFiles('#files', D + '/media.zip'); await p.waitForFunction(() => document.getElementById('count').textContent);
  console.log('guessed column:', await p.$eval('#name', s => s.selectedOptions[0].textContent)); await p.click('#go'); await p.waitForFunction(() => !document.getElementById('go').disabled);
  console.log(await p.evaluate(() => { document.querySelectorAll('details').forEach(d => { d.open = true; }); return document.getElementById('result').innerText.replace(/\n+/g, ' / '); }));
  const [d] = await Promise.all([p.waitForEvent('download'), p.click('#save')]); await d.saveAs(`${D}/${to}`);
}
await b.close();
