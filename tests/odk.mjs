// One ODK ZIP as the only input, then its second table. node odk.mjs DIR
import pw from 'playwright';
const chromium = pw[process.env.BROWSER || 'chromium'];
const D = process.argv[2], zip = process.argv[3] || 'odk.zip', b = await chromium.launch(), p = await (await b.newContext({ acceptDownloads: true })).newPage(); p.on('pageerror', e => console.log('ERROR', e.message));
for (const [book, sheet, out] of [[zip, '0', 'odk one.xlsx'], ['odk one.xlsx', '1', 'odk two.xlsx']]) {
  await p.goto('file://' + new URL('../dist/pictures-into-excel.html', import.meta.url).pathname); await p.setInputFiles('#book', `${D}/${book}`); await p.waitForFunction(() => !document.getElementById('cols').hidden);
  if (sheet === '1') await p.setInputFiles('#files', D + '/' + zip); await p.selectOption('#sheet', sheet); await p.waitForFunction(() => !document.getElementById('go').disabled);
  console.log(await p.$eval('#sheet', s => [...s.options].map(o => o.text).join(' + ')), '|', await p.$eval('#name', s => s.selectedOptions[0].text), '|', await p.innerText('#count')); await p.click('#go'); await p.waitForSelector('#save'); console.log((await p.innerText('#result')).replace(/\n+/g, ' / '));
  const [d] = await Promise.all([p.waitForEvent('download'), p.click('#save')]); console.log(d.suggestedFilename()); await d.saveAs(`${D}/${out}`);
}
await p.setInputFiles('#book', (process.argv[3] ? D + '/../kobo/media.zip' : D + '/kobo/media.zip')); await p.waitForTimeout(300); console.log('photo ZIP in step 1:', await p.innerText('#msg')); await b.close();
