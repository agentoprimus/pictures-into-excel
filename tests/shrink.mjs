import pw from 'playwright';
const D = process.argv[2] + '/shrink', b = await pw[process.env.BROWSER || 'chromium'].launch(), p = await (await b.newContext({ acceptDownloads: true })).newPage();
await p.goto('file://' + new URL('../dist/pictures-into-excel.html', import.meta.url).pathname); await p.setInputFiles('#book', D + '/in.xlsx'); await p.setInputFiles('#files', D + '/fine.jpg'); await p.waitForFunction(() => !document.getElementById('go').disabled); await p.click('#go'); await p.waitForSelector('#save');
const [d] = await Promise.all([p.waitForEvent('download'), p.click('#save')]); await d.saveAs(D + '/out.xlsx'); await b.close();
