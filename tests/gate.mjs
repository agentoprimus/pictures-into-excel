// node gate.mjs DIR : runs the real thing in Chromium with book.xlsx + photos.zip, measures browser memory, writes out.xlsx
import pw from 'playwright';
const chromium = pw[process.env.BROWSER || 'chromium'];
import fs from 'fs'; import http from 'http'; import { execSync } from 'child_process';
const D = process.argv[2]; const srv = http.createServer((q, r) => { r.setHeader('content-type', q.url === '/run.js' ? 'text/javascript' : 'text/html'); r.end(q.url === '/run.js' ? fs.readFileSync(new URL('../dist/run.js', import.meta.url)) : '<!doctype html><meta charset=utf-8><input id=a type=file><input id=b type=file multiple><script src=/run.js></script>'); }).listen(0, '127.0.0.1');
await new Promise(r => srv.on('listening', r));
const b = await chromium.launch(), p = await b.newPage(); await p.goto(`http://127.0.0.1:${srv.address().port}/`);
await p.setInputFiles('#a', D + '/book.xlsx'); await p.setInputFiles('#b', D + '/photos.zip');
const rss = () => { let s = 0; for (const l of execSync('ps -eo rss,args').toString().split('\n')) if (/headless_shell|chrome-linux/.test(l)) s += +l.trim().split(/\s+/)[0]; return s / 1024; };
const base = rss(); let peak = 0; const iv = setInterval(() => peak = Math.max(peak, rss()), 250), t0 = Date.now();
const dl = p.waitForEvent('download', { timeout: 0 });
const res = await p.evaluate(async () => { const u = new Uint8Array(await a.files[0].arrayBuffer()); const r = await PIE.run(u, [...b.files], { nameCol: 2, picCol: 6 }); const l = document.createElement('a'); l.href = URL.createObjectURL(new Blob([r.bytes])); l.download = 'out.xlsx'; l.click(); return { inserted: r.inserted, missing: r.missing, double: r.double.length, other: r.folder.length + r.record.length + r.formula.length, broken: r.broken.slice(0, 3), size: r.bytes.length }; });
await (await dl).saveAs(D + '/out.xlsx'); clearInterval(iv);
console.log(JSON.stringify(res), 'seconds', (Date.now() - t0) / 1000, 'memory MB: idle', Math.round(base), 'peak', Math.round(peak)); await b.close(); srv.close();
