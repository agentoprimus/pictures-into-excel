import { buildSync } from 'esbuild'; import fs from 'fs';
const o = { bundle: true, write: false, format: 'iife', target: 'es2021', legalComments: 'none', minify: true };
const js = buildSync({ ...o, entryPoints: ['src/ui.mjs'] }).outputFiles[0].text.replace(/<\/script/gi, '<\\/script');
fs.mkdirSync('dist', { recursive: true }); fs.writeFileSync('dist/pictures-into-excel.html', fs.readFileSync('src/page.html', 'utf8').replace('/*APP*/', () => js));
const out = buildSync({ ...o, entryPoints: ['src/uiout.mjs'] }).outputFiles[0].text.replace(/<\/script/gi, '<\\/script');
fs.writeFileSync('dist/extract-pictures-from-excel.html', fs.readFileSync('src/pageout.html', 'utf8').replace('/*APP*/', () => out));
fs.writeFileSync('dist/run.js', buildSync({ ...o, minify: false, globalName: 'PIE', entryPoints: ['src/run.mjs'] }).outputFiles[0].text);
