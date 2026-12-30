// A made-up table and drawn pictures for the button "Try it with an example"
import { readTables } from './csv.mjs';
import { run } from './run.mjs';
const shapes = {
  'apple.png': g => { g.fillStyle = '#d23b3b'; g.beginPath(); g.arc(80, 112, 52, 0, 7); g.arc(120, 112, 52, 0, 7); g.fill(); g.strokeStyle = '#5b3a1e'; g.lineWidth = 8; g.beginPath(); g.moveTo(100, 66); g.quadraticCurveTo(100, 40, 114, 26); g.stroke(); g.fillStyle = '#4c9a3f'; g.beginPath(); g.ellipse(138, 42, 24, 11, -0.5, 0, 7); g.fill(); },
  'orange.png': g => { g.fillStyle = '#f08a24'; g.beginPath(); g.arc(100, 106, 66, 0, 7); g.fill(); g.fillStyle = '#4c9a3f'; g.beginPath(); g.ellipse(118, 38, 26, 11, -0.4, 0, 7); g.fill(); },
  'cherry.png': g => { g.strokeStyle = '#4c7a2f'; g.lineWidth = 6; g.beginPath(); g.moveTo(66, 128); g.quadraticCurveTo(84, 60, 122, 28); g.quadraticCurveTo(136, 78, 138, 118); g.stroke(); g.fillStyle = '#a3122f'; for (const [x, y] of [[64, 140], [138, 134]]) { g.beginPath(); g.arc(x, y, 32, 0, 7); g.fill(); } } };
export const table = () => new File(['Article,Fruit,Price,Photo\n1001,Apple,0.45,apple.png\n1002,Orange,0.65,orange.png\n1003,Plum,0.35,plum.png\n1004,Cherry,0.15,cherry.png\n'], 'fruit.csv', { type: 'text/csv' });
export const photos = () => Promise.all(Object.entries(shapes).map(([name, draw]) => new Promise((ok, no) => { const c = document.createElement('canvas'); c.width = c.height = 200; const g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, 200, 200); draw(g); c.toBlob(b => b ? ok(new File([b], name, { type: 'image/png' })) : no(new Error('This browser could not draw the example.')), 'image/png'); })));
export async function withPictures() { const r = await run((await readTables(table())).bytes, await photos(), { sheet: 0, nameCol: 4, picCol: 5, box: 120 }, () => {}); return new File([r.bytes], 'fruit with pictures.xlsx'); }
export const fill = (input, files) => { const d = new DataTransfer(); for (const f of files) d.items.add(f); input.files = d.files; }; // the page then shows the names like chosen files
