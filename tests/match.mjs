// Matching rules, including every case the outside review of 2026-12-26 found. node match.mjs
import { matcher } from '../src/run.mjs'; import { parts } from '../src/core.mjs'; import assert from 'assert';
const pic = (path, picked) => { const p = parts(path), key = p.pop(); return { key, root: picked ? p.shift() : undefined, folders: p, path }; };
const t = (files, rows, i, value, expected, heading) => { const want = parts(value).pop(); const m = matcher(files.map(f => typeof f === 'string' ? pic(f) : f), rows.map((c, r) => ({ r, want, cells: new Map(c.map((v, k) => [k + 1, v])) }))), f = m({ r: i }, value, heading); assert.equal(f.hit?.path ?? f.why, expected, `${value} -> ${f.hit?.path ?? f.why}, wanted ${expected}`); };
const hash = ['part#1.jpg', 'part#2.jpg', 'part.jpg', 'SKU.jpg', 'a?b.jpg'], none = [[]];
t(hash, none, 0, 'part#1.jpg', 'part#1.jpg'); t(hash, none, 0, 'part#2.jpg', 'part#2.jpg'); t(hash, none, 0, 'part.jpg', 'part.jpg'); t(hash, none, 0, 'SKU#12', 'missing'); t(hash, none, 0, 'a?b.jpg', 'a?b.jpg'); t(['part.jpg'], none, 0, 'part#2.jpg', 'missing');
t(['siteB/x.jpg'], none, 0, 'siteA/x.jpg', 'folder'); t(['siteB/x.jpg', 'siteA/x.jpg'], none, 0, 'siteA/x.jpg', 'siteA/x.jpg'); t(['x.jpg'], none, 0, 'C:\\pics\\x.jpg', 'x.jpg'); t([pic('Downloads/x.jpg', true)], none, 0, 'media/x.jpg', 'Downloads/x.jpg');
const rec = [['rec-0001'], ['uuid:rec-0002']]; t(['att/rec-0002/image.jpg'], rec, 0, 'image.jpg', 'record'); t(['att/rec-0002/image.jpg'], rec, 1, 'image.jpg', 'att/rec-0002/image.jpg'); t(['att/rec-0002/i.jpg', 'att/rec-0001/i.jpg'], rec, 0, 'i.jpg', 'att/rec-0001/i.jpg');
t(['1/x.jpg', '2/x.jpg'], [['3', '1']], 0, 'x.jpg', 'double');
t(['12.jpg'], none, 0, 'AB/12', 'missing'); t(['a.jpg'], none, 0, 'N/A', 'missing'); t(['2026.jpg'], none, 0, '12/2026', 'missing'); t(['view.jpg'], none, 0, 'https://h.org/view?file=IMG_12.jpg', 'missing');
t(['IMG 1.jpg'], none, 0, 'https://h.org/a/IMG%201.JPG?x=1#y', 'IMG 1.jpg'); t(['100%.jpg'], none, 0, '100%.jpg', '100%.jpg'); t(['My_photo_3.jpg'], none, 0, 'My photo 3.jpg', 'My_photo_3.jpg');
t(['SKU123.png'], none, 0, 'sku123 ', 'SKU123.png'); t(['SKU1.png', 'SKU1.jpg'], none, 0, 'SKU1', 'double'); t(['photo.jpg'], none, 0, 'photo', 'missing', true); t(['Mu\u0308.jpg'], none, 0, 'M\u00fc.jpg', 'Mu\u0308.jpg');
t(['att/u2/i.jpg'], [['u1'], ['u2']], 0, 'i.jpg', 'record'); t(['att/u2/i.jpg'], [['u1'], ['u2']], 1, 'i.jpg', 'att/u2/i.jpg');
t(['2024/x.jpg'], [['2023']], 0, 'x.jpg', '2024/x.jpg');
t(['att/rec-0002/Photo_1.jpg'], rec, 1, 'Photo (1).jpg', 'att/rec-0002/Photo_1.jpg'); t(['att/rec-0002/Photo_1.jpg'], rec, 0, 'Photo (1).jpg', 'missing'); t(['part1.jpg'], none, 0, 'part#1.jpg', 'missing');
console.log('matching rules ok');
