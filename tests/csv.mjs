// CSV reading and workbook writing. node csv.mjs OUT.xlsx
import { parseCsv, decode, toXlsx } from '../src/csv.mjs'; import { Workbook } from '../src/core.mjs'; import assert from 'assert'; import fs from 'fs';
const p = (s, want) => assert.deepEqual(parseCsv(s), want);
p('a,b\n1,2\n', [['a', 'b'], ['1', '2']]); p('a;b\r\n"x;y";"say ""hi"""\r\n', [['a', 'b'], ['x;y', 'say "hi"']]); p('a\tb\n1,5\t2', [['a', 'b'], ['1,5', '2']]);
p('a,b\n"two\nlines",x\n,\n', [['a', 'b'], ['two\nlines', 'x'], ['', '']]); p('a,b,\n1,2,\n', [['a', 'b', ''], ['1', '2', '']]); p('a,b\n\nc,d', [['a', 'b'], [''], ['c', 'd']]); p('sep=;\na;b', [['a', 'b']]); p('"a,b";c\n', [['a,b', 'c']]); p('one', [['one']]); p('', []); p('a,b\rc,d\r', [['a', 'b'], ['c', 'd']]);
assert.throws(() => parseCsv('a,"b\nc'), /never closed/);
assert.equal(decode(new Uint8Array([0x4d, 0xfc])), 'Mü'); assert.equal(decode(new Uint8Array([0xff, 0xfe, 0x41, 0])), 'A');
const rows = [['id', 'v'], ['007', '1.50'], ['12', '-3.25'], ['12345678901234567890', '=1+1'], ['1e5', '2026-12-26'], ['a<b>&"c"', 'x\u0001y _x0041_ 😀'], ['', ' two\nlines '], ['x'.repeat(40000), 'end']];
const { bytes, cut } = toXlsx([{ name: 'form', rows }, { name: 'form-a/b:c-very-long-repeat-group-name-1', rows: [['k']] }, { name: 'form-a/b:c-very-long-repeat-group-name-2', rows: [['k']] }]); assert.equal(cut.length, 1);
assert.equal(new Workbook(bytes).sheets.length, 3); fs.writeFileSync(process.argv[2], bytes); console.log('csv ok');
