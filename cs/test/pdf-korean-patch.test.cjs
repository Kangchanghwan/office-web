'use strict';
// scripts/patch-pdf-korean.py: 글꼴 선택표에 한글 다른 이름이 들어가고, Korea1 공백 칸이 0x20 이 되는지.
const test = require('node:test');
const assert = require('node:assert');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { spawnSync } = require('node:child_process');

const script = path.join(__dirname, '..', '..', 'scripts', 'patch-pdf-korean.py');

function str(s) { const b = Buffer.from(s, 'utf8'); const l = Buffer.alloc(4); l.writeInt32LE(b.length); return Buffer.concat([l, b]); }
function entry(name, names) {
  const body = Buffer.concat([str(name), (() => { const c = Buffer.alloc(4); c.writeInt32LE(names.length); return c; })(),
    ...names.map(str), str('fonts/x.ttf'), Buffer.alloc(16), (() => { const p = Buffer.alloc(14); p.writeInt32LE(10); return p; })(),
    Buffer.alloc(24 + 22)]);
  const len = Buffer.alloc(4); len.writeInt32LE(body.length + 4);
  return Buffer.concat([len, body]);
}
function bin(list) { const n = Buffer.alloc(4); n.writeInt32LE(list.length); return Buffer.concat([n, ...list]); }
function u32(a) { const b = Buffer.alloc(a.length * 4); a.forEach((v, i) => b.writeUInt32LE(v, i * 4)); return b; }

function setup(wasmVals) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'pdfko-'));
  const af = path.join(dir, 'AllFonts.js'), wf = path.join(dir, 'drawingfile.wasm');
  const sel = bin([entry('Open Sans Light', []), entry('NanumGothic', ['나눔고딕']), entry('NanumMyeongjo', [])]);
  fs.writeFileSync(af, 'window["__fonts_infos"] = [\n["NanumGothic",183,0,-1,-1,184,0,-1,-1]\n];\nwindow["g_fonts_selection_bin"] = "' + sel.toString('base64') + '";\n');
  fs.writeFileSync(wf, Buffer.concat([Buffer.from('\0asm'), u32(wasmVals), Buffer.from('tail')]));
  return { af, wf };
}

test('나눔고딕·나눔명조에 HY 이름이 붙고 공백 칸이 0x20 이 된다', () => {
  const { af, wf } = setup([0x7e, 0xff5d, 0xffe3, 0, 0x21, 0x22, 0x23]);
  const r = spawnSync('python3', [script, af, wf], { encoding: 'utf8' });
  assert.strictEqual(r.status, 0, r.stderr);
  const t = fs.readFileSync(af, 'utf8');
  const sel = Buffer.from(/g_fonts_selection_bin"\] = "([^"]+)/.exec(t)[1], 'base64').toString('utf8');
  assert.ok(sel.includes('HYGoThic-Medium') && sel.includes('HYSMyeongJo-Medium') && sel.includes('나눔고딕'));
  assert.ok(t.includes('["NanumGothic",183,0,-1,-1,184,0,-1,-1]\n];'));   // 글꼴 메뉴 목록은 그대로
  const w = fs.readFileSync(wf);
  assert.strictEqual(w.readUInt32LE(4 + 3 * 4), 0x20);
  const again = spawnSync('python3', [script, af, wf], { encoding: 'utf8' });   // 두 번 돌려도 안전
  assert.strictEqual(again.status, 0, again.stderr);
});

test('Korea1 표를 못 찾으면 실패한다', () => {
  const { af, wf } = setup([1, 2, 3]);
  const r = spawnSync('python3', [script, af, wf], { encoding: 'utf8' });
  assert.notStrictEqual(r.status, 0);
});
