'use strict';
// scripts/patch-allfonts.py: 별칭 글꼴(Calibri)에 같은 파일을 쓰는 Carlito 의 굵게·기울임이 채워지는지.
const test = require('node:test');
const assert = require('node:assert');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { spawnSync } = require('node:child_process');

const script = path.join(__dirname, '..', '..', 'scripts', 'patch-allfonts.py');

function rows(n) {   // 항목 수 검사(>100)를 넘기려는 채움 항목
  let s = '';
  for (let i = 0; i < n; i++) s += `["Filler${i}",${200 + i},0,-1,-1,-1,-1,-1,-1],\n`;
  return s;
}

test('Calibri 에 Carlito 의 기울임·굵게·굵은기울임 파일이 연결된다', () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'allfonts-'));
  const f = path.join(dir, 'AllFonts.js');
  fs.writeFileSync(f, 'window["__fonts_infos"] = [\n' + rows(120) +
    '["Caladea",111,0,110,0,108,0,109,0],\n' +
    '["Calibri",115,0,-1,-1,-1,-1,-1,-1],\n' +
    '["Carlito",115,0,114,0,112,0,113,0],\n' +
    '["Comic Sans MS",51,0,-1,-1,50,0,-1,-1]\n];\n');
  const r = spawnSync('python3', [script, f], { encoding: 'utf8' });
  assert.strictEqual(r.status, 0, r.stderr);
  const out = fs.readFileSync(f, 'utf8');
  assert.match(out, /\["Calibri",115,0,114,0,112,0,113,0\],/);
  assert.match(out, /\["Carlito",115,0,114,0,112,0,113,0\],/);          // 원본 그대로
  assert.match(out, /\["Caladea",111,0,110,0,108,0,109,0\],/);          // 이미 완전한 항목은 그대로
  assert.match(out, /\["Comic Sans MS",51,0,-1,-1,50,0,-1,-1\]\n/);    // 같은 파일을 쓰는 형제가 없으면 그대로(마지막 항목 쉼표 없음 유지)
});

test('항목 형식이 달라져 Calibri 를 못 찾으면 실패한다 (조용히 넘어가지 않는다)', () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'allfonts-'));
  const f = path.join(dir, 'AllFonts.js');
  fs.writeFileSync(f, 'window["__fonts_infos"] = [\n' + rows(120) + '];\n');
  const r = spawnSync('python3', [script, f], { encoding: 'utf8' });
  assert.notStrictEqual(r.status, 0);
});
