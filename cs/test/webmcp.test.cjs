// web/cs-webmcp.js 시험: 가짜 document.modelContext 와 가짜 편집기(Api)로 도구 등록·실행·검증을 확인한다.
// 실행: node --test cs/test/webmcp.test.cjs
const test = require('node:test');
const assert = require('node:assert/strict');
const W = require('../../web/cs-webmcp.js');

// ----- 가짜 편집기 -----
// callCommand 는 실제 SDK 처럼 함수를 문자열로 바꿔 `var Asc = {}; Asc.scope = ...` 래퍼 안에서 실행한다.
// 그래서 바깥 변수를 몰래 쓰는 스크립트는 여기서 ReferenceError 로 걸린다.
function makeEnv(kind, opts) {
  opts = opts || {};
  const calls = [];
  const paras = (opts.paras || ['첫 문단', 'Hello World', 'hello again']).slice();
  const cells = Object.assign({}, opts.cells || { A1: 'x', B1: 2, A2: 'y', B2: 4 });
  const winAsc = { scope: undefined };
  const wordApi = {
    GetDocument() {
      return {
        GetText(o) { return paras.join(o.ParaSeparator); },
        Search(t, mc) {
          const re = new RegExp(t.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), mc ? 'g' : 'gi');
          return paras.join('\n').match(re) || [];
        },
        SearchAndReplace(p) {
          const re = new RegExp(p.searchString.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), p.matchCase ? 'g' : 'gi');
          for (let i = 0; i < paras.length; i++) paras[i] = paras[i].replace(re, p.replaceString);
          return true;
        },
        GetElementsCount() { return paras.length; },
        Push(p) { paras.push(p.text); },
        AddElement(pos, p) { paras.splice(pos, 0, p.text); },
      };
    },
    CreateParagraph() { return { text: '', AddText(t) { this.text += t; } }; },
  };
  const sheet = (name) => ({
    GetName() { return name; },
    GetRange(a) {
      const [a1, a2] = a.split(':');
      return {
        GetValue() {
          if (!a2) return cells[a1] === undefined ? '' : cells[a1];
          const col = (s) => s.charCodeAt(0) - 64, row = (s) => +s.slice(1);
          const out = [];
          for (let r = row(a1); r <= row(a2); r++) {
            const line = [];
            for (let c = col(a1); c <= col(a2); c++) { const k = String.fromCharCode(64 + c) + r; line.push(cells[k] === undefined ? '' : cells[k]); }
            out.push(line);
          }
          return out;
        },
        SetValue(v) { if (opts.rejectFormula && String(v).startsWith('=BAD')) return false; cells[a1] = v; return true; },
      };
    },
  });
  const cellApi = {
    GetActiveSheet() { return sheet('Sheet1'); },
    GetSheet(n) { return n === 'Sheet1' || n === 'Data' ? sheet(n) : null; },
    GetSheets() { return [sheet('Sheet1'), sheet('Data')]; },
  };
  const ed = {
    editorId: kind === 'word' ? 0 : kind === 'cell' ? 1 : 2,
    callCommand(fn, recalc, cb) {
      calls.push({ recalc });
      if (opts.busy) { setImmediate(() => cb(undefined)); return; }
      let ret;
      try {
        const src = 'var Asc = {}; Asc.scope = ' + JSON.stringify(winAsc.scope) + '; var scope = Asc.scope; return (' + fn.toString() + ')();';
        ret = new Function('Api', src)(kind === 'word' ? wordApi : cellApi);
      } catch (e) { ret = undefined; }
      setImmediate(() => cb(ret));
    },
  };
  winAsc.editor = ed;
  const win = { Asc: winAsc };
  let saveCalls = 0;
  const deps = {
    isEmbed: !!opts.embed,
    getContext: () => (opts.noDoc ? null : { win, ed, kind: opts.kind || kind }),
    requestSave: () => { saveCalls++; return opts.saveOk !== false; },
  };
  return { deps, paras, cells, calls, saves: () => saveCalls };
}
const byName = (tools, n) => tools.find((t) => t.name === n);
const exec = (tools, n, input) => byName(tools, n).execute(input);

// ----- 등록 -----
test('등록: 최대 6개, 이름 30자 이하·설명 500자 이하·매개변수 설명 150자 이하', () => {
  const tools = W.createTools(makeEnv('word', { embed: true }).deps);
  assert.ok(tools.length <= 6);
  assert.equal(new Set(tools.map((t) => t.name)).size, tools.length);
  const walk = (s) => {
    if (!s || typeof s !== 'object') return;
    if (typeof s.description === 'string') assert.ok(s.description.length <= 150, s.description);
    Object.values(s.properties || {}).forEach(walk);
    if (s.items) walk(s.items);
  };
  for (const t of tools) {
    assert.ok(/^[a-z_]+$/.test(t.name) && t.name.length <= 30, t.name);
    assert.ok(t.description.length > 0 && t.description.length <= 500, t.name);
    assert.equal(typeof t.execute, 'function');
    assert.equal(t.inputSchema.type, 'object');
    Object.values(t.inputSchema.properties).forEach(walk);
  }
});
test('저장 도구는 embed 일 때만 있다 (consequentialHint)', () => {
  const plain = W.createTools(makeEnv('word').deps).map((t) => t.name);
  assert.ok(!plain.includes('save_to_clipboard_share'));
  const emb = W.createTools(makeEnv('word', { embed: true }).deps);
  assert.equal(byName(emb, 'save_to_clipboard_share').annotations.consequentialHint, true);
});
test('읽기 도구는 readOnlyHint + untrustedContentHint, 쓰기 도구는 readOnlyHint 없음', () => {
  const t = W.createTools(makeEnv('word', { embed: true }).deps);
  for (const n of ['read_document_text', 'read_range']) {
    assert.deepEqual(byName(t, n).annotations, { readOnlyHint: true, untrustedContentHint: true });
  }
  for (const n of ['find_replace_text', 'insert_paragraph', 'set_cells']) assert.ok(!(byName(t, n).annotations || {}).readOnlyHint, n);
});
test('삭제·파일·외부 전송 도구가 없다', () => {
  const names = W.createTools(makeEnv('word', { embed: true }).deps).map((t) => t.name).join(',');
  assert.ok(!/delete|remove|file|fetch|upload|download|export/.test(names), names);
});

test('init: modelContext 가 없으면 조용히 0', async () => {
  assert.equal(await W.init({ document: {}, location: { search: '' } }), 0);
  assert.equal(await W.init({ document: { modelContext: {} }, location: { search: '' } }), 0);
  assert.equal(await W.init({}), 0);
});
test('init: 한꺼번에 등록하고, embed 면 부모 출처만 exposedTo 로 넘긴다', async () => {
  const reg = [];
  const mc = { registerTool: async (t, o) => { reg.push({ name: t.name, o }); } };
  const core = require('../../web/cs-embed-core.js');
  const root = {
    document: { modelContext: mc, querySelector: () => null, referrer: 'https://clipboardapp.org/ko/edit' },
    location: { search: '?embed=cs&theme=dark', origin: 'https://office.clipboardapp.org', ancestorOrigins: ['https://clipboardapp.org'] },
    CbEmbedCore: core,
    parent: {}, // iframe 안
  };
  assert.equal(await W.init(root), 6);
  assert.equal(reg.length, 6);
  assert.deepEqual(reg[0].o, { exposedTo: ['https://clipboardapp.org'] });
  const reg2 = [];
  const root2 = { document: { modelContext: { registerTool: async (t, o) => { reg2.push([t.name, o]); } }, querySelector: () => null }, location: { search: '', origin: 'https://office.clipboardapp.org' }, CbEmbedCore: core };
  assert.equal(await W.init(root2), 5);
  assert.ok(reg2.every(([, o]) => o === undefined));
  // 허용 목록 밖 부모는 노출하지 않는다
  const reg3 = [];
  const root3 = { ...root, document: { modelContext: { registerTool: async (t, o) => { reg3.push(o); } }, referrer: 'https://evil.example/' }, location: { ...root.location, ancestorOrigins: ['https://evil.example'] } };
  await W.init(root3);
  assert.ok(reg3.every((o) => o === undefined));
});
test('init: 새 탭(최상위, opener 있음)이면 저장 도구까지 6개, exposedTo 없이 등록한다', async () => {
  const reg = [];
  const core = require('../../web/cs-embed-core.js');
  const root = {
    document: { modelContext: { registerTool: async (t, o) => { reg.push([t.name, o]); } }, querySelector: () => null, referrer: 'https://www.clipboardapp.org/' },
    location: { search: '?embed=cs&theme=light', origin: 'https://office.clipboardapp.org', ancestorOrigins: [] },
    CbEmbedCore: core,
    opener: {},
  };
  root.parent = root;
  assert.equal(await W.init(root), 6);
  assert.ok(reg.some(([n]) => n === 'save_to_clipboard_share'));
  assert.ok(reg.every(([, o]) => o === undefined));
});
test('init: registerTool 이 거부해도 던지지 않는다', async () => {
  const root = { document: { modelContext: { registerTool: async () => { throw new Error('NotAllowedError'); } } }, location: { search: '' } };
  assert.equal(await W.init(root), 0);
});

// ----- Word -----
test('read_document_text: 쪽 나눠 읽기와 next_offset', async () => {
  const long = '가'.repeat(2500);
  const env = makeEnv('word', { paras: [long, '끝'] });
  const t = W.createTools(env.deps);
  const a = JSON.parse(await exec(t, 'read_document_text', { limit: 1000 }));
  assert.equal(a.total, 2502); // 2500 + '\n' + '끝'
  assert.equal(a.text.length, 1000);
  assert.equal(a.next_offset, 1000);
  const b = JSON.parse(await exec(t, 'read_document_text', { offset: 2000, limit: 1200 }));
  assert.equal(b.next_offset, null);
  assert.ok(b.text.endsWith('끝'));
  assert.equal(env.calls[0].recalc, true);
});
test('read_document_text: 출력은 항상 1.5K 자 이하 (이스케이프가 많아도)', async () => {
  const env = makeEnv('word', { paras: ['"\n\\'.repeat(600)] });
  const s = await exec(W.createTools(env.deps), 'read_document_text', { limit: 1200 });
  assert.ok(s.length <= 1500, String(s.length));
  const j = JSON.parse(s);
  assert.ok(j.next_offset > 0 && j.next_offset < j.total);
});
test('read_document_text: 범위 밖 offset·잘못된 입력은 오류', async () => {
  const t = W.createTools(makeEnv('word').deps);
  await assert.rejects(exec(t, 'read_document_text', { offset: 99999 }), /past the end/);
  await assert.rejects(exec(t, 'read_document_text', { offset: -1 }), /out of range/);
  await assert.rejects(exec(t, 'read_document_text', { limit: 5000 }), /out of range/);
  await assert.rejects(exec(t, 'read_document_text', { limit: '10' }), /integer/);
});
test('find_replace_text: 개수를 돌려주고 문서가 바뀐다', async () => {
  const env = makeEnv('word');
  const t = W.createTools(env.deps);
  const r = JSON.parse(await exec(t, 'find_replace_text', { find: 'hello', replace: 'Hi' }));
  assert.equal(r.replaced, 2);
  assert.deepEqual(env.paras, ['첫 문단', 'Hi World', 'Hi again']);
  const none = JSON.parse(await exec(t, 'find_replace_text', { find: 'zzz', replace: 'a' }));
  assert.equal(none.replaced, 0);
  const cs = JSON.parse(await exec(t, 'find_replace_text', { find: 'Hi', replace: 'Yo', match_case: true }));
  assert.equal(cs.replaced, 2);
});
test('find_replace_text: 빈 바꿀 글(= 지우기)과 잘못된 입력은 거부', async () => {
  const env = makeEnv('word');
  const t = W.createTools(env.deps);
  await assert.rejects(exec(t, 'find_replace_text', { find: 'a', replace: '' }), /replace must be a non-empty/);
  await assert.rejects(exec(t, 'find_replace_text', { find: '', replace: 'a' }), /find must be/);
  await assert.rejects(exec(t, 'find_replace_text', { find: 'a', replace: 'b', match_case: 'yes' }), /boolean/);
  await assert.rejects(exec(t, 'find_replace_text', { find: 'a'.repeat(201), replace: 'b' }), /find must be/);
  await assert.rejects(exec(t, 'find_replace_text', undefined), /find must be/);
  assert.equal(env.calls.length, 0);
});
test('insert_paragraph: 끝에 붙이기, 줄바꿈은 여러 문단, after_index 뒤에 끼우기', async () => {
  const env = makeEnv('word', { paras: ['A', 'B'] });
  const t = W.createTools(env.deps);
  const r = JSON.parse(await exec(t, 'insert_paragraph', { text: 'C\nD' }));
  assert.equal(r.inserted, 2);
  assert.deepEqual(env.paras, ['A', 'B', 'C', 'D']);
  await exec(t, 'insert_paragraph', { text: 'X\nY', after_index: 0 });
  assert.deepEqual(env.paras, ['A', 'X', 'Y', 'B', 'C', 'D']);
  await assert.rejects(exec(t, 'insert_paragraph', { text: 'Z', after_index: 99 }), /out of range/);
  await assert.rejects(exec(t, 'insert_paragraph', { text: '' }), /non-empty/);
  await assert.rejects(exec(t, 'insert_paragraph', { text: 'a\n'.repeat(25) }), /at most 20 paragraphs/);
  await assert.rejects(exec(t, 'insert_paragraph', { text: 'a', after_index: 1.5 }), /integer/);
});

// ----- Excel -----
test('read_range: 2차원 배열, 시트 이름, 한도', async () => {
  const env = makeEnv('cell');
  const t = W.createTools(env.deps);
  const r = JSON.parse(await exec(t, 'read_range', { range: 'a1:b2' }));
  assert.deepEqual(r.values, [['x', 2], ['y', 4]]);
  assert.equal(r.range, 'A1:B2');
  assert.equal(r.sheet, 'Sheet1');
  const one = JSON.parse(await exec(t, 'read_range', { range: 'B2', sheet: 'Data' }));
  assert.deepEqual(one.values, [[4]]);
  assert.equal(one.sheet, 'Data');
  await assert.rejects(exec(t, 'read_range', { range: 'A1:Z100' }), /limit is 200/);
  await assert.rejects(exec(t, 'read_range', { range: 'B2:A1' }), /A1 notation/);
  await assert.rejects(exec(t, 'read_range', { range: 'A1;B2' }), /A1 notation/);
  await assert.rejects(exec(t, 'read_range', { range: 'A1', sheet: 'Nope' }), /sheet not found; sheets: Sheet1, Data/);
});
test('read_range: 긴 칸 값은 행 수를 줄여 1.5K 자 안에 맞춘다', async () => {
  const cells = {}; for (let r = 1; r <= 20; r++) cells['A' + r] = '가'.repeat(150);
  const env = makeEnv('cell', { cells });
  const s = await exec(W.createTools(env.deps), 'read_range', { range: 'A1:A20' });
  assert.ok(s.length <= 1500);
  const j = JSON.parse(s);
  assert.ok(j.rows_returned >= 1 && j.rows_returned < 20);
  assert.equal(j.values.length, j.rows_returned);
});
test('set_cells: 값과 수식을 쓰고, 거부된 칸을 알려 준다', async () => {
  const env = makeEnv('cell', { rejectFormula: true });
  const t = W.createTools(env.deps);
  const r = JSON.parse(await exec(t, 'set_cells', { cells: [{ cell: 'c1', value: 10 }, { cell: 'C2', value: '=SUM(C1:C1)' }, { cell: 'C3', value: '=BAD(' }, { cell: 'C4', value: true }] }));
  assert.equal(r.set, 3);
  assert.deepEqual(r.rejected, ['C3']);
  assert.equal(env.cells.C1, 10);
  assert.equal(env.cells.C2, '=SUM(C1:C1)');
  assert.equal(env.cells.C4, true);
});
test('set_cells: 잘못된 입력은 편집기에 보내기 전에 거부', async () => {
  const env = makeEnv('cell');
  const t = W.createTools(env.deps);
  await assert.rejects(exec(t, 'set_cells', {}), /1 to 100/);
  await assert.rejects(exec(t, 'set_cells', { cells: [] }), /1 to 100/);
  await assert.rejects(exec(t, 'set_cells', { cells: [{ cell: 'A1:B2', value: 1 }] }), /single cell/);
  await assert.rejects(exec(t, 'set_cells', { cells: [{ cell: 'A0', value: 1 }] }), /single cell/);
  await assert.rejects(exec(t, 'set_cells', { cells: [{ cell: 'A1', value: { a: 1 } }] }), /string .* number or a boolean/);
  await assert.rejects(exec(t, 'set_cells', { cells: [{ cell: 'A1', value: NaN }] }), /finite number/);
  await assert.rejects(exec(t, 'set_cells', { cells: [{ cell: 'A1', value: 'x'.repeat(1001) }] }), /at most 1000/);
  await assert.rejects(exec(t, 'set_cells', { cells: Array.from({ length: 101 }, (_, i) => ({ cell: 'A' + (i + 1), value: 1 })) }), /1 to 100/);
  assert.equal(env.calls.length, 0);
});

// ----- 상태 오류 -----
test('문서가 없거나 종류가 다르면 알기 쉬운 오류', async () => {
  await assert.rejects(exec(W.createTools(makeEnv('word', { noDoc: true }).deps), 'read_document_text', {}), /No document is open/);
  await assert.rejects(exec(W.createTools(makeEnv('cell').deps), 'read_document_text', {}), /needs a Word document.*a spreadsheet/);
  await assert.rejects(exec(W.createTools(makeEnv('word').deps), 'read_range', { range: 'A1' }), /needs a spreadsheet.*a text document/);
  await assert.rejects(exec(W.createTools(makeEnv('slide').deps), 'insert_paragraph', { text: 'a' }), /presentation/);
  await assert.rejects(exec(W.createTools(makeEnv('word', { kind: 'pdf' }).deps), 'insert_paragraph', { text: 'a' }), /a PDF/);
});
test('편집기가 바쁘면(callCommand 가 undefined 를 돌려줌) 오류', async () => {
  const env = makeEnv('word', { busy: true });
  await assert.rejects(exec(W.createTools(env.deps), 'find_replace_text', { find: 'a', replace: 'b' }), /busy/);
});
test('스크립트가 던진 오류는 편집기 안에서 잡혀 메시지로 돌아온다', async () => {
  const env = makeEnv('word');
  env.deps.getContext().ed.callCommand = (fn, r, cb) => setImmediate(() => cb(JSON.stringify({ ok: false, error: 'boom' })));
  const ctx = env.deps.getContext();
  const deps = { ...env.deps, getContext: () => ctx };
  await assert.rejects(exec(W.createTools(deps), 'read_document_text', {}), /boom/);
});
test('save_to_clipboard_share: 저장 요청만 보낸다', async () => {
  const env = makeEnv('word', { embed: true });
  const t = W.createTools(env.deps);
  const r = JSON.parse(await exec(t, 'save_to_clipboard_share', {}));
  assert.equal(r.requested, true);
  assert.equal(env.saves(), 1);
  const bad = makeEnv('word', { embed: true, saveOk: false });
  await assert.rejects(exec(W.createTools(bad.deps), 'save_to_clipboard_share', {}), /Could not send/);
  const none = makeEnv('word', { embed: true, noDoc: true });
  await assert.rejects(exec(W.createTools(none.deps), 'save_to_clipboard_share', {}), /No document/);
});

// ----- 도우미 -----
test('parseRange / editorKind', () => {
  assert.equal(W.parseRange('a1').cells, 1);
  assert.equal(W.parseRange('A1:C3').cells, 9);
  assert.equal(W.parseRange('AA10:AB11').cells, 4);
  for (const bad of ['', 'A', '1', 'A0', 'A1:B', 'A1:B2:C3', '$A$1', 'A1:A0', null, 5]) assert.equal(W.parseRange(bad), null, String(bad));
  assert.equal(W.editorKind({ Asc: { editor: { editorId: 0 } } }, 'docx'), 'word');
  assert.equal(W.editorKind({ Asc: { editor: { editorId: 0 } } }, 'PDF'), 'pdf');
  assert.equal(W.editorKind({ Asc: { editor: { editorId: 1 } } }, 'xlsx'), 'cell');
  assert.equal(W.editorKind({ Asc: { editor: { editorId: 2 } } }, 'pptx'), 'slide');
  assert.equal(W.editorKind({}, 'docx'), null);
});
test('편집기에 보내는 스크립트는 바깥 변수를 쓰지 않는다 (toString 으로 옮겨도 동작)', () => {
  // 위의 모든 실행 시험이 new Function 래퍼 안에서 돌았으므로, 여기서는 이름 표만 점검한다.
  const src = require('node:fs').readFileSync(require.resolve('../../web/cs-webmcp.js'), 'utf8');
  for (const m of src.matchAll(/function (script\w+)\(\) \{([\s\S]*?)\n    \}\n/g)) {
    assert.ok(!/\b(LIMITS|fail\(|isObj|out\(|toInt|parseRange|deps|root)/.test(m[2]), m[1]);
  }
});
