// node --test cs/test/
const test = require('node:test');
const assert = require('node:assert/strict');
const C = require('../../web/cs-embed-core.js');

test('출처 허용 목록', () => {
  for (const o of ['https://clipboardapp.org', 'https://www.clipboardapp.org', 'https://x.vercel.app',
    'https://a-b.c.vercel.app', 'http://localhost:3000', 'http://127.0.0.1:8080', 'https://office.clipboardapp.org'])
    assert.equal(C.isAllowedOrigin(o, 'https://office.clipboardapp.org'), true, o);
  for (const o of ['http://clipboardapp.org', 'https://evil.com', 'https://clipboardapp.org.evil.com',
    'https://vercel.app', 'https://evilvercel.app', 'https://x.vercel.app.evil.com', 'http://localhost',
    'http://localhost:80@evil.com', 'https://localhost:3000', 'null', '', undefined, 'https://sub.clipboardapp.org'])
    assert.equal(C.isAllowedOrigin(o, 'https://office.clipboardapp.org'), false, String(o));
});

test('형식 규칙', () => {
  for (const [a, b] of [['docx','docx'],['xlsx','xlsx'],['pptx','pptx'],['xls','xls'],['pdf','pdf'],['doc','docx'],['ppt','pptx']])
    assert.equal(C.resolveExport(a).ext, b);
  assert.equal(C.resolveExport('doc', 'docx').ext, 'docx');
  for (const o of ['docx','doc','xlsx','xls','pptx','ppt']) { assert.equal(C.resolveExport(o, 'pdf').ext, 'pdf'); assert.equal(C.resolveExport(o, 'PDF').mime, 'application/pdf'); }
  assert.equal(C.resolveExport('pdf', 'pdf').ext, 'pdf');
  assert.equal(C.resolveExport('docx', 'hwp').error.code, 'UNSUPPORTED');
  assert.equal(C.resolveExport('pdf', 'docx').error.code, 'UNSUPPORTED');
  assert.equal(C.resolveExport('hwp').error.code, 'UNSUPPORTED');
  assert.equal(C.extOf('A.B.DOCX'), 'docx');
  assert.equal(C.isAccepted('hwp'), false);
});

test('메서드 분기', async () => {
  const host = { state: () => ({ loaded: false }), open: () => { throw { code: 'BUSY', message: 'b' }; },
    export: () => { throw new Error('x'); }, markSaved: () => undefined };
  assert.deepEqual(await C.dispatch(host, { cbEdit: 1, id: '1', method: 'state' }), { ok: true, result: { loaded: false } });
  assert.deepEqual(await C.dispatch(host, { cbEdit: 1, id: '2', method: 'markSaved' }), { ok: true, result: {} });
  assert.equal((await C.dispatch(host, { cbEdit: 1, id: '3', method: 'open', args: {} })).error.code, 'BUSY');
  assert.equal((await C.dispatch(host, { cbEdit: 1, id: '4', method: 'export' })).error.code, 'INTERNAL');
  assert.equal((await C.dispatch(host, { cbEdit: 1, id: '5', method: 'nope' })).error.code, 'UNKNOWN_METHOD');
  assert.equal((await C.dispatch(host, { cbEdit: 1, id: '6', method: 'setTheme' })).error.code, 'UNKNOWN_METHOD');
  assert.equal(C.dispatch(host, { id: '7', method: 'state' }), null);
  assert.equal(C.dispatch(host, { cbEdit: 1, method: 'state' }), null);
  assert.equal(C.dispatch(host, { cbEdit: 1, id: '8', method: 'toString' }).then ? 1 : 0, 1);
  assert.equal((await C.dispatch(host, { cbEdit: 1, id: '9', method: 'toString' })).error.code, 'UNKNOWN_METHOD');
});

test('?lang= 정리', () => {
  const L = ['ar','cs','de','en','es','fr','hu','id','ja','ko','nl','pl','pt','pt-pt','ro','ru','sr','sr-cyrl','sv','tr','uk','vi','zh','zh-tw'];
  const n = (v) => C.normalizeEditorLang(v, L);
  for (const [i, o] of [['ko','ko'],['KO','ko'],['ko-KR','ko'],['en-US','en'],['ja','ja'],['zh','zh'],['zh-CN','zh'],['zh-Hans','zh'],
    ['zh-TW','zh-tw'],['zh-HK','zh-tw'],['zh-Hant','zh-tw'],['zh_tw','zh-tw'],['pt','pt'],['pt-BR','pt'],['pt-PT','pt-pt'],
    ['sr-Cyrl','sr-cyrl'],['sr','sr'],['de','de'],['vi','vi'],['uk','uk'],['ar','ar'],['cs','cs'],['hu','hu'],['id','id'],
    ['nl','nl'],['pl','pl'],['ro','ro'],['ru','ru'],['sv','sv'],['tr','tr'],['es','es'],['fr','fr'],[' ko ','ko']])
    assert.equal(n(i), o, i);
  for (const bad of ['fa','xx','', undefined, null, 5, 'x'.repeat(40), '../etc', 'fa-IR'])
    assert.equal(n(bad), null, String(bad));
  assert.equal(C.normalizeEditorLang('ko', undefined), null);
});

test('글꼴을 받는 중인지: 받는 중(2)만 기다리고 실패(1)·안 씀(-1)은 기다리지 않는다', () => {
  assert.equal(C.fontsLoading([{ Status: 0 }, { Status: 2 }]), true);
  assert.equal(C.fontsLoading([{ Status: 0 }, { Status: -1 }, { Status: 1 }]), false);
  assert.equal(C.fontsLoading([]), false);
  assert.equal(C.fontsLoading(undefined), false);
});
