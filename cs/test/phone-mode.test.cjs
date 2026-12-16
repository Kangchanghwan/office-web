// 휴대폰 텍스트 모드(web/cs-phone-mode.js) 순수 로직 시험: 주소 판별, 설정 만들기, 메뉴·키 판별, 붙여넣기 변환
const test = require('node:test');
const assert = require('node:assert/strict');
const P = require('../../web/cs-phone-mode.js');

test('isPhoneMode: device=phone 일 때만 켜짐 (embed 와 무관)', () => {
  assert.equal(P.isPhoneMode('?device=phone'), true);
  assert.equal(P.isPhoneMode('?embed=cs&device=phone&theme=dark'), true);
  assert.equal(P.isPhoneMode('device=phone'), true);
  assert.equal(P.isPhoneMode('?embed=cs'), false);
  assert.equal(P.isPhoneMode(''), false);
  assert.equal(P.isPhoneMode(undefined), false);
  assert.equal(P.isPhoneMode('?device=tablet'), false);
  assert.equal(P.isPhoneMode('?device=Phone'), false);
  assert.equal(P.isPhoneMode('?xdevice=phone'), false);
});

const base = () => ({
  type: 'desktop', documentType: 'word',
  document: { fileType: 'docx', permissions: { edit: true, download: true, print: true, copy: true } },
  editorConfig: { mode: 'edit', customization: { about: false, uiTheme: 'theme-dark', features: { spellcheck: { mode: false, change: true } } } },
});

test('applyConfig: type 은 desktop 유지 (mobile 은 오픈소스판에서 편집 불가)', () => {
  const c = P.applyConfig(base(), 'word');
  assert.equal(c.type, 'desktop');
  assert.equal(c.editorConfig.mode, 'edit');
  assert.equal(c.document.permissions.edit, true);
});

test('applyConfig: 도구줄·메뉴·눈금자·플러그인·댓글·채팅·검토 UI 를 숨김', () => {
  const c = P.applyConfig(base(), 'word').editorConfig.customization;
  assert.equal(c.layout.toolbar, false);
  assert.equal(c.layout.leftMenu, false);
  assert.equal(c.layout.rightMenu, false);
  assert.equal(c.layout.statusBar, false);
  assert.equal(c.toolbar, false);
  assert.equal(c.leftMenu, false);
  assert.equal(c.rightMenu, false);
  assert.equal(c.hideRulers, true);
  assert.equal(c.compactHeader, true);
  assert.equal(c.plugins, false);
  assert.equal(c.macros, false);
  assert.equal(c.comments, false);
  assert.equal(c.chat, false);
  assert.deepEqual(c.ai, { disabled: true });
  assert.deepEqual(c.layout.header, { users: false, save: false, editMode: false, user: false });
});

test('applyConfig: 기존 설정(맞춤법 끔, 테마)은 보존', () => {
  const c = P.applyConfig(base(), 'word').editorConfig.customization;
  assert.equal(c.about, false);
  assert.equal(c.uiTheme, 'theme-dark');
  assert.equal(c.features.spellcheck.mode, false);
  assert.equal(c.features.featuresTips, false);
});

test('applyConfig: 댓글·채팅·검토 권한 끔, 나머지 권한은 그대로', () => {
  const p = P.applyConfig(base(), 'word').document.permissions;
  assert.equal(p.comment, false); assert.equal(p.chat, false); assert.equal(p.review, false);
  assert.equal(p.edit, true); assert.equal(p.copy, true); assert.equal(p.download, true);
});

test('applyConfig: 상태줄은 스프레드시트만 남김 (시트 탭이 그 안에 있음), 줌은 형식별', () => {
  assert.equal(P.applyConfig(base(), 'cell').editorConfig.customization.layout.statusBar, true);
  assert.equal(P.applyConfig(base(), 'word').editorConfig.customization.layout.statusBar, false);
  assert.equal(P.applyConfig(base(), 'slide').editorConfig.customization.layout.statusBar, false);
  assert.equal(P.applyConfig(base(), 'word').editorConfig.customization.zoom, -2);   // 폭 맞춤
  assert.equal(P.applyConfig(base(), 'slide').editorConfig.customization.zoom, -1);  // 쪽 맞춤
  assert.equal(P.applyConfig(base(), 'cell').editorConfig.customization.zoom, 100);
});

test('applyConfig: pdf 는 보기 + 양식 입력만 (편집 권한 끔, mode=view -> api.js 가 fillforms 로)', () => {
  const c = P.applyConfig(base(), 'pdf');
  assert.equal(c.document.permissions.edit, false);
  assert.equal(c.editorConfig.mode, 'view');
  assert.equal(P.modeFor('pdf'), 'pdf-fill');
  assert.equal(P.modeFor('word'), 'text');
  assert.equal(P.modeFor('cell'), 'text');
});

test('applyConfig: customization 이 없는 설정도 받음', () => {
  const c = P.applyConfig({ type: 'desktop' }, 'word');
  assert.equal(c.editorConfig.customization.layout.toolbar, false);
  assert.equal(c.document.permissions.comment, false);
});

test('isAllowedMenuIcon: 잘라내기·복사·붙여넣기만', () => {
  const ok = c => P.isAllowedMenuIcon('menu-item-icon menu__icon ' + c);
  assert.equal(ok('btn-cut'), true);
  assert.equal(ok('btn-copy'), true);
  assert.equal(ok('btn-paste'), true);
  for (const c of ['btn-paragraph', 'btn-inserthyperlink', 'btn-print', 'btn-addcell', 'btn-clearstyle', 'btn-align-top', 'btn-copystyle', 'btn-paste-special']) assert.equal(ok(c), false, c);
  assert.equal(P.isAllowedMenuIcon(''), false);
  assert.equal(P.isAllowedMenuIcon(undefined), false);
});

const key = (k, o = {}) => P.shouldBlockKey(Object.assign({ key: k, ctrlKey: false, metaKey: false, altKey: false, shiftKey: false }, o));

test('shouldBlockKey: 서식 단축키는 막음 (Ctrl 과 Cmd 모두)', () => {
  for (const k of ['b', 'i', 'u', 'B', 'e', 'l', 'r', 'j', 'k', '[', ']', ' ', '=', '5', '1', 'd', 'p', 'f', 'h', 'Enter']) {
    assert.equal(key(k, { ctrlKey: true }), true, 'ctrl+' + k);
    assert.equal(key(k, { metaKey: true }), true, 'cmd+' + k);
  }
  assert.equal(key('1', { ctrlKey: true, altKey: true }), true);   // Ctrl+Alt+숫자 = 제목 스타일
});

test('shouldBlockKey: 입력·이동·선택·복사·붙여넣기·되돌리기·저장은 통과', () => {
  for (const k of ['a', 'c', 'v', 'x', 'z', 'y', 's', 'ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown', 'Home', 'End', 'Backspace', 'Delete']) {
    assert.equal(key(k, { ctrlKey: true }), false, 'ctrl+' + k);
    assert.equal(key(k, { metaKey: true }), false, 'cmd+' + k);
  }
  assert.equal(key('Z', { ctrlKey: true, shiftKey: true }), false);   // 다시 실행
  assert.equal(key('v', { ctrlKey: true, shiftKey: true }), false);
});

test('shouldBlockKey: Ctrl 없이 치는 글자와 Alt(맥 특수문자, AltGr)는 건드리지 않음', () => {
  for (const k of ['b', 'i', 'u', 'ㅂ', 'ㅏ', 'Enter', 'Tab', ' ', '5']) assert.equal(key(k), false, k);
  assert.equal(key('b', { altKey: true }), false);
  assert.equal(key('e', { ctrlKey: true, altKey: true }), false);     // AltGr+e (€ 등)
  assert.equal(key('b', { shiftKey: true }), false);
  assert.equal(P.shouldBlockKey(null), false);
  assert.equal(P.shouldBlockKey({}), false);
});

test('toPlainPaste: 어떤 형식이 와도 글자만, 글자가 없으면 붙이지 않음', () => {
  const F = P.FMT;
  assert.deepEqual(P.toPlainPaste(F.Text, '안녕', undefined), { format: F.Text, data: '안녕' });
  assert.deepEqual(P.toPlainPaste(F.HtmlElement, {}, '굵게'), { format: F.Text, data: '굵게' });
  assert.deepEqual(P.toPlainPaste(F.Internal, 'asc_internal', '굵게'), { format: F.Text, data: '굵게' });
  assert.deepEqual(P.toPlainPaste(F.Html, '<b>x</b>', 'x'), { format: F.Text, data: 'x' });
  assert.equal(P.toPlainPaste(F.HtmlElement, {}, ''), null);          // 그림만 복사한 경우
  assert.equal(P.toPlainPaste(F.HtmlElement, {}, undefined), null);
  assert.equal(P.toPlainPaste(F.Image, {}, null), null);
});
