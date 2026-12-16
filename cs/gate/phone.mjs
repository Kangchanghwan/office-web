// 휴대폰 텍스트 모드(?device=phone) 확인: 모바일 에뮬레이션(isMobile, hasTouch, 390x844)으로 iPhone UA 한 번, Android Chrome UA 한 번.
// docx/xlsx/pptx 를 ?embed=cs&device=phone 으로 열어
//   (a) 도구줄·왼쪽/오른쪽 메뉴가 안 보이고 문서 영역이 화면 폭을 채움
//   (b) 터치 탭으로 커서가 놓이고 입력 요소(TEXTAREA)에 포커스가 가며, keyboard.insertText 한 글자가 문서에 들어감
//   (c) 서식 단축키·컨텍스트 메뉴(우클릭, 길게 누르기)·붙여넣기가 서식을 바꾸지 못함 (device 없는 대조군에서는 바뀌어야 시험이 의미 있음)
//   (d) embed 저장 왕복: dirty 이벤트 -> export -> 다시 open -> 입력한 글자가 남아 있음
//   pdf: 도구줄 없이 열리고 export 됨 (보기 + 양식 입력만)
// 사용: node cs/gate/phone.mjs http://127.0.0.1:8080        (환경변수 PHONE_SHOTS=폴더 면 화면 사진을 저장, CHROME_EXE 로 브라우저 지정)
import { chromium } from 'playwright';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const BASE = process.argv[2] || 'http://127.0.0.1:8080';
const HERE = path.dirname(fileURLToPath(import.meta.url));
const FIX = path.join(HERE, 'fixtures');
const PARENT = 'http://localhost:9911';
const SHOTS = process.env.PHONE_SHOTS || '';
const TEXT = '한글 입력 시험';
const UA = {
  iphone: 'Mozilla/5.0 (iPhone; CPU iPhone OS 17_5 like Mac OS X) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.5 Mobile/15E148 Safari/604.1',
  android: 'Mozilla/5.0 (Linux; Android 14; Pixel 8) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Mobile Safari/537.36',
};
// 탭할 자리(css px, 390x844 기준): 본문 글자 / 셀 B2 / 글상자 글자
const TAP = { docx: [127, 96], xlsx: [122, 82], pptx: [97, 309] };
const TABLE_CELL = [76, 112];   // docx 표 안
const ALLOWED_ICONS = ['btn-cut', 'btn-copy', 'btn-paste'];

const parentHtml = q => `<!doctype html><meta charset=utf-8><meta name=viewport content="width=device-width,initial-scale=1"><body style="margin:0">
<iframe id=f src="${BASE}/?${q}" style="width:100vw;height:100vh;border:0;display:block"></iframe>
<script>
window.events = []; window.pending = {}; let n = 0;
addEventListener('message', e => {
  const d = e.data; if (!d || d.cbEdit !== 1) return;
  if (d.event) { window.events.push(d); return; }
  const p = window.pending[d.id]; if (p) { delete window.pending[d.id]; p(d); }
});
window.call = (method, args, transfer) => new Promise(res => {
  const id = 'r' + (++n); window.pending[id] = res;
  document.getElementById('f').contentWindow.postMessage({ cbEdit: 1, id, method, args }, ${JSON.stringify(new URL(BASE).origin)}, transfer || []);
});
</script>`;

const launchOpts = { args: ['--disable-features=LocalNetworkAccessChecks,LocalNetworkAccessChecksWebSockets,PrivateNetworkAccessSendPreflights'] };
if (process.env.CHROME_EXE) launchOpts.executablePath = process.env.CHROME_EXE;
const browser = await chromium.launch(launchOpts);

let failed = 0;
const report = [];
const check = (label, ok, note = '') => {
  if (!ok) failed++;
  report.push({ label, ok, note });
  console.log(`${ok ? 'PASS' : 'FAIL'}  ${label}${note ? '  ' + note : ''}`);
};

async function session(kind, query, file) {
  const ctx = await browser.newContext({ viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true, deviceScaleFactor: 3, userAgent: UA[kind] });
  await ctx.route(PARENT + '/**', r => r.fulfill({ status: 200, contentType: 'text/html', body: parentHtml(query) }));
  const page = await ctx.newPage();
  page.on('pageerror', e => console.log('  pageerror', String(e).slice(0, 120)));
  await page.goto(PARENT + '/p.html');
  await page.waitForFunction(() => window.events.some(e => e.event === 'ready'), null, { timeout: 120000 });
  const S = { ctx, page, kind };
  S.call = (m, a) => page.evaluate(async ([m, a]) => {
    const r = await window.call(m, a);
    if (r.ok && r.result && r.result.bytes instanceof ArrayBuffer) r.result.bytes = Array.from(new Uint8Array(r.result.bytes));
    return r;
  }, [m, a || {}]);
  S.open = async (name, buf) => {
    const r = await page.evaluate(async ([name, arr]) => {
      const ab = new Uint8Array(arr).buffer;
      return await window.call('open', { name, bytes: ab }, [ab]);
    }, [name, Array.from(buf)]);
    if (!r.ok) throw new Error('open ' + JSON.stringify(r.error));
    await page.waitForTimeout(2500);
    S.fr = page.frames().filter(f => /\/web-apps\/apps\/\w+editor\/main\/index\.html/.test(f.url())).pop();
    return r;
  };
  if (file) await S.open(file, fs.readFileSync(path.join(FIX, file)));
  return S;
}

// 문서 안 글자 / 서식을 읽는 함수 (editor iframe 의 Asc.editor.callCommand, 문서 빌더 Api)
const READ = {
  docx: function () { var d = Api.GetDocument(), t = [], b = []; for (var i = 0; i < d.GetElementsCount(); i++) { var p = d.GetElement(i); if (!p.GetElementsCount) continue; t.push(p.GetText()); for (var j = 0; j < p.GetElementsCount(); j++) { var r = p.GetElement(j); if (r.GetTextPr) { var tp = r.GetTextPr(); b.push((tp.GetBold() ? 'B' : '') + (tp.GetItalic() ? 'I' : '') + (tp.GetUnderline() ? 'U' : '')); } } } return JSON.stringify({ text: t.join('|'), fmt: b.join(',') }); },
  xlsx: function () { var s = Api.GetActiveSheet(), t = []; for (var r = 1; r <= 4; r++) for (var c = 1; c <= 3; c++) t.push(s.GetCells(r, c).GetValue()); return JSON.stringify({ text: t.join('|'), fmt: '' }); },
  pptx: function () { var p = Api.GetPresentation(), t = [], b = []; for (var i = 0; i < p.GetSlidesCount(); i++) { var sh = p.GetSlideByIndex(i).GetAllShapes(); sh.forEach(function (x) { var dc = x.GetDocContent && x.GetDocContent(); if (!dc) return; for (var j = 0; j < dc.GetElementsCount(); j++) { var pa = dc.GetElement(j); t.push(pa.GetText()); for (var k = 0; k < pa.GetElementsCount(); k++) { var tp = pa.GetElement(k).GetTextPr(); b.push((tp.GetBold() ? 'B' : '') + (tp.GetItalic() ? 'I' : '')); } } }); } return JSON.stringify({ text: t.join('|'), fmt: b.join(',') }); },
};
const readDoc = async (S, ext) => {
  const d = JSON.parse(await S.fr.evaluate(([src]) => new Promise((res, rej) => {
    Asc.editor.callCommand(new Function('return (' + src + ')()'), false, v => res(v));
    setTimeout(() => rej(new Error('callCommand timeout')), 10000);
  }), [READ[ext].toString()]));
  // 스프레드시트 문서 빌더에는 글꼴 읽기 함수가 없어서, 활성 셀의 서식을 편집기 API 로 읽는다
  if (ext === 'xlsx') d.fmt = await S.fr.evaluate(() => { const x = Asc.editor.asc_getCellInfo().asc_getXfs(), f = (x && x.font) || {}; return (f.b ? 'B' : '') + (f.i ? 'I' : '') + (f.u && f.u !== 2 ? 'U' : ''); });
  return d;
};

const VIS_IDS = ['toolbar', 'left-menu', 'right-menu'];
const visibleUi = S => S.fr.evaluate(ids => ids.filter(id => {
  const e = document.getElementById(id); if (!e) return false;
  const r = e.getBoundingClientRect(), cs = getComputedStyle(e);
  return r.width > 0 && r.height > 0 && cs.display !== 'none' && cs.visibility !== 'hidden';
}), VIS_IDS);
const sdkWidth = S => S.fr.evaluate(() => Math.round(document.getElementById('editor_sdk').getBoundingClientRect().width));
const menuIcons = S => S.fr.evaluate(() => [...document.querySelectorAll('[id^=menu-container] ul.dropdown-menu')]
  .filter(u => u.getBoundingClientRect().width > 0)
  .flatMap(u => [...u.children].filter(l => l.getBoundingClientRect().height > 0 && !l.classList.contains('divider'))
    .map(l => { const i = l.querySelector('.menu-item-icon'); return i ? i.className : ('(아이콘 없음) ' + (l.innerText || '').trim().slice(0, 20)); })));
async function longPress(S, x, y) {
  const cdp = await S.ctx.newCDPSession(S.page);
  await cdp.send('Input.dispatchTouchEvent', { type: 'touchStart', touchPoints: [{ x, y }] });
  await S.page.waitForTimeout(1200);
  await cdp.send('Input.dispatchTouchEvent', { type: 'touchEnd', touchPoints: [] });
  await S.page.waitForTimeout(800);
  await cdp.detach();
}
const onlyAllowed = icons => icons.every(c => ALLOWED_ICONS.some(a => (' ' + c + ' ').includes(' ' + a + ' ')));
const hasBold = f => /[BIU]/.test(f || '');

async function oneKind(kind) {
  const tag = `[${kind}]`;
  for (const ext of ['docx', 'xlsx', 'pptx']) {
    const S = await session(kind, 'embed=cs&device=phone', 't.' + ext);
    const t = TAP[ext];
    // (a) 화면
    const vis = await visibleUi(S);
    const w = await sdkWidth(S);
    check(`${tag} ${ext} (a) 도구줄·왼쪽·오른쪽 메뉴 안 보임, 문서 영역이 화면 폭을 채움`, vis.length === 0 && w >= 380, `보이는 것 ${JSON.stringify(vis)}, 문서 폭 ${w}px`);
    if (SHOTS && kind === 'iphone') { fs.mkdirSync(SHOTS, { recursive: true }); await S.page.screenshot({ path: path.join(SHOTS, `office-phone-${ext}-open.png`) }); }
    // (b) 터치 입력
    const before = await readDoc(S, ext);
    await S.page.evaluate(() => window.events.length = 0);
    await S.page.touchscreen.tap(t[0], t[1]);
    await S.page.waitForTimeout(600);
    const active = await S.fr.evaluate(() => { const a = document.activeElement; return a.tagName + '#' + a.id; });
    await S.page.keyboard.insertText(TEXT);
    if (ext === 'xlsx') await S.page.keyboard.press('Enter');
    await S.page.waitForTimeout(800);
    const after = await readDoc(S, ext);
    check(`${tag} ${ext} (b) 탭 -> 입력 요소 포커스`, /^TEXTAREA/.test(active), active);
    check(`${tag} ${ext} (b) insertText 가 문서에 들어감`, after.text.includes(TEXT) && !before.text.includes(TEXT), after.text.slice(0, 80));
    if (SHOTS && kind === 'iphone') await S.page.screenshot({ path: path.join(SHOTS, `office-phone-${ext}-typed.png`) });
    // (c) 서식 막기
    await S.page.keyboard.press('Control+a');
    for (const k of ['Control+b', 'Control+i', 'Control+u']) await S.page.keyboard.press(k);
    await S.page.waitForTimeout(500);
    const fmt = await readDoc(S, ext);
    check(`${tag} ${ext} (c) Ctrl+B/I/U 로 서식이 안 바뀜`, !hasBold(fmt.fmt) && fmt.text === after.text, `서식 ${fmt.fmt}`);
    // 붙여넣기: 서식 있는 HTML 이 와도 글자만
    await S.page.touchscreen.tap(t[0], t[1]); await S.page.waitForTimeout(500);
    await S.fr.evaluate(() => { Asc.editor.asc_PasteData(2, '<html><body><b><i>굵은기울임</i></b></body></html>', null, '굵은기울임'); });
    await S.page.waitForTimeout(2500);
    const pasted = await readDoc(S, ext);
    check(`${tag} ${ext} (c) HTML 붙여넣기는 글자만 들어오고 서식 없음`, pasted.text.includes('굵은기울임') && !hasBold(pasted.fmt), `서식 ${pasted.fmt}, 글자 ${pasted.text.slice(0, 60)}`);
    // (d) embed 저장 왕복
    const dirty = await S.page.evaluate(() => window.events.some(e => e.event === 'dirty' && e.dirty === true));
    const x = await S.call('export', {});
    const bytes = x.ok ? Buffer.from(x.result.bytes) : Buffer.alloc(0);
    check(`${tag} ${ext} (d) dirty 이벤트 + export(zip)`, dirty && x.ok && bytes[0] === 0x50 && bytes[1] === 0x4b, `dirty ${dirty}, ${bytes.length}B`);
    if (x.ok) {
      await S.call('markSaved', {});
      await S.open('rt.' + ext, bytes);
      const back = await readDoc(S, ext);
      // xlsx 는 붙여넣기 시험이 같은 셀(B2)을 덮어쓰므로, 다시 연 내용이 내보내기 직전 내용과 같은지로 본다
      check(`${tag} ${ext} (d) 내보낸 파일을 다시 열면 입력·붙여넣은 글자가 그대로 남아 있음`, back.text === pasted.text && (ext === 'xlsx' || back.text.includes(TEXT)), back.text.slice(0, 80));
    }
    // (c) 컨텍스트 메뉴: 길게 누르면 스프레드시트는 셀 편집 모드로 들어가므로 다른 검사가 끝난 뒤에 한다
    await S.page.touchscreen.tap(t[0], t[1]); await S.page.waitForTimeout(300);
    await S.page.mouse.click(t[0], t[1], { button: 'right' }); await S.page.waitForTimeout(700);
    let icons = await menuIcons(S);
    check(`${tag} ${ext} (c) 우클릭 메뉴는 잘라내기·복사·붙여넣기만`, icons.length > 0 && onlyAllowed(icons), JSON.stringify(icons.map(c => c.replace('menu-item-icon menu__icon ', ''))));
    await S.page.keyboard.press('Escape');
    await S.page.touchscreen.tap(t[0], t[1]); await S.page.waitForTimeout(300);
    await longPress(S, t[0], t[1]);
    icons = await menuIcons(S);
    check(`${tag} ${ext} (c) 길게 누르기 메뉴는 잘라내기·복사·붙여넣기만`, onlyAllowed(icons), icons.length ? JSON.stringify(icons.map(c => c.replace('menu-item-icon menu__icon ', ''))) : '메뉴 없음');
    await S.page.keyboard.press('Escape'); await S.page.waitForTimeout(300);
    if (ext === 'docx') {
      await S.page.touchscreen.tap(...TABLE_CELL); await S.page.waitForTimeout(300);
      await S.page.mouse.click(TABLE_CELL[0], TABLE_CELL[1], { button: 'right' }); await S.page.waitForTimeout(700);
      icons = await menuIcons(S);
      check(`${tag} docx (c) 표 안 우클릭 메뉴도 잘라내기·복사·붙여넣기만`, onlyAllowed(icons), JSON.stringify(icons.map(c => c.replace('menu-item-icon menu__icon ', ''))));
      await S.page.keyboard.press('Escape');
    }
    await S.ctx.close();
  }
  // pdf: 보기 + 양식 입력
  {
    const S = await session(kind, 'embed=cs&device=phone', 't.pdf');
    const vis = await visibleUi(S), w = await sdkWidth(S);
    check(`${tag} pdf 도구줄·메뉴 안 보임, 폭 채움`, vis.length === 0 && w >= 380, `보이는 것 ${JSON.stringify(vis)}, 폭 ${w}px`);
    const x = await S.call('export', {});
    const ok = x.ok && Buffer.from(x.result.bytes.slice(0, 5)).toString() === '%PDF-';
    check(`${tag} pdf export`, ok);
    await S.ctx.close();
  }
}

// 대조군: device=phone 이 없으면 지금과 같아야 한다 (도구줄 보임, Ctrl+B 먹음)
{
  const S = await session('iphone', 'embed=cs', 't.docx');
  const vis = await visibleUi(S);
  await S.page.touchscreen.tap(...TAP.docx); await S.page.waitForTimeout(400);
  await S.page.keyboard.press('Control+a'); await S.page.keyboard.press('Control+b'); await S.page.waitForTimeout(500);
  const f = await readDoc(S, 'docx');
  check('[대조군] device 없음: 도구줄이 보이고 Ctrl+B 가 먹힘', vis.includes('toolbar') && /B/.test(f.fmt), `보이는 것 ${JSON.stringify(vis)}, 서식 ${f.fmt}`);
  await S.ctx.close();
}

await oneKind('iphone');
await oneKind('android');
await browser.close();
fs.writeFileSync(path.join(HERE, 'phone-report.json'), JSON.stringify(report, null, 2));
console.log(failed ? `\n${failed}건 실패` : '\n전부 통과');
process.exit(failed ? 1 : 0);
