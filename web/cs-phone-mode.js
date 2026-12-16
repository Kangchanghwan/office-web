// [cs] 휴대폰 텍스트 모드 (?device=phone). 데스크톱 편집기(type: 'desktop')를 그대로 쓰되 화면 장식을 걷어 내고
// 글자 입력만 남긴다. (type: 'mobile' 은 오픈소스판에서 편집이 빠져 있어 쓰지 않는다: 원본 mobile/src/lib/patch.jsx 의
// isSupportEditFeature = () => false.)
//
//   1) DocsAPI 설정: 도구줄·왼쪽/오른쪽 메뉴·눈금자·플러그인·댓글·채팅·검토 UI 를 숨긴다 (공식 customization 옵션)
//   2) 같은 출처 editor iframe 에 거는 것 (공식 옵션으로는 "글자만" 권한이 없어서):
//        - 컨텍스트 메뉴(길게 누르기 포함): 잘라내기·복사·붙여넣기만 남기고 나머지 항목을 숨김
//        - 붙여넣기: 서식 없는 글자만 (asc_PasteData 를 글자 형식으로 바꿈)
//        - 서식 단축키(Ctrl+B/I/U …) 무시
//   sdkjs/x2t 엔진은 고치지 않는다. 안 되는 것은 cs/PATCHES.md 와 PR 본문의 limits 에 적는다.
//
// 순수 로직(주소 판별, 설정 만들기, 메뉴·키 판별, 붙여넣기 변환)은 DOM 에 의존하지 않아 node 로 시험한다
// (cs/test/phone-mode.test.cjs).
(function (root) {
    'use strict';

    // 주소 쿼리에 device=phone 이 있으면 켠다. embed=cs 여부와 무관.
    function isPhoneMode(search) {
        try { return new URLSearchParams(String(search || '')).get('device') === 'phone'; }
        catch (e) { return false; }
    }

    // pdf: 글자 편집 기능이 없고 주석·양식 도구도 도구줄에만 있어, 도구줄을 숨기면 할 수 있는 일이 보기뿐이다.
    // 그래서 pdf 는 "보기 + 양식 칸 입력"(mode=fillforms)로 연다.
    function modeFor(docType) { return docType === 'pdf' ? 'pdf-fill' : 'text'; }

    function assign(dst, src) { for (var k in src) if (Object.prototype.hasOwnProperty.call(src, k)) dst[k] = src[k]; return dst; }

    // DocsAPI.DocEditor 에 넘길 설정에 텍스트 모드를 덧씌운다. 원본 객체를 고쳐 돌려준다.
    // docType: 'word' | 'cell' | 'slide' | 'pdf'
    function applyConfig(cfg, docType) {
        var ec = cfg.editorConfig = cfg.editorConfig || {};
        var c = ec.customization = ec.customization || {};
        // 스프레드시트는 시트 탭이 상태줄 안에 있어서 상태줄을 남긴다 (시트를 못 옮기면 쓸 수 없음).
        var keepStatus = docType === 'cell';
        c.layout = assign(c.layout || {}, {
            toolbar: false,
            leftMenu: false,
            rightMenu: false,
            statusBar: keepStatus,
            header: { users: false, save: false, editMode: false, user: false }
        });
        assign(c, {
            toolbar: false, leftMenu: false, rightMenu: false, statusBar: keepStatus,
            hideRightMenu: true, hideRulers: true, hideNotes: true,
            compactHeader: true, compactToolbar: true, toolbarHideFileName: true,
            comments: false, chat: false, help: false, plugins: false, macros: false,
            zoom: docType === 'slide' ? -1 : (docType === 'word' ? -2 : 100)
        });
        c.ai = { disabled: true };
        c.features = assign(c.features || {}, { featuresTips: false });
        var d = cfg.document = cfg.document || {};
        d.permissions = assign(d.permissions || {}, { comment: false, chat: false, review: false });
        if (docType === 'pdf') {
            d.permissions.edit = false;           // 글자 편집 없음
            ec.mode = 'view';                     // api.js 가 &mode=fillforms 를 붙인다 (pdf 만): 보기 + 양식 입력
        }
        return cfg;
    }

    // ---- 컨텍스트 메뉴: 남길 항목 (아이콘 클래스로 판별. 글자는 언어마다 달라서 쓰지 않는다) ----
    var ALLOWED_MENU_ICONS = ['btn-cut', 'btn-copy', 'btn-paste'];
    function isAllowedMenuIcon(className) {
        var s = ' ' + String(className || '').replace(/\s+/g, ' ') + ' ';
        for (var i = 0; i < ALLOWED_MENU_ICONS.length; i++) if (s.indexOf(' ' + ALLOWED_MENU_ICONS[i] + ' ') >= 0) return true;
        return false;
    }

    // ---- 키: 서식·구조를 바꾸는 단축키는 막고, 입력·이동·선택·복사·붙여넣기·되돌리기·저장은 둔다 ----
    // Ctrl/Cmd 조합은 허용 목록만 통과. (Alt 만 누른 조합은 맥에서 특수문자 입력이라 건드리지 않는다.)
    var CTRL_KEEP = { a: 1, c: 1, v: 1, x: 1, z: 1, y: 1, s: 1, ArrowLeft: 1, ArrowRight: 1, ArrowUp: 1, ArrowDown: 1,
                      Home: 1, End: 1, PageUp: 1, PageDown: 1, Backspace: 1, Delete: 1, Insert: 1 };
    function shouldBlockKey(e) {
        if (!e) return false;
        var ctrl = !!(e.ctrlKey || e.metaKey);
        if (!ctrl) return false;
        var k = String(e.key || '');
        var lower = k.length === 1 ? k.toLowerCase() : k;
        if (e.altKey && !/^[0-9]$/.test(k)) return false;   // AltGr(= Ctrl+Alt) 로 글자를 치는 자판 보호. 제목 단축키(Ctrl+Alt+숫자)만 막는다
        if (e.shiftKey && lower === 'v') return false;      // Ctrl+Shift+V (글자만 붙여넣기)
        return !Object.prototype.hasOwnProperty.call(CTRL_KEEP, lower);
    }

    // ---- 붙여넣기: 서식 없는 글자만 ----
    // sdkjs 의 asc_PasteData(format, data1, data2, text_data) 형식 값 (common/clipboard_base.js c_oAscClipboardDataFormat)
    var FMT = { Text: 1, Html: 2, Internal: 4, HtmlElement: 8, Rtf: 16, Image: 32 };
    // 돌려주는 값: { format, data } 로 글자만 붙이거나, null (붙이지 않음).
    function toPlainPaste(format, data1, textData) {
        if (format === FMT.Text) return { format: FMT.Text, data: data1 };
        if (typeof textData === 'string' && textData !== '') return { format: FMT.Text, data: textData };
        return null;
    }

    var api = {
        isPhoneMode: isPhoneMode, modeFor: modeFor, applyConfig: applyConfig,
        isAllowedMenuIcon: isAllowedMenuIcon, shouldBlockKey: shouldBlockKey, toPlainPaste: toPlainPaste,
        FMT: FMT, ALLOWED_MENU_ICONS: ALLOWED_MENU_ICONS
    };
    if (typeof module !== 'undefined' && module.exports) { module.exports = api; return; }
    root.CsPhoneMode = api;

    // ================= 브라우저 쪽: editor iframe 에 걸기 =================
    if (!root.document || !isPhoneMode(root.location && root.location.search)) return;

    var CSS = [
        '.cs-phone-hide{display:none !important}'
    ].join('\n');

    function hideEl(el) { if (el && el.classList) el.classList.add('cs-phone-hide'); }

    // 보이는 메뉴(ul)에서 허용 밖 항목을 숨긴다. 남은 게 없으면 메뉴를 닫는다.
    function filterMenu(menu) {
        var ul = menu && menu.cmpEl && menu.cmpEl[0];
        if (!ul) return;
        if (ul.tagName !== 'UL') ul = ul.querySelector('ul.dropdown-menu') || ul;
        var kept = 0, lis = ul.children;
        for (var i = 0; i < lis.length; i++) {
            var li = lis[i];
            var ic = li.querySelector(':scope > a > .menu-item-icon, :scope > .menu-item-icon, .menu-item-icon');
            if (ic && isAllowedMenuIcon(ic.className) && !li.classList.contains('hidden')) kept++;
            else if (ic && isAllowedMenuIcon(ic.className)) { /* 컨트롤러가 일부러 숨긴 허용 항목 */ }
            else hideEl(li);
        }
        if (!kept && menu.hide) menu.hide();
    }

    function patchEditorWindow(w) {
        if (w.__csPhonePatched) return true;
        var ed = w.Asc && w.Asc.editor, app = w.DE || w.SSE || w.PE;
        if (!ed || !w.AscCommon || !app || typeof app.getController !== 'function') return false;
        var dh; try { dh = app.getController('DocumentHolder'); } catch (e) { dh = null; }
        if (!dh || typeof dh.showPopupMenu !== 'function' || typeof ed.asc_PasteData !== 'function') return false;
        w.__csPhonePatched = true;

        var doc = w.document, st = doc.createElement('style');
        st.textContent = CSS; (doc.head || doc.documentElement).appendChild(st);

        // 1) 컨텍스트 메뉴 (오른쪽 클릭, 길게 누르기 모두 showPopupMenu 로 온다)
        var origShow = dh.showPopupMenu;
        dh.showPopupMenu = function (menu) {
            var r = origShow.apply(this, arguments);
            try { filterMenu(menu); } catch (e) { /* 메뉴 모양이 달라도 편집은 계속 */ }
            return r;
        };

        // 2) 붙여넣기: 어떤 경로(paste 이벤트, navigator.clipboard)로 와도 글자만
        var origPaste = ed.asc_PasteData;
        ed.asc_PasteData = function (format, data1, data2, textData) {
            var p = toPlainPaste(format, data1, textData);
            if (!p) return;
            var args = Array.prototype.slice.call(arguments);
            args[0] = p.format; args[1] = p.data; args[2] = null; args[3] = undefined;
            return origPaste.apply(this, args);
        };
        doc.addEventListener('paste', function () { try { w.AscCommon.isDisableRawPaste = true; } catch (e) {} }, true);

        // 3) 서식 단축키
        w.addEventListener('keydown', function (e) {
            if (shouldBlockKey(e)) { e.preventDefault(); e.stopImmediatePropagation(); }
        }, true);
        return true;
    }

    // 문서가 다 뜬 뒤 한 번 맞추는 것 (공개 함수만 쓴다)
    //  - 프레젠테이션: 슬라이드 썸네일을 왼쪽 세로 줄 대신 아래 가로 줄로 (슬라이드 넘기기용 목록은 남기되 화면 폭을 안 먹게)
    //  - pdf: 폭에 맞춰 보여 주기
    function fitWindow(w) {
        if (w.__csPhoneFit) return;
        var ed = w.Asc && w.Asc.editor; if (!ed) return;
        try {
            if (w.PE && ed.WordControl && ed.WordControl.m_oLogicDocument && w.AscCommon && w.AscCommon.thumbnailsPositionMap && ed.asc_SetThumbnailsPosition) {
                w.__csPhoneFit = true;
                ed.asc_SetThumbnailsPosition(w.AscCommon.thumbnailsPositionMap.bottom);
            } else if (w.PDFE && ed.DocumentRenderer && ed.DocumentRenderer.file && ed.DocumentRenderer.file.pages && ed.DocumentRenderer.file.pages.length && ed.zoomFitToWidth) {
                w.__csPhoneFit = true;
                ed.zoomFitToWidth();
            }
        } catch (e) { /* 맞춤 실패는 무시 */ }
    }

    function tick() {
        var fr = root.document.querySelector('iframe[name="frameEditor"]');
        var w = fr && fr.contentWindow;
        try { if (w && !w.__csPhonePatched) patchEditorWindow(w); if (w) fitWindow(w); } catch (e) { /* 다른 출처이거나 아직 로딩 중 */ }
    }
    root.setInterval(tick, 150);
})(typeof self !== 'undefined' ? self : this);
