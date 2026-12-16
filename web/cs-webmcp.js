// [cs] WebMCP 도구 (document.modelContext). 최상위 문서(index.html, docx.html 등)에서만 등록한다.
//
// 편집기는 같은 출처의 iframe[name="frameEditor"] 안에서 돌아가므로, 이 파일은 최상위 문서에서
// iframe.contentWindow.Asc.editor 의 callCommand(fn, recalc, callback) 를 부른다.
// callCommand 는 ONLYOFFICE 가 매크로 실행에 쓰는 공개 함수(sdkjs common/apiBase.js 의 prot["callCommand"])이고,
// 안에서 문서 빌더 `Api`(GetDocument, GetActiveSheet ...)를 쓸 수 있다. 라이선스 확인이 없고, 엔진 수정도 필요 없다.
// 화면 클릭은 쓰지 않는다. 문서를 읽고 고치는 모든 동작이 함수 호출이다.
//
// 지원하지 않는 브라우저(document.modelContext 없음)에서는 아무 일도 하지 않고 소리도 내지 않는다.
// 순수 로직은 node 로 시험한다(cs/test/webmcp.test.cjs).
(function (root) {
    'use strict';

    // Chrome 안내: 도구 하나에 함수 하나, 출력 1.5K 자 이하, 매개변수 설명 150자 이하
    var LIMITS = {
        out: 1500,          // 도구 출력 최대 글자 수
        chunk: 1000,        // read_document_text 기본 조각
        chunkMax: 1200,
        search: 200,        // 찾을 글 최대 길이
        replace: 2000,
        paraText: 4000,     // insert_paragraph 한 번에 넣는 글 최대 길이
        paras: 20,          // 한 번에 넣는 문단 수
        readCells: 200,     // read_range 한 번에 읽는 칸 수
        setCells: 100,      // set_cells 한 번에 쓰는 칸 수
        cellText: 1000,     // 칸 하나에 쓰는 글 최대 길이
        timeoutMs: 20000
    };
    var CELL_RE = /^([A-Z]{1,3})([1-9][0-9]{0,6})$/;

    // ---------- 편집기 안에서 실행되는 스크립트 ----------
    // 주의: 아래 함수는 toString() 으로 편집기 창에 넘겨 실행된다. 바깥 변수를 쓰면 안 된다.
    // 입력은 Asc.scope 로, 결과는 JSON 문자열로 주고받는다(예외는 편집기가 삼키므로 직접 잡는다).
    function scriptReadText() {
        try {
            var doc = Api.GetDocument();
            var text = doc.GetText({ ParaSeparator: '\n', TableRowSeparator: '\n', TableCellSeparator: '\t', NewLineSeparator: '\n' });
            return JSON.stringify({ ok: true, text: String(text || '') });
        } catch (e) { return JSON.stringify({ ok: false, error: String(e && e.message || e) }); }
    }
    function scriptFindReplace() {
        try {
            var s = Asc.scope, doc = Api.GetDocument();
            var hits = doc.Search(s.search, s.matchCase);
            var n = hits ? hits.length : 0;
            if (n > 0) doc.SearchAndReplace({ searchString: s.search, replaceString: s.replace, matchCase: s.matchCase });
            return JSON.stringify({ ok: true, matches: n });
        } catch (e) { return JSON.stringify({ ok: false, error: String(e && e.message || e) }); }
    }
    function scriptInsertParagraphs() {
        try {
            var s = Asc.scope, doc = Api.GetDocument();
            var count = doc.GetElementsCount();
            if (s.after >= count) return JSON.stringify({ ok: false, error: 'after_index is out of range (document has ' + count + ' top-level elements)' });
            for (var i = 0; i < s.paras.length; i++) {
                var p = Api.CreateParagraph();
                p.AddText(s.paras[i]);
                if (s.after < 0) doc.Push(p); else doc.AddElement(s.after + 1 + i, p);
            }
            return JSON.stringify({ ok: true, inserted: s.paras.length, elements: doc.GetElementsCount() });
        } catch (e) { return JSON.stringify({ ok: false, error: String(e && e.message || e) }); }
    }
    function scriptReadRange() {
        try {
            var s = Asc.scope;
            var sh = s.sheet ? Api.GetSheet(s.sheet) : Api.GetActiveSheet();
            if (!sh) {
                var names = [];
                try { names = Api.GetSheets().map(function (x) { return x.GetName(); }); } catch (e2) {}
                return JSON.stringify({ ok: false, error: 'sheet not found' + (names.length ? '; sheets: ' + names.join(', ') : '') });
            }
            var v = sh.GetRange(s.range).GetValue();
            if (!Array.isArray(v)) v = [[v]];
            return JSON.stringify({ ok: true, sheet: sh.GetName(), values: v });
        } catch (e) { return JSON.stringify({ ok: false, error: String(e && e.message || e) }); }
    }
    function scriptSetCells() {
        try {
            var s = Asc.scope;
            var sh = s.sheet ? Api.GetSheet(s.sheet) : Api.GetActiveSheet();
            if (!sh) {
                var names = [];
                try { names = Api.GetSheets().map(function (x) { return x.GetName(); }); } catch (e2) {}
                return JSON.stringify({ ok: false, error: 'sheet not found' + (names.length ? '; sheets: ' + names.join(', ') : '') });
            }
            var done = 0, failed = [];
            for (var i = 0; i < s.cells.length; i++) {
                var c = s.cells[i];
                if (sh.GetRange(c.cell).SetValue(c.value) === false) failed.push(c.cell); else done++;
            }
            return JSON.stringify({ ok: true, sheet: sh.GetName(), set: done, failed: failed });
        } catch (e) { return JSON.stringify({ ok: false, error: String(e && e.message || e) }); }
    }

    // ---------- 도우미 ----------
    function fail(message) { return new Error(message); }
    function isObj(x) { return x !== null && typeof x === 'object' && !Array.isArray(x); }
    function colToNum(letters) { var n = 0; for (var i = 0; i < letters.length; i++) n = n * 26 + (letters.charCodeAt(i) - 64); return n; }
    function out(obj) {
        var s = typeof obj === 'string' ? obj : JSON.stringify(obj);
        return s.length > LIMITS.out ? s.slice(0, LIMITS.out - 1) + '…' : s;
    }
    function toInt(v, def, min, max) {
        if (v === undefined || v === null) return def;
        if (typeof v !== 'number' || !isFinite(v) || Math.floor(v) !== v) throw fail('expected an integer, got ' + JSON.stringify(v));
        if (v < min || v > max) throw fail('integer out of range ' + min + '..' + max + ': ' + v);
        return v;
    }
    // "B2" 또는 "A1:D10" -> {a, b, cells}. 규칙에 안 맞으면 null.
    function parseRange(raw) {
        if (typeof raw !== 'string') return null;
        var parts = raw.trim().toUpperCase().split(':');
        if (parts.length > 2) return null;
        var m1 = CELL_RE.exec(parts[0]), m2 = CELL_RE.exec(parts[parts.length - 1]);
        if (!m1 || !m2) return null;
        var c1 = colToNum(m1[1]), c2 = colToNum(m2[1]), r1 = +m1[2], r2 = +m2[2];
        if (c1 > c2 || r1 > r2) return null;
        var a = parts[0], b = parts[parts.length - 1];
        return { text: parts.length === 1 ? a : a + ':' + b, rows: r2 - r1 + 1, cols: c2 - c1 + 1, cells: (r2 - r1 + 1) * (c2 - c1 + 1) };
    }
    function sheetName(v) {
        if (v === undefined || v === null || v === '') return '';
        if (typeof v !== 'string' || v.length > 64) throw fail('sheet must be a name of at most 64 characters');
        return v;
    }

    // ---------- 도구 정의 ----------
    // deps: { getContext() -> {win, ed, kind}|null, isEmbed, requestSave() }
    //   kind: 'word' | 'cell' | 'slide' | 'pdf'
    function createTools(deps) {
        function context(kind, label) {
            var ctx = deps.getContext();
            if (!ctx || !ctx.ed) throw fail('No document is open in the editor.');
            if (ctx.kind !== kind) throw fail('This tool needs ' + label + ', but the open document is ' + ({ cell: 'a spreadsheet', word: 'a text document', slide: 'a presentation', pdf: 'a PDF' }[ctx.kind] || 'of a different kind') + '.');
            return ctx;
        }
        // 편집기에 스크립트를 보내고 결과(JSON)를 받는다. undefined 는 "지금 실행할 수 없음".
        function run(ctx, fn, scope) {
            return new Promise(function (resolve, reject) {
                var done = false;
                var timer = setTimeout(function () { if (!done) { done = true; reject(fail('The editor did not answer in time.')); } }, LIMITS.timeoutMs);
                try {
                    ctx.win.Asc.scope = scope || {};
                    ctx.ed.callCommand(fn, true, function (ret) {
                        if (done) return;
                        done = true; clearTimeout(timer);
                        if (typeof ret !== 'string') { reject(fail('The editor is busy or the document cannot be edited right now. Try again.')); return; }
                        var res;
                        try { res = JSON.parse(ret); } catch (e) { reject(fail('The editor returned an unreadable result.')); return; }
                        if (!res || res.ok !== true) { reject(fail((res && res.error) || 'The editor reported an error.')); return; }
                        resolve(res);
                    });
                } catch (e) { if (!done) { done = true; clearTimeout(timer); reject(fail(String(e && e.message || e))); } }
            });
        }

        var tools = [];

        tools.push({
            name: 'read_document_text',
            description: 'Read the plain text of the open Word document in pages. Returns total length, the text slice and next_offset (null at the end). Call again with next_offset to continue. Text-document files only.',
            inputSchema: {
                type: 'object',
                properties: {
                    offset: { type: 'integer', minimum: 0, description: 'Character offset to start from. Default 0.' },
                    limit: { type: 'integer', minimum: 1, maximum: LIMITS.chunkMax, description: 'Max characters to return. Default ' + LIMITS.chunk + ', max ' + LIMITS.chunkMax + '.' }
                }
            },
            annotations: { readOnlyHint: true, untrustedContentHint: true },
            execute: function (input) {
                input = isObj(input) ? input : {};
                var offset = toInt(input.offset, 0, 0, 1e9), limit = toInt(input.limit, LIMITS.chunk, 1, LIMITS.chunkMax);
                var ctx = context('word', 'a Word document');
                return run(ctx, scriptReadText, {}).then(function (res) {
                    var text = res.text, total = text.length;
                    if (offset > total) throw fail('offset is past the end (total ' + total + ' characters)');
                    // JSON 이스케이프로 늘어나도 출력 한도 안에 들어오게 줄인다
                    var end = Math.min(total, offset + limit), body;
                    for (;;) {
                        body = { total: total, offset: offset, text: text.slice(offset, end), next_offset: end < total ? end : null };
                        if (JSON.stringify(body).length <= LIMITS.out || end - offset <= 1) break;
                        end = offset + Math.floor((end - offset) * 0.8);
                    }
                    return out(body);
                });
            }
        });

        tools.push({
            name: 'find_replace_text',
            description: 'Replace every occurrence of a text in the open Word document with another non-empty text, keeping formatting. Returns how many matches were replaced. Text-document files only.',
            inputSchema: {
                type: 'object',
                properties: {
                    find: { type: 'string', minLength: 1, maxLength: LIMITS.search, description: 'Text to find (plain text, not a pattern).' },
                    replace: { type: 'string', minLength: 1, maxLength: LIMITS.replace, description: 'Replacement text. Must not be empty.' },
                    match_case: { type: 'boolean', description: 'Case-sensitive match. Default false.' }
                },
                required: ['find', 'replace']
            },
            execute: function (input) {
                input = isObj(input) ? input : {};
                if (typeof input.find !== 'string' || !input.find || input.find.length > LIMITS.search) throw fail('find must be a non-empty string of at most ' + LIMITS.search + ' characters');
                if (typeof input.replace !== 'string' || !input.replace || input.replace.length > LIMITS.replace) throw fail('replace must be a non-empty string of at most ' + LIMITS.replace + ' characters');
                if (input.match_case !== undefined && typeof input.match_case !== 'boolean') throw fail('match_case must be a boolean');
                var ctx = context('word', 'a Word document');
                return run(ctx, scriptFindReplace, { search: input.find, replace: input.replace, matchCase: input.match_case === true }).then(function (res) {
                    return out({ replaced: res.matches });
                });
            }
        });

        tools.push({
            name: 'insert_paragraph',
            description: 'Insert one or more new paragraphs (split on line breaks) into the open Word document, at the end or after a top-level element. Returns the number inserted. Text-document files only.',
            inputSchema: {
                type: 'object',
                properties: {
                    text: { type: 'string', minLength: 1, maxLength: LIMITS.paraText, description: 'Paragraph text. Line breaks start new paragraphs (up to ' + LIMITS.paras + ').' },
                    after_index: { type: 'integer', minimum: 0, description: 'Insert after this 0-based top-level element. Omit to append at the end.' }
                },
                required: ['text']
            },
            execute: function (input) {
                input = isObj(input) ? input : {};
                if (typeof input.text !== 'string' || !input.text || input.text.length > LIMITS.paraText) throw fail('text must be a non-empty string of at most ' + LIMITS.paraText + ' characters');
                var paras = input.text.split(/\r\n|\r|\n/);
                if (paras.length > LIMITS.paras) throw fail('at most ' + LIMITS.paras + ' paragraphs per call');
                var after = input.after_index === undefined || input.after_index === null ? -1 : toInt(input.after_index, -1, 0, 1e7);
                var ctx = context('word', 'a Word document');
                return run(ctx, scriptInsertParagraphs, { paras: paras, after: after }).then(function (res) {
                    return out({ inserted: res.inserted, top_level_elements: res.elements });
                });
            }
        });

        tools.push({
            name: 'read_range',
            description: 'Read cell values from the open spreadsheet as a 2D array. Up to ' + LIMITS.readCells + ' cells per call; returns fewer rows if the output would be too long. Spreadsheet files only.',
            inputSchema: {
                type: 'object',
                properties: {
                    range: { type: 'string', description: 'A1 notation, e.g. "B2" or "A1:D10". At most ' + LIMITS.readCells + ' cells.' },
                    sheet: { type: 'string', maxLength: 64, description: 'Sheet name. Default is the active sheet.' }
                },
                required: ['range']
            },
            annotations: { readOnlyHint: true, untrustedContentHint: true },
            execute: function (input) {
                input = isObj(input) ? input : {};
                var r = parseRange(input.range);
                if (!r) throw fail('range must be A1 notation like "B2" or "A1:D10"');
                if (r.cells > LIMITS.readCells) throw fail('range has ' + r.cells + ' cells; the limit is ' + LIMITS.readCells);
                var sheet = sheetName(input.sheet);
                var ctx = context('cell', 'a spreadsheet');
                return run(ctx, scriptReadRange, { range: r.text, sheet: sheet }).then(function (res) {
                    var values = res.values, n = values.length, body;
                    for (;;) {
                        body = { sheet: res.sheet, range: r.text, rows_returned: n, values: values.slice(0, n) };
                        if (JSON.stringify(body).length <= LIMITS.out || n <= 1) break;
                        n = Math.max(1, Math.floor(n * 0.8));
                    }
                    return out(body);
                });
            }
        });

        tools.push({
            name: 'set_cells',
            description: 'Write values into cells of the open spreadsheet. A string starting with "=" is entered as a formula. Up to ' + LIMITS.setCells + ' cells per call. Returns how many were set. Spreadsheet files only.',
            inputSchema: {
                type: 'object',
                properties: {
                    cells: {
                        type: 'array', minItems: 1, maxItems: LIMITS.setCells,
                        description: 'Cells to write.',
                        items: {
                            type: 'object',
                            properties: {
                                cell: { type: 'string', description: 'Single cell in A1 notation, e.g. "B2".' },
                                value: { type: ['string', 'number', 'boolean'], description: 'Text, number, boolean, or formula starting with "=".' }
                            },
                            required: ['cell', 'value']
                        }
                    },
                    sheet: { type: 'string', maxLength: 64, description: 'Sheet name. Default is the active sheet.' }
                },
                required: ['cells']
            },
            execute: function (input) {
                input = isObj(input) ? input : {};
                if (!Array.isArray(input.cells) || !input.cells.length || input.cells.length > LIMITS.setCells) throw fail('cells must be a list of 1 to ' + LIMITS.setCells + ' items');
                var cells = input.cells.map(function (c, i) {
                    if (!isObj(c)) throw fail('cells[' + i + '] must be an object');
                    var a = typeof c.cell === 'string' ? c.cell.trim().toUpperCase() : '';
                    if (!CELL_RE.test(a)) throw fail('cells[' + i + '].cell must be a single cell like "B2"');
                    var v = c.value;
                    var okType = typeof v === 'boolean' || (typeof v === 'number' && isFinite(v)) || (typeof v === 'string' && v.length <= LIMITS.cellText);
                    if (!okType) throw fail('cells[' + i + '].value must be a string (at most ' + LIMITS.cellText + ' characters), a finite number or a boolean');
                    return { cell: a, value: v };
                });
                var sheet = sheetName(input.sheet);
                var ctx = context('cell', 'a spreadsheet');
                return run(ctx, scriptSetCells, { cells: cells, sheet: sheet }).then(function (res) {
                    var body = { sheet: res.sheet, set: res.set };
                    if (res.failed && res.failed.length) body.rejected = res.failed.slice(0, 20);
                    return out(body);
                });
            }
        });

        if (deps.isEmbed) {
            tools.push({
                name: 'save_to_clipboard_share',
                description: 'Ask Clipboard Share to save the current document. The editor sends a save request to the page that embeds it, and that page pulls the file and stores it. Overwrites the stored copy.',
                inputSchema: { type: 'object', properties: {} },
                annotations: { consequentialHint: true },
                execute: function () {
                    var ctx = deps.getContext();
                    if (!ctx || !ctx.ed) throw fail('No document is open in the editor.');
                    if (!deps.requestSave()) throw fail('Could not send the save request.');
                    return out({ requested: true, note: 'Save request sent to Clipboard Share. Completion is confirmed by the host page, not by this tool.' });
                }
            });
        }
        // execute 는 항상 Promise 를 돌려준다 (검증 오류도 거부로 전달)
        return tools.map(function (t) {
            var run0 = t.execute;
            t.execute = function (input, options) { return new Promise(function (resolve) { resolve(run0(input, options)); }); };
            return t;
        });
    }

    // ---------- 실제 페이지 연결 ----------
    function editorKind(win, ext) {
        if (String(ext || '').toLowerCase() === 'pdf') return 'pdf';
        var ed = win && win.Asc && win.Asc.editor;
        if (!ed) return null;
        return ed.editorId === 0 ? 'word' : ed.editorId === 1 ? 'cell' : ed.editorId === 2 ? 'slide' : null;
    }
    function pageDeps(rootObj, isEmbed) {
        return {
            isEmbed: isEmbed,
            getContext: function () {
                try {
                    var fr = rootObj.document.querySelector('iframe[name="frameEditor"]');
                    var win = fr && fr.contentWindow;
                    var ed = win && win.Asc && win.Asc.editor;
                    if (!ed || typeof ed.callCommand !== 'function') return null;
                    return { win: win, ed: ed, kind: editorKind(win, rootObj.__ooDocExt) };
                } catch (e) { return null; }
            },
            requestSave: function () {
                var app = rootObj.OfficeApp;
                return !!(app && typeof app.saveDocument === 'function' && app.saveDocument() !== false);
            }
        };
    }
    // iframe 으로 열렸을 때, 도구를 보여 줄 부모 출처(cbEdit 허용 목록과 같은 규칙)
    function embedParentOrigin(rootObj) {
        var core = rootObj.CbEmbedCore, loc = rootObj.location, cands = [];
        if (!core || !loc) return null;
        try { if (loc.ancestorOrigins && loc.ancestorOrigins[0]) cands.push(loc.ancestorOrigins[0]); } catch (e) {}
        try { if (rootObj.document.referrer) cands.push(new URL(rootObj.document.referrer).origin); } catch (e) {}
        for (var i = 0; i < cands.length; i++) if (core.isAllowedOrigin(cands[i], loc.origin)) return cands[i];
        return null;
    }
    // 한꺼번에 등록한다. 실패해도 조용히 넘어간다.
    function registerAll(modelContext, tools, options) {
        return Promise.all(tools.map(function (t) { return modelContext.registerTool(t, options); })).then(
            function () { return tools.length; },
            function (e) { try { console.debug('[cs-webmcp] registerTool failed', e); } catch (x) {} return 0; });
    }
    function init(rootObj) {
        var mc = rootObj.document && rootObj.document.modelContext;
        if (!mc || typeof mc.registerTool !== 'function') return Promise.resolve(0);
        var isEmbed = false;
        try { isEmbed = new URLSearchParams(rootObj.location.search).get('embed') === 'cs'; } catch (e) {}
        var tools = createTools(pageDeps(rootObj, isEmbed));
        // exposedTo 는 iframe 안일 때만 (새 탭으로 열려 opener 가 있으면 최상위 페이지라 그대로 노출)
        var framed = false;
        try { framed = rootObj.parent && rootObj.parent !== rootObj; } catch (e) { framed = true; }
        var parent = isEmbed && framed ? embedParentOrigin(rootObj) : null;
        return registerAll(mc, tools, parent ? { exposedTo: [parent] } : undefined);
    }

    var api = { createTools: createTools, registerAll: registerAll, init: init, parseRange: parseRange, editorKind: editorKind, LIMITS: LIMITS };
    if (typeof module !== 'undefined' && module.exports) module.exports = api;
    root.CbWebMcp = api;
    if (typeof window !== 'undefined' && window.document) {
        try { init(window); } catch (e) {}
    }
})(typeof window !== 'undefined' ? window : globalThis);
