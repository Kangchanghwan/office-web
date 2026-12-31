# 원본(wasmtools/office-web 80b7e9e)에서 바꾼 곳

| 파일 | 바꾼 내용 | 이유 |
|---|---|---|
| `.github/workflows/build.yaml` | 삭제 | 원본 이미지 빌드가 포크에서 돌지 않게 |
| `web/app.js` | x2t.wasm.gz 를 받아 브라우저에서 풀기 | 10.0 x2t(약 70MB)가 파일당 25MiB 한도를 넘음 |
| `web/app.js` | 내려받기 형식에 XLS(258) 추가 | 10.0 에서 XLS 저장 가능 |
| `web/app.js` | PDF 저장 글꼴에 Liberation Sans 추가 | 입력 글꼴(Arial)이 없으면 x2t 10.0 이 영문 글리프를 두 칸씩 밀어 씀 |
| `web/app.js` | BUILD_VERSION 10.0.0-cs1, 제목 한국어 | 캐시 갱신, 한국어 화면 |
| `web/app.js` | 옛날 형식(doc 등) 열기 실패 시 OOXML 을 거쳐 다시 변환 | x2t 10.0 에서 doc → bin 이 ret=88 로 실패, doc → docx 는 성공 |
| `web/app.js` | 맞춤법 검사 기본 끔 | 사전 파일을 싣지 않아 모든 단어에 빨간 줄이 생김 |
| `web/sw.js` (새 파일) | 캐시를 지우고 스스로 등록 해제하는 서비스 워커 | 예전 편집기가 등록한 /sw.js 가 남은 브라우저가 옛 화면을 보지 않게 |
| `web/index.html` | 한국어 문구, AGPL·소스·상표·글꼴 라이선스 안내, 한글 편집기 링크 | |
| `web/vendor/web-apps/apps/spreadsheeteditor/main/offline-shim.js` | XLS(258) 허용 | 위와 같음 |
| `web/app.js` | `?embed=cs` 모드와 cbEdit v1 창구(open/export/markSaved/state/setTheme, ready/chrome/dirty/saveRequest/error). 저장·내려받기·자동저장·홈 화면은 embed 에서 끔 | Clipboard Share 가 iframe 으로 쓰기 위함 |
| `web/cs-embed-core.js` (새 파일) | 출처 허용 목록, 메서드 분기, 형식 규칙(순수 로직) | 단위 시험(`cs/test/`) |
| `web/index.html` | cs-embed-core.js 로드, embed 일 때 홈·제목줄 숨김 | |
| `cs/build/_headers` | frame-ancestors 에 vercel.app, localhost, 127.0.0.1 추가 | cbEdit 규약의 부모 허용 목록 |
| `cs/test/`, `cs/gate/embed.mjs`, `.github/workflows/cs-deploy.yml` | cbEdit 단위 시험과 embed 게이트 | |
| `web/app.js` | BUILD_VERSION 10.0.0-cs2-embed | 캐시 갱신 |

vendor(web-apps, sdkjs, fonts)는 저장소에 있는 9.4 판을 쓰지 않고 `cs/build/build.sh` 가 매번 새로 만든다.

빌드 때 vendor 에 거는 패치(`cs/build/build.sh`): api.js 버전 경로, 편집기 4종 시작 HTML 에 offline-shim 로드, common/main/lib 의 빠진 RequireJS 의존성(Window/BaseView) 보충, sdkjs 공백·구문 줄이기.
| `web/app.js`, `web/cs-embed-core.js` | `?lang=` 로 편집기 화면 언어 지정(없으면 브라우저 언어). 값 정리는 `normalizeEditorLang`(단위 시험 있음), BUILD_VERSION 10.0.0-cs3-lang | Clipboard Share 의 사이트 언어를 편집기에 반영 |
| `scripts/patch-allfonts.py`, `cs/build/build.sh`, `cs/test/allfonts-patch.test.cjs` | 빌드 때 AllFonts.js 의 Calibri(·Andale Mono·Comic Sans MS) 항목에 같은 보통체 파일을 쓰는 Carlito 등의 굵게·기울임 파일을 연결 | ranuts AllFonts.js 의 별칭 항목은 보통체만 있어서, 굵은 Calibri 제목(스타일 갤러리 포함)이 sdkjs 글자 모양 잡기(textshaper.js 가 글꼴 파일 안 이름 'Carlito' + 굵게로 다시 찾음)에서 안 불러온 Carlito Bold 로 그려져 깨져 보임 |
| `scripts/patch-pdf-korean.py`, `cs/build/build.sh` | AllFonts 글꼴 선택표에서 나눔고딕·나눔명조에 HYGoThic-Medium·HYSMyeongJo-Medium·굴림·바탕 등 다른 이름 추가, drawingfile.wasm 내장 Adobe-Korea1 표의 CID 8094 를 0 → 0x20 | 글꼴을 넣지 않은 한글 PDF(공공요금 고지서): 한글 없는 Open Sans Light 로 대체돼 굵게(Tr 2) 줄 한글이 사라지고, 공백이 'ᾞ'(U+1F9E)로 그려짐 |
| `web/app.js` | BUILD_VERSION 10.0.0-cs5-pdfko | 캐시 갱신 |
| `web/cs-webmcp.js` (새 파일), `web/index.html`·`docx.html`·`xlsx.html`·`pptx.html`·`pdf.html`, `cs/test/webmcp.test.cjs`, `.github/workflows/cs-deploy.yml` | WebMCP 도구 5~6개(`read_document_text`, `find_replace_text`, `insert_paragraph`, `read_range`, `set_cells`, embed 일 때만 `save_to_clipboard_share`)를 최상위 문서에서 `document.modelContext.registerTool` 로 등록. 같은 출처 editor iframe 의 `Asc.editor.callCommand(fn, recalc, cb)`(ONLYOFFICE 매크로 실행과 같은 공개 함수, 문서 빌더 `Api` 사용)로 문서를 읽고 고친다. `<meta http-equiv="origin-trial">` 은 WebMCP origin trial 토큰(clipboardapp.org 하위 전체, 2027-03-30 만료). 지원하지 않는 브라우저에서는 아무 일도 하지 않는다. 엔진(sdkjs, x2t)은 건드리지 않는다 | AI 에이전트가 화면 클릭 없이 함수 호출로 문서를 편집하게 함. embed 로 열릴 때 부모(Clipboard Share) 쪽 iframe 에 `allow="tools"` 가 있어야 하고, 도구는 허용 목록 안의 부모 출처에만 `exposedTo` 로 노출 |
| `web/cs-phone-mode.js` (새 파일), `web/app.js`(createEditor 의 DocsAPI 설정을 `csPhoneConfig()` 로 감싸는 몇 줄, BUILD_VERSION 10.0.0-cs6-phone), `web/index.html`·`docx.html`·`xlsx.html`·`pptx.html`·`pdf.html`(script 태그), `cs/test/phone-mode.test.cjs`, `cs/gate/phone.mjs`, `.github/workflows/cs-deploy.yml` | 휴대폰 텍스트 모드 `?device=phone`(embed 와 무관). 편집기는 계속 `type: 'desktop'`(오픈소스판 mobile 화면은 편집이 빠져 있음) + 공식 `customization.layout`/`hideRulers`/`compactHeader`/`plugins` 등으로 도구줄·왼쪽/오른쪽 메뉴·눈금자·플러그인·댓글·채팅·검토·상태줄(스프레드시트 제외)을 숨기고 문서 영역이 화면을 채움. 같은 출처 editor iframe 에 추가로: 컨텍스트 메뉴(길게 누르기 포함)는 잘라내기·복사·붙여넣기만 남기고 숨김(`showPopupMenu` 뒤에 메뉴 항목을 아이콘 클래스로 걸러냄), 붙여넣기는 `asc_PasteData` 를 글자 형식으로 바꿔 서식 없이, 서식 단축키(Ctrl/Cmd+B/I/U 등)는 keydown 에서 무시, 프레젠테이션 썸네일은 `asc_SetThumbnailsPosition(bottom)`, pdf 는 보기 + 양식 입력(`mode=view`) + `zoomFitToWidth()`. sdkjs/x2t 는 고치지 않음. device=phone 이 없으면 설정을 그대로 통과 | 휴대폰에서 글자만 고치게 함. 공식 권한에 "글자만"이 없어서 같은 출처 iframe 의 공개 함수와 UI 걸러내기로 가능한 만큼 막음 (못 막는 것은 PR 본문 limits) |
| `web/app.js`(embedHost·embedRequestSave·embedNotice, embedInit 메시지 검사), `web/cs-embed-core.js`(noticeText), `web/cs-webmcp.js`(exposedTo 는 iframe 일 때만), `cs/test/webmcp.test.cjs` | 새 탭 편집: iframe 이 아니면 살아 있는 `window.opener` 를 부모로 쓴다(출처 검사는 같고, 첫 요청 출처에 묶기 추가). 새 탭일 때만 saveRequest 에 id 를 붙이고 4초 안에 응답(saveRequestResult 또는 요청)이 없거나 opener 가 닫혔으면 알림 띠 + 내려받기. 부모의 notice 이벤트(저장 결과)를 알림 띠로 표시. BUILD_VERSION 10.0.0-cs6-newtab | Chrome 159 는 다른 출처 iframe 에 WebMCP(document.modelContext)를 열지 않아 Clipboard Share 가 "수정"을 새 탭으로 연다 |
| `web/app.js` | BUILD_VERSION 10.0.0-cs7-newtab-phone (새 탭 편집 + 휴대폰 텍스트 모드를 함께 배포) | 캐시 갱신 |
| `web/*.html`, `cs/build/_headers` | 앞단 스크립트(app.js·store.js·cs-*.js) 주소에 `?v=cs7`, 그 파일들은 `Cache-Control: no-cache` | 이름에 해시가 없어 브라우저가 옛 app.js 를 최대 4시간 쥐고 있었다. 새 탭 편집 배포 직후 옛 app.js(cs5)가 떠 Clipboard Share 와 연결되지 않음(2026-12-16 운영 확인) |
| `web/app.js` | 새 탭 ready 대상: referrer 가 자기 출처면 쓰지 않는다(새로고침 뒤 referrer 가 자기 주소가 됨). BUILD_VERSION 10.0.0-cs8-newtab-phone, html `?v=cs8` | 버전 갱신 reload 뒤 ready 가 opener 에 닿지 않아 "편집기를 열지 못했습니다"(2026-12-16 운영) |
| `cs/build/build.sh`, `cs/build/_headers` | 배포 때 out/*.html 의 앞단 스크립트 주소(`store.js`·`app.js`·`cs-*.js`)에 `?v=<커밋 해시 10자>` 를 자동으로 붙인다(새 스크립트도 자동). 효과가 없던 no-cache 헤더 규칙은 뺌 | 운영(Cloudflare)은 해시 없는 .js 를 max-age=14400 으로 내보내 브라우저가 옛 app.js 를 썼다. 손으로 ?v 를 올리지 않아도 배포마다 새 주소가 된다 |
| `web/app.js` | x2t.wasm 의 Cache API 키를 `x2t.wasm#v버전` 에서 `x2t.wasm?v=버전` 으로 바꿈(Cache API 는 일치를 볼 때 `#` 조각을 버려서 버전이 바뀌어도 옛 wasm 이 계속 쓰였다. 운영에서 cs5 wasm 이 남아 export pdf 가 `func is not a function` 이던 원인). BUILD_VERSION 10.0.0-cs10-cachekey, x2tRenderBinToPdf 에 함수 없음 가드 | 이미 옛 wasm 을 캐시한 브라우저도 새 x2t 를 받게 함 |
| `web/cs-xlsx-fix.js` (새 파일), `web/app.js`(openFile), `web/*.html`, `cs/test/xlsx-fix.test.cjs` | xlsx/xlsm 을 x2t 에 넣기 전에, `<v>` 없는 내용 칸(인라인 문자열·계산값 없는 수식) 바로 뒤의 빈 칸에 `<v></v>` 를 넣음 | x2t 의 `CRow::compressCell`(SheetData.cpp)이 그 빈 칸을 앞 칸의 반복으로 합쳐 '총합'이 세 번 찍힘(화면·PDF·저장). 상류가 고치면 없앤다 |
| `web/app.js`(embedRenderPdf), `web/cs-embed-core.js`(fontsLoading), `cs/test/embed-core.test.cjs` | 문서를 연 직후 PDF 로 내보낼 때, 글꼴이 다 올 때까지 기다린 뒤 만들고 실패하면 최대 30초까지 다시 해 본다 | 편집기를 처음 쓰는 브라우저에서 xlsx·pptx 의 첫 PDF 변환이 `m_pFaceInfo`·`setPrintOptionsJson` null 오류로 실패했다. 글꼴을 받는 중에 만들면 빈 글꼴이 기억돼 그 뒤로도 계속 실패한다 |
