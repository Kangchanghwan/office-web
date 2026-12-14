#!/usr/bin/env python3
"""patch-pdf-korean.py — 글꼴을 넣지 않은 한글 PDF(공공요금 고지서 등)가 깨지는 두 원인을 고친다.

1) AllFonts.js g_fonts_selection_bin: 한글 표준 글꼴 이름(HYGoThic-Medium, HYSMyeongJo-Medium, 굴림, 바탕 …)이
   없어 PDF 엔진이 한글이 없는 Open Sans Light 로 대체한다. 굵게 그리기(Tr 2) 줄은 글자별 대체 경로를
   타지 않아 한글이 통째로 사라진다. → 나눔고딕·나눔명조 항목의 다른 이름(names)에 이 이름들을 넣는다.
   글꼴 목록(__fonts_infos)은 건드리지 않아 편집기 글꼴 메뉴에는 새 이름이 생기지 않는다.
2) drawingfile.wasm: 내장 Adobe-Korea1 CID→유니코드 표에서 CID 8094(KSC-EUC-H 의 공백 0x20)가 0 이다.
   엔진은 0 이면 CID 번호를 그대로 유니코드로 써서 U+1F9E 'ᾞ' 를 그린다. → 그 칸을 0x20 으로 바꾼다.
   표 위치는 앞뒤 값(0xffe3, 0, 0x21, 0x22, 0x23 …)으로 찾고, 한 곳에서만 맞을 때만 고친다.

사용법: python3 patch-pdf-korean.py <AllFonts.js> <drawingfile.wasm>   (제자리 수정)
"""
import base64
import re
import struct
import sys

GOTHIC = ['HYGoThic-Medium', 'HYGothic-Medium', 'HYGoThic', 'HYGothic', 'HYGulim-Medium',
          'Gulim', 'GulimChe', 'Dotum', 'DotumChe', 'Malgun Gothic', 'MalgunGothic',
          '굴림', '굴림체', '돋움', '돋움체', '맑은 고딕']
MYEONGJO = ['HYSMyeongJo-Medium', 'HYMyeongJo-Medium', 'HYSMyeongJo', 'HYMyeongJo',
            'Batang', 'BatangChe', 'Gungsuh', 'GungsuhChe', '바탕', '바탕체', '궁서', '궁서체']

def _entries(buf):
    """g_fonts_selection_bin 항목 경계를 읽는다 (core ApplicationFonts.cpp FromBuffer 순서)."""
    def rd(o):
        return struct.unpack_from('<i', buf, o)[0]
    n = rd(0); o = 4; out = []
    for _ in range(n):
        start = o; o += 4                       # record len
        ln = rd(o); name = buf[o + 4:o + 4 + ln].decode('utf-8'); o += 4 + ln
        cnt_off = o; cnt = rd(o); o += 4
        for _ in range(cnt):
            o += 4 + rd(o)
        names_end = o
        o += 4 + rd(o)                          # path
        o += 16                                 # index, italic, bold, fixed
        o += 4 + rd(o)                          # panose
        o += 4 * 6 + 2 * 11                     # ranges, code ranges, metrics
        out.append((start, name, cnt_off, cnt, names_end, o))
    assert o == len(buf), '선택 바이너리 길이가 맞지 않는다 (%d/%d)' % (o, len(buf))
    return out


def patch_allfonts(text):
    m = re.search(r'(window\["g_fonts_selection_bin"\] = ")([A-Za-z0-9+/=]+)(")', text)
    assert m, 'g_fonts_selection_bin 을 찾지 못했다'
    buf = base64.b64decode(m.group(2))
    ents = _entries(buf)
    target = {'NanumGothic': GOTHIC, 'NanumMyeongjo': MYEONGJO}
    have = {e[1] for e in ents}
    out = bytearray(buf[:4]); added = []; prev = 4
    for start, name, cnt_off, cnt, names_end, end in ents:
        rec = bytearray(buf[start:end])
        extra = [n for n in target.get(name, []) if n not in have]
        if extra:
            blob = b''.join(struct.pack('<i', len(x.encode())) + x.encode() for x in extra)
            rel_cnt, rel_end = cnt_off - start, names_end - start
            rec = rec[:rel_end] + blob + rec[rel_end:]
            struct.pack_into('<i', rec, rel_cnt, cnt + len(extra))
            struct.pack_into('<i', rec, 0, struct.unpack_from('<i', rec, 0)[0] + len(blob))
            added.append(name)
        out += rec
    if not added:
        return text, []
    _entries(bytes(out))
    assert set(added) >= {'NanumGothic', 'NanumMyeongjo'}, added
    enc = base64.b64encode(bytes(out)).decode()
    return text[:m.start(2)] + enc + text[m.end(2):], added


def patch_wasm(data):
    before = struct.pack('<5I', 0xff5d, 0xffe3, 0, 0x21, 0x22)
    after = struct.pack('<5I', 0xff5d, 0xffe3, 0x20, 0x21, 0x22)
    if data.count(after) == 1 and data.count(before) == 0:
        return data, False
    assert data.count(before) == 1, 'Korea1 표 위치가 하나로 정해지지 않는다 (%d)' % data.count(before)
    return data.replace(before, after), True


if __name__ == '__main__':
    fa, fw = sys.argv[1], sys.argv[2]
    t, names = patch_allfonts(open(fa, encoding='utf-8').read())
    open(fa, 'w', encoding='utf-8').write(t)
    d, changed = patch_wasm(open(fw, 'rb').read())
    open(fw, 'wb').write(d)
    print('  한글 PDF 글꼴 다른 이름 추가 항목 %d개, Korea1 공백(CID 8094) %s' % (len(names), '고침' if changed else '이미 고쳐짐'))
