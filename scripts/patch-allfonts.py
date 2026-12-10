#!/usr/bin/env python3
"""patch-allfonts.py — AllFonts.js 의 별칭 글꼴에 빠진 스타일(기울임·굵게)을 채운다.

원인: ranuts 의 AllFonts.js 는 Calibri 처럼 상용 글꼴 이름을 오픈 라이선스 대체 글꼴(Carlito) 파일에
연결해 두었는데, 별칭 쪽에는 보통체(regular)만 있고 기울임·굵게는 -1(없음)이다.
sdkjs 는 글자를 모양 잡을 때(textshaper.js FlushWord) 글꼴 파일 안의 실제 이름('Carlito')과 요청한
스타일(굵게)로 글꼴을 다시 찾는데, 별칭 쪽만 불러온 문서(Calibri 굵은 제목 등)에서는 Carlito Bold
파일이 아직 없어서 엉뚱한 글리프 번호로 그려진다 (제목 글자가 'XJT «z' 처럼 깨짐, 스타일 갤러리 포함).

고침: 같은 보통체 파일(indexR)을 쓰는 다른 항목이 기울임/굵게 파일을 갖고 있으면 별칭에도 같은 값을 채운다.
항목 형식: ["이름", R, R면, I, I면, B, B면, BI, BI면]

사용법: python3 patch-allfonts.py <AllFonts.js>   (제자리 수정, 바뀐 이름을 출력)
"""
import re
import sys

ROW = re.compile(r'^\[("(?:[^"\\]|\\.)*"),(-?\d+),(-?\d+),(-?\d+),(-?\d+),(-?\d+),(-?\d+),(-?\d+),(-?\d+)\](,?)$', re.M)


def patch(text):
    rows = [(m.group(1), [int(x) for x in m.groups()[1:9]]) for m in ROW.finditer(text)]
    by_regular = {}
    for name, v in rows:
        if v[0] >= 0:
            by_regular.setdefault(v[0], []).append((name, v))
    changed = []

    def fix(m):
        name = m.group(1)
        v = [int(x) for x in m.groups()[1:9]]
        if v[0] < 0:
            return m.group(0)
        nv = v[:]
        for k in (2, 4, 6):  # I, B, BI 의 파일 번호 위치
            if nv[k] < 0:
                for sib_name, sib in by_regular[v[0]]:
                    if sib_name != name and sib[k] >= 0:
                        nv[k], nv[k + 1] = sib[k], sib[k + 1]
                        break
        if nv == v:
            return m.group(0)
        changed.append(name.strip('"'))
        return '[%s,%s]%s' % (name, ','.join(map(str, nv)), m.group(10))

    return ROW.sub(fix, text), changed, len(rows)


if __name__ == '__main__':
    path = sys.argv[1]
    src = open(path, encoding='utf-8').read()
    out, changed, n = patch(src)
    assert n > 100, 'AllFonts.js 항목 형식이 바뀌었다 (%d개)' % n
    assert 'Calibri' in changed, 'Calibri 항목이 바뀌지 않았다 (이미 고쳐졌거나 형식이 달라짐)'
    open(path, 'w', encoding='utf-8').write(out)
    print('  AllFonts.js 별칭 글꼴 스타일 보충: %s' % ', '.join(changed))
