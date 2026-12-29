# -*- coding: utf-8 -*-
# [공개판] 보안 마스킹: 검사 결과 가릴 비밀값이나 개인정보가 없었음.
# API 키와 비밀번호는 코드에 두지 않고, 수집한 자료와 분석 결과도 이 저장소에 넣지 않았다.
"""hwpx 읽기 — 본문 텍스트와 표를 추출한다. 외부 라이브러리 불필요.

  python read_hwpx.py 파일.hwpx           본문 + 표 요약
  python read_hwpx.py 파일.hwpx --csv 폴더  표를 CSV로 역추출

hwpx = zip + XML(OWPML). 표는 Contents/sectionN.xml 안의 <hp:tbl>.
※ 구형 .hwp(바이너리)는 이 방법으로 못 읽는다. 한글 COM으로 열어 변환해야 한다.
"""
import sys, os, io, csv, zipfile
import xml.etree.ElementTree as ET

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
NS = {'hp': 'http://www.hancom.co.kr/hwpml/2011/paragraph'}


def _tag(e):
    return e.tag.split('}')[-1]


def cell_text(tc):
    """한 셀 안의 모든 문단 텍스트를 이어 붙인다."""
    parts = []
    for t in tc.iter():
        if _tag(t) == 't' and t.text:
            parts.append(t.text)
    return ''.join(parts).strip()


def parse_table(tbl):
    """<hp:tbl> → 2차원 리스트. 병합셀은 좌상단에만 값이 들어간다."""
    grid = []
    for tr in tbl:
        if _tag(tr) != 'tr':
            continue
        row = [cell_text(tc) for tc in tr if _tag(tc) == 'tc']
        grid.append(row)
    return grid


def read(path):
    """(본문블록 리스트, 표 리스트) 반환. 본문블록은 (종류, 내용)."""
    z = zipfile.ZipFile(path)
    secs = sorted(n for n in z.namelist()
                  if n.startswith('Contents/section') and n.endswith('.xml'))
    blocks, tables = [], []
    for s in secs:
        root = ET.fromstring(z.read(s))
        # 표 안에 들어 있는 문단은 본문 문단으로 세지 않는다
        inner = set()
        for tb in root.iter():
            if _tag(tb) == 'tbl':
                for e in tb.iter():
                    if _tag(e) == 'p':
                        inner.add(id(e))
        for p in root.iter():
            if _tag(p) != 'p' or id(p) in inner:
                continue
            tbls = [e for e in p.iter() if _tag(e) == 'tbl']
            if tbls:
                for tb in tbls:
                    g = parse_table(tb)
                    tables.append(g)
                    blocks.append(('표', g))
                continue
            txt = ''.join(t.text or '' for t in p.iter() if _tag(t) == 't').strip()
            if txt:
                blocks.append(('문단', txt))
    return blocks, tables


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        return 1
    path = sys.argv[1]
    blocks, tables = read(path)
    print(f'{os.path.basename(path)}  —  문단 {sum(1 for k,_ in blocks if k=="문단")}개 · '
          f'표 {len(tables)}개\n')
    for kind, body in blocks:
        if kind == '문단':
            print(f'  ¶ {body}')
        else:
            print(f'  ▦ {len(body)}행 x {max(len(r) for r in body)}열')
            for r in body[:4]:
                print('     ', ' | '.join(r))
            if len(body) > 4:
                print(f'      … 외 {len(body)-4}행')
            print()

    if '--csv' in sys.argv:
        out = sys.argv[sys.argv.index('--csv') + 1]
        os.makedirs(out, exist_ok=True)
        for i, g in enumerate(tables, 1):
            p = os.path.join(out, f'table{i:02d}.csv')
            with open(p, 'w', encoding='utf-8-sig', newline='') as f:
                csv.writer(f).writerows(g)
            print('CSV 저장:', p)
    return 0


if __name__ == '__main__':
    sys.exit(main())
