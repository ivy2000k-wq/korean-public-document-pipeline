# -*- coding: utf-8 -*-
# [공개판] 보안 마스킹: 검사 결과 가릴 비밀값이나 개인정보가 없었음.
# API 키와 비밀번호는 코드에 두지 않고, 수집한 자료와 분석 결과도 이 저장소에 넣지 않았다.
"""CSV 폴더 → 한글 문서(.hwpx) 표 일괄 삽입

  python csv_to_hwpx.py [csv폴더] [출력파일] [--show]

동작
  csv 폴더의 파일을 이름순으로 순회하며
  캡션 문단 → 표 생성 → 셀 채우기 → 빈 문단  을 반복하고 hwpx로 저장한다.
  파일명 규약: {표ID}__{캡션}.csv
"""
import os, sys, csv, glob, io, time

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
import win32com.client as win32

HERE = os.path.dirname(os.path.abspath(__file__))
CSVDIR = sys.argv[1] if len(sys.argv) > 1 else os.path.join(HERE, 'csv')
OUTPUT = sys.argv[2] if len(sys.argv) > 2 else os.path.join(HERE, '표_모음.hwpx')
SHOW = '--show' in sys.argv

TABLE_WIDTH_MM = 148.0          # 본문 폭. A4 기준 좌우 여백 제외
CAPTION_STYLE = '바탕글'         # 나중에 일괄 변경할 때 여기만 고침
HEADER_BOLD = True              # 머리행 굵게
HEADER_SHADE = (238, 238, 238)  # 머리행 음영 RGB. None이면 음영 없음


# ── 헬퍼 ──────────────────────────────────────────────────────────
def put_text(hwp, s):
    """현재 위치에 문자열 입력"""
    act = hwp.CreateAction('InsertText')
    p = act.CreateSet()
    act.GetDefault(p)
    p.SetItem('Text', str(s))
    act.Execute(p)


def make_table(hwp, nrow, ncol):
    """문단 너비에 맞춘 표 생성. 생성 후 커서는 첫 셀."""
    pset = hwp.HParameterSet.HTableCreation
    hwp.HAction.GetDefault('TableCreate', pset.HSet)
    pset.Rows = nrow
    pset.Cols = ncol
    pset.WidthType = 2          # 2 = 문단 너비에 맞춤
    pset.HeightType = 0         # 0 = 자동
    pset.WidthValue = hwp.MiliToHwpUnit(TABLE_WIDTH_MM)
    pset.HeightValue = hwp.MiliToHwpUnit(10.0)
    pset.CreateItemArray('ColWidth', ncol)
    for i in range(ncol):
        pset.ColWidth.SetItem(i, hwp.MiliToHwpUnit(TABLE_WIDTH_MM / ncol))
    try:
        pset.TableProperties.TreatAsChar = 0   # 글자처럼 취급 해제
    except Exception:
        pass
    hwp.HAction.Execute('TableCreate', pset.HSet)


def fill_table(hwp, grid):
    """행 우선으로 셀을 채운다. 커서가 첫 셀에 있다고 가정."""
    n = 0
    total = sum(len(r) for r in grid)
    for row in grid:
        for cell in row:
            if cell not in ('', None):
                put_text(hwp, cell)
            n += 1
            if n < total:
                hwp.Run('TableRightCell')


def style_header(hwp, ncol):
    """머리행(첫 행)에 굵게 + 옅은 음영. 커서는 표 안 어디든."""
    hwp.Run('TableColBegin')        # 첫 행 첫 칸
    hwp.Run('TableCellBlock')       # 셀 블록 시작
    for _ in range(ncol - 1):       # 오른쪽 끝까지 블록 확장
        hwp.Run('TableRightCell')

    if HEADER_BOLD:
        try:
            cs = hwp.HParameterSet.HCharShape
            hwp.HAction.GetDefault('CharShape', cs.HSet)
            cs.Bold = 1
            hwp.HAction.Execute('CharShape', cs.HSet)
        except Exception as e:
            print('    굵게 실패:', e)

    if HEADER_SHADE:
        try:
            r, g, b = HEADER_SHADE
            cf = hwp.HParameterSet.HCellBorderFill
            hwp.HAction.GetDefault('CellFill', cf.HSet)
            cf.FillAttr.type = hwp.BrushType('NullBrush|WinBrush')
            cf.FillAttr.WindowsBrush = 1
            cf.FillAttr.WinBrushFaceColor = hwp.RGBColor(r, g, b)
            cf.FillAttr.WinBrushHatchColor = hwp.RGBColor(0, 0, 0)
            cf.FillAttr.WinBrushFaceStyle = -1
            hwp.HAction.Execute('CellFill', cf.HSet)
        except Exception as e:
            print('    음영 실패:', e)

    hwp.Run('Cancel')


def read_csv(path):
    with open(path, encoding='utf-8-sig', newline='') as f:
        return [r for r in csv.reader(f) if any(c.strip() for c in r)]


# ── 본체 ──────────────────────────────────────────────────────────
def main():
    files = sorted(glob.glob(os.path.join(CSVDIR, '*.csv')))
    if not files:
        print('CSV 없음:', CSVDIR)
        return 1
    print(f'CSV {len(files)}개 발견')

    hwp = win32.gencache.EnsureDispatch('HWPFrame.HwpObject')
    # 보안 모듈. 미등록이면 파일 저장 시 대화상자가 뜬다.
    try:
        hwp.RegisterModule('FilePathCheckDLL', 'FilePathCheckerModule')
    except Exception as e:
        print('  보안모듈 등록 실패(무시 가능):', e)

    try:
        hwp.XHwpWindows.Item(0).Visible = bool(SHOW)
    except Exception:
        pass

    hwp.Run('FileNew')

    for i, path in enumerate(files, 1):
        base = os.path.splitext(os.path.basename(path))[0]
        tid, _, caption = base.partition('__')
        grid = read_csv(path)
        nrow, ncol = len(grid), max(len(r) for r in grid)
        grid = [r + [''] * (ncol - len(r)) for r in grid]
        print(f'  [{i}/{len(files)}] {tid} {nrow}x{ncol}  {caption}')

        hwp.Run('MoveDocEnd')
        put_text(hwp, f'<{tid}> {caption}')
        hwp.Run('BreakPara')

        make_table(hwp, nrow, ncol)
        fill_table(hwp, grid)
        style_header(hwp, ncol)

        hwp.Run('Cancel')
        hwp.Run('CloseEx')          # 표 밖으로
        hwp.Run('MoveDocEnd')
        hwp.Run('BreakPara')

    ok = hwp.SaveAs(OUTPUT, 'HWPX', '')
    print('저장:', OUTPUT, '| 결과:', ok)
    if not SHOW:
        hwp.Quit()
    return 0


if __name__ == '__main__':
    t = time.time()
    rc = main()
    print(f'({time.time()-t:.1f}초)')
    sys.exit(rc)
