# -*- coding: utf-8 -*-
# [공개판] 보안 마스킹: 가리거나 대체한 항목은 개인 폴더 경로.
# API 키와 비밀번호는 코드에 두지 않고, 수집한 자료와 분석 결과도 이 저장소에 넣지 않았다.
"""HWP 3.0 → 텍스트 변환 (한글 COM).

hwp_parser.py 는 olefile 기반이라 HWP 5.x 만 읽는다. 1998~2003년 보도자료는
전부 HWP 3.0(매직 `HWP Document File V3.00`)이라 한 글자도 못 뽑았다.
실측: 1999년 1,258개 중 파싱 성공 3개.

한컴오피스는 구포맷을 그대로 연다. COM 으로 열어 txt 로 저장한다.

  python -X utf8 hwp3_convert.py --sample 20     품질 확인용 표본
  python -X utf8 hwp3_convert.py                 전량 (이어하기 지원)

주의
  · 한글이 실제로 실행된다. 변환 중 다른 한글 작업을 하면 충돌한다.
  · 이미 txt 가 있으면 건너뛴다. 중단해도 다시 돌리면 이어진다.
  · 파일 하나가 한글을 멈춰 세우는 경우가 있어, 일정 건수마다 재시작한다.
"""
from __future__ import annotations

import argparse
import random
import sys
import time
from pathlib import Path

SRC = Path("data/press_raw")
DST = Path("data/press_text")
LOG = Path.home() / "Downloads" / "hwp3_convert_log.txt"
YEARS = range(1998, 2005)          # 2004 는 HWP3·HWP5 가 섞여 있다
RESTART_EVERY = 300                # 한글을 주기적으로 다시 띄운다 (누수·멈춤 방지)


def say(msg: str):
    line = f"[{time.strftime('%H:%M:%S')}] {msg}"
    print(line, flush=True)
    with open(LOG, "a", encoding="utf-8") as f:
        f.write(line + "\n")


def is_hwp3(p: Path) -> bool:
    try:
        with open(p, "rb") as f:
            return f.read(17) == b"HWP Document File"
    except Exception:
        return False


def targets() -> list[Path]:
    out = []
    for y in YEARS:
        for ag in ("금융위", "금감원"):
            d = SRC / ag / str(y)
            if not d.exists():
                continue
            for p in sorted(d.glob("*.hwp")):
                if is_hwp3(p):
                    out.append(p)
    return out


def txt_path(p: Path) -> Path:
    return DST / p.parent.parent.name / p.parent.name / (p.stem + ".txt")


def new_hwp():
    import win32com.client as win32
    h = win32.gencache.EnsureDispatch("HWPFrame.HwpObject")
    try:
        # 보안 모듈 미등록이면 저장에서 대화상자가 떠 스크립트가 멈춘다.
        h.RegisterModule("FilePathCheckDLL", "FilePathCheckerModule")
    except Exception as e:
        say(f"  ⚠ RegisterModule 실패 ({type(e).__name__}) — 대화상자 위험")
    try:
        h.XHwpWindows.Item(0).Visible = False
    except Exception:
        pass
    return h


def quit_hwp(h):
    try:
        h.Clear(1)          # 저장 묻지 않고 문서 비우기
    except Exception:
        pass
    try:
        h.Quit()
    except Exception:
        pass


def convert(files: list[Path]) -> tuple[int, int]:
    ok = fail = 0
    h = new_hwp()
    t0 = time.time()
    for i, p in enumerate(files, 1):
        out = txt_path(p)
        out.parent.mkdir(parents=True, exist_ok=True)
        try:
            # 포맷을 "HWP" 로 지정하면 3.0 을 거부한다. 빈 문자열(자동 판별)이어야
            # 열린다. 실측: fmt="HWP" → False, fmt="" → True.
            if not h.Open(str(p), "", ""):
                raise RuntimeError("Open 실패")
            # SaveAs 대신 GetTextFile — 디스크 왕복이 없고 대화상자 여지도 없다.
            txt = h.GetTextFile("TEXT", "")
            h.Clear(1)
            if not txt or len(txt.strip()) < 10:
                raise RuntimeError(f"본문 {len(txt.strip()) if txt else 0}자")
            out.write_text(txt, encoding="utf-8")
            ok += 1
        except Exception as e:
            fail += 1
            say(f"  ✗ {p.name[:60]} — {type(e).__name__}: {str(e)[:60]}")
            quit_hwp(h)
            h = new_hwp()
        if i % 100 == 0:
            el = time.time() - t0
            say(f"  {i:,}/{len(files):,} · 성공 {ok:,} 실패 {fail} · "
                f"{el/i:.2f}초/건 · 남은 {(len(files)-i)*el/i/60:.0f}분")
        if i % RESTART_EVERY == 0:
            quit_hwp(h)
            h = new_hwp()
    quit_hwp(h)
    return ok, fail


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--sample", type=int, default=0,
                    help="무작위 N건만 변환 (품질 확인용)")
    ap.add_argument("--force", action="store_true",
                    help="이미 txt 가 있어도 다시 변환")
    a = ap.parse_args()

    all_files = targets()
    say(f"HWP3 대상 {len(all_files):,}개")
    todo = all_files if a.force else [p for p in all_files
                                      if not txt_path(p).exists()]
    say(f"변환할 것 {len(todo):,}개 (이미 있음 {len(all_files)-len(todo):,})")

    if a.sample:
        random.seed(0)
        todo = random.sample(todo, min(a.sample, len(todo)))
        say(f"표본 {len(todo)}건만 변환한다")

    if not todo:
        say("변환할 파일 없음")
        return 0

    t0 = time.time()
    ok, fail = convert(todo)
    dt = time.time() - t0
    say(f"완료 · 성공 {ok:,} · 실패 {fail} · {dt/60:.1f}분 "
        f"({dt/max(1,len(todo)):.2f}초/건)")
    if a.sample and ok:
        sizes = [txt_path(p).stat().st_size for p in todo
                 if txt_path(p).exists()]
        say(f"산출 텍스트 평균 {sum(sizes)/len(sizes):,.0f}바이트 · "
            f"최소 {min(sizes):,} · 최대 {max(sizes):,}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
