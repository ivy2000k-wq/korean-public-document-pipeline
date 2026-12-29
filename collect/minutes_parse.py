# -*- coding: utf-8 -*-
# [공개판] 보안 마스킹: 가리거나 대체한 항목은 개인 폴더 경로.
# API 키와 비밀번호는 코드에 두지 않고, 수집한 자료와 분석 결과도 이 저장소에 넣지 않았다.
"""
의사록 파싱 — 본문에서 회의 날짜·회차를 뽑는다
==============================================
설계 근거: `의사록_수집계획_260825.md` §2 손볼 것 ⑤

게시글 등록일은 회의 날짜가 아니다. 게시글 하나에 연도별 회의가 누적되므로
2013년 회의가 2008년 게시글에 들어 있다. 날짜는 본문 첫머리에서 뽑아야 한다.

  「제1차 임시 금융위원회 의사록 (2010. 8. 9.)」   ← 괄호 있음
  「제1차 임시 금융위원회 의사록 2012. 1. 13.」    ← 괄호 없음
  「1. 일 시 : 2008년 3월 21일(금) 14:00~14:10」   ← 본문 항목

셋을 다 훑어 가장 먼저 잡히는 것을 쓴다.

산출
  _out/의사록_원장.csv       파일별 회의 날짜·회차·구분·글자수
  _out/의사록_텍스트/*.txt   추출 텍스트
"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
from datetime import date
from pathlib import Path

ROOT = Path("data/minutes")
DOCS = ROOT / "문서"
OUT = ROOT / "_out"
TXT = OUT / "의사록_텍스트"

# 「(2010. 8. 9.)」 · 「2012. 1. 13.」 · 「2008년 3월 21일」
_D1 = re.compile(r"\(?\s*(\d{4})\s*[.\-]\s*(\d{1,2})\s*[.\-]\s*(\d{1,2})\s*\.?\s*\)?")
_D2 = re.compile(r"(\d{4})\s*년\s*(\d{1,2})\s*월\s*(\d{1,2})\s*일")
# 「제14차」 · 「제1차 임시」
_ORD = re.compile(r"제\s*(\d{1,3})\s*차")
_TEMP = re.compile(r"임\s*시")


class Hangul:
    """한글 COM 인스턴스를 재사용한다.

    파일마다 띄우고 닫으면 건당 1~2초가 붙고, 그 왕복에서 COM 이 자주 멈춘다.
    하나를 열어 두고 일정 건수마다 재시작하는 편이 빠르고 안정적이다
    (hwp3_convert.py 에서 검증된 방식).
    """

    RESTART_EVERY = 300

    def __init__(self):
        self.h = None
        self.n = 0

    def _new(self):
        import win32com.client as w
        h = w.gencache.EnsureDispatch("HWPFrame.HwpObject")
        try:
            h.RegisterModule("FilePathCheckDLL", "FilePathCheckerModule")
        except Exception:
            pass
        try:
            h.XHwpWindows.Item(0).Visible = False
        except Exception:
            pass
        return h

    def read(self, p: Path) -> str:
        if self.h is None:
            self.h = self._new()
        try:
            if not self.h.Open(str(p), "", ""):
                raise RuntimeError("Open 실패")
            t = self.h.GetTextFile("TEXT", "") or ""
            self.h.Clear(1)
        except Exception:
            self.close()
            self.h = self._new()
            return ""
        self.n += 1
        if self.n % self.RESTART_EVERY == 0:
            self.close()
            self.h = self._new()
        return t

    def close(self):
        try:
            if self.h is not None:
                self.h.Clear(1)
                self.h.Quit()
        except Exception:
            pass
        self.h = None


_HWP = Hangul()


def extract_text(p: Path) -> str:
    if p.suffix.lower() in (".hwp", ".hwpx"):
        return _HWP.read(p)
    if p.suffix.lower() == ".pdf":
        import pdfplumber
        try:
            with pdfplumber.open(p) as pdf:
                return "\n".join((pg.extract_text() or "") for pg in pdf.pages)
        except Exception:
            return ""
    return ""


def parse_head(text: str, fallback_year: int | None) -> dict:
    """앞부분에서 회의 날짜·회차·정례/임시를 찾는다."""
    head = " ".join(text[:600].split())
    out = {"회의일": "", "회차": "", "구분": "", "날짜출처": ""}

    m = _ORD.search(head)
    if m:
        out["회차"] = int(m.group(1))
    out["구분"] = "임시" if _TEMP.search(head[:120]) else "정례"

    for rx, tag in ((_D2, "본문(년월일)"), (_D1, "본문(점표기)")):
        for mm in rx.finditer(head):
            y, mo, d = (int(x) for x in mm.groups())
            if 2008 <= y <= date.today().year and 1 <= mo <= 12 and 1 <= d <= 31:
                out["회의일"] = f"{y:04d}-{mo:02d}-{d:02d}"
                out["날짜출처"] = tag
                return out
    if fallback_year:
        out["날짜출처"] = "미검출"
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--limit", type=int, default=0)
    ap.add_argument("--kind", default="의사록")
    a = ap.parse_args()

    OUT.mkdir(exist_ok=True)
    TXT.mkdir(exist_ok=True)
    files = [p for p in sorted(DOCS.iterdir())
             if p.is_file() and f"_{a.kind}_" in p.name]
    if a.limit:
        files = files[:a.limit]
    print(f"대상 {len(files):,}건 ({a.kind})")

    rows, fail = [], 0
    for i, p in enumerate(files, 1):
        parts = p.name.split("_")
        no, reg = parts[0], parts[1]
        try:
            t = extract_text(p)
        except Exception as e:
            t = ""
            print(f"  ✗ {p.name[:56]} — {type(e).__name__}: {e}")
        if not t.strip():
            fail += 1
        else:
            (TXT / (p.stem + ".txt")).write_text(t, encoding="utf-8")
        info = parse_head(t, int(reg[:4]) if reg[:4].isdigit() else None)
        rows.append({"게시글번호": no, "등록일": reg, "파일명": p.name,
                     "확장자": p.suffix.lower()[1:], "글자수": len(t),
                     **info})
        if i % 100 == 0:
            print(f"  {i:,}/{len(files):,} · 날짜 검출 "
                  f"{sum(1 for r in rows if r['회의일']):,}")

    with io.open(OUT / "의사록_원장.csv", "w", encoding="utf-8-sig",
                 newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        w.writeheader()
        w.writerows(rows)

    _HWP.close()
    got = sum(1 for r in rows if r["회의일"])
    print(f"\n완료 · 텍스트 실패 {fail} · 회의일 검출 {got:,}/{len(rows):,} "
          f"({got/len(rows)*100:.1f}%)")
    print(f"산출: {OUT/'의사록_원장.csv'}")


if __name__ == "__main__":
    sys.exit(main())
