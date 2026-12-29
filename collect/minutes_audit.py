# -*- coding: utf-8 -*-
# [공개판] 보안 마스킹: 가리거나 대체한 항목은 개인 폴더 경로.
# API 키와 비밀번호는 코드에 두지 않고, 수집한 자료와 분석 결과도 이 저장소에 넣지 않았다.
"""
회의·의결정보 게시판 전수 감사 — 무엇이 빠졌나
==============================================
설계 근거: `의사록_수집계획_260825.md`

수집은 `srchText=의사록` 검색 결과 521건으로 했다. 그런데 검색 없이 게시판을
훑으면 1,434건이 나온다. 제목에 「의사록」이 없는 게시글이 절반가량이다.

  「2026년도 제14차 금융위원회 회의결과」   ← 회의결과 (의결 요약)
  「2026년도 제1차 금융위 서면회의 결과」   ← 서면회의
  「2026년도 제12차 금융위원회 의사록…」    ← 의사록 (발언 전문)

이 스크립트는 판단하지 않는다. 전수 목록을 받아 **분류하고 대조표를 만든다.**
무엇을 더 받을지는 그 표를 보고 정한다.

산출
  _out/게시판_전수.csv     번호·날짜·제목·유형·연도·회차·서면여부
  _out/회차_대조.csv       연도×회차 격자 — 어떤 문서가 있고 없는지
"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import time
from pathlib import Path

import requests
from bs4 import BeautifulSoup

ROOT = Path("data/minutes")
OUT = ROOT / "_out"
ALL = ("https://www.fsc.go.kr/no020101?curPage={p}"
       "&srchCtgry=&srchKey=&srchText=&srchBeginDt=&srchEndDt=")
BASE = "https://www.fsc.go.kr/no020101"
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36")

_ORD = re.compile(r"제\s*(\d{1,3})\s*차")
_YEAR = re.compile(r"(\d{4})\s*년(?:도)?")


def kind_of(title: str) -> str:
    t = re.sub(r"\s+", "", title)
    if "의사록" in t:
        return "의사록"
    if "회의결과" in t or "회의결과" in t:
        return "회의결과"
    if "의결서" in t or "안건" in t:
        return "안건·의결서"
    return "기타"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pages", type=int, default=150)
    ap.add_argument("--delay", type=float, default=0.5)
    a = ap.parse_args()
    OUT.mkdir(parents=True, exist_ok=True)

    s = requests.Session()
    s.headers.update({"User-Agent": UA, "Accept-Language": "ko-KR,ko;q=0.9"})

    rows, empty = [], 0
    for p in range(1, a.pages + 1):
        try:
            r = s.get(ALL.format(p=p), timeout=45, headers={"Referer": BASE})
        except Exception as e:
            print(f"  p{p} 실패 {e}")
            continue
        time.sleep(a.delay)
        so = BeautifulSoup(r.text, "html.parser")
        lis = [li for li in so.find_all("li")
               if li.find("a", href=re.compile(r"/no020101/\d+"))]
        if not lis:
            empty += 1
            if empty >= 3:
                print(f"  p{p} 빈 목록 3회 — 끝")
                break
            continue
        empty = 0
        for li in lis:
            aa = li.find("a", href=re.compile(r"/no020101/\d+"))
            pid = re.search(r"/no020101/(\d+)", aa["href"]).group(1)
            cnt = li.select_one("div.count")
            m = re.search(r"\d{4}-\d{2}-\d{2}", li.get_text(" ", strip=True))
            title = (aa.get("title") or aa.get_text(strip=True)).strip()
            mo, my = _ORD.search(title), _YEAR.search(title)
            reg = m.group() if m else ""
            rows.append({
                "번호": cnt.get_text(strip=True) if cnt else pid,
                "게시글ID": pid, "등록일": reg, "제목": title,
                "유형": kind_of(title),
                "연도": my.group(1) if my else (reg[:4] if reg else ""),
                "회차": mo.group(1) if mo else "",
                "임시": "Y" if "임시" in title else "",
                "서면": "Y" if "서면" in title else "",
            })
        if p % 20 == 0:
            print(f"  p{p} · 누적 {len(rows):,}건")

    with io.open(OUT / "게시판_전수.csv", "w", encoding="utf-8-sig",
                 newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        w.writeheader()
        w.writerows(rows)
    print(f"\n전수 {len(rows):,}건 → {OUT/'게시판_전수.csv'}")

    import collections
    print("\n[유형]")
    for k, v in collections.Counter(r["유형"] for r in rows).most_common():
        print(f"  {k:<12} {v:>6,}")
    print("[서면회의]", sum(1 for r in rows if r["서면"] == "Y"))
    print("[임시회의]", sum(1 for r in rows if r["임시"] == "Y"))

    # 연도 × 회차 격자 — 같은 회차에 어떤 문서가 있나
    grid: dict[tuple, set] = {}
    for r in rows:
        if not r["연도"] or not r["회차"]:
            continue
        key = (r["연도"], int(r["회차"]), "임시" if r["임시"] else
               ("서면" if r["서면"] else "정례"))
        grid.setdefault(key, set()).add(r["유형"])
    with io.open(OUT / "회차_대조.csv", "w", encoding="utf-8-sig",
                 newline="") as f:
        w = csv.writer(f)
        w.writerow(["연도", "회차", "구분", "의사록", "회의결과", "문서수"])
        for (y, n, g), kinds in sorted(grid.items()):
            w.writerow([y, n, g, "Y" if "의사록" in kinds else "",
                        "Y" if "회의결과" in kinds else "", len(kinds)])
    only_result = [(y, n, g) for (y, n, g), k in grid.items()
                   if "회의결과" in k and "의사록" not in k]
    only_min = [(y, n, g) for (y, n, g), k in grid.items()
                if "의사록" in k and "회의결과" not in k]
    print(f"\n[회차 대조] 총 {len(grid):,}회차")
    print(f"  의사록 없음(회의결과만) {len(only_result):,}회차")
    print(f"  회의결과 없음(의사록만) {len(only_min):,}회차")
    if only_result:
        yrs = collections.Counter(y for y, _, _ in only_result)
        print("  의사록 없는 회차의 연도 분포:",
              dict(sorted(yrs.items())))
    print(f"산출: {OUT/'회차_대조.csv'}")


if __name__ == "__main__":
    sys.exit(main())
