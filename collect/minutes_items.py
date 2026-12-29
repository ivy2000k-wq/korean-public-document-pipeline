# -*- coding: utf-8 -*-
# [공개판] 보안 마스킹: 가리거나 대체한 항목은 개인 폴더 경로.
# API 키와 비밀번호는 코드에 두지 않고, 수집한 자료와 분석 결과도 이 저장소에 넣지 않았다.
"""
의사록 → 안건 단위 분해
=======================
설계 근거: `의사록_수집계획_260825.md`

왜 필요한가. 의사록 512건을 문서 단위로 토픽모델에 넣었더니 토픽 2개에 501건이
뭉쳤다. 모든 회의가 같은 서식이라 그 공통 형식이 신호를 지배한다.

  보도자료   1문서 = 1사안   → 토픽이 사안별로 갈린다
  의사록     1문서 = N안건   → 여러 주제가 평균화된다

본문이 안건별로 구획돼 있으므로 쪼개면 문서 하나가 사안 하나가 된다.

  □ 의결안건 제385호『미래에셋증권㈜에 대한 정기검사 결과 조치안』을 상정하여
    금융감독원 금융투자검사2국장이 내용을 설명함
    ㅇ (위원) … 수정의결 하겠음
  ⇒ 원안 의결함

뽑는 것
  안건번호 · 안건명 · 종류(의결/보고) · 설명주체(기관·직위) · 의결결과 · 발언유무

★ 「설명주체」가 핵심이다. 금융위가 올린 안건과 금감원이 올린 안건의 비율은
  두 기관의 실질적 주도권을 보여준다 — H5(스티어링)의 직접 지표가 된다.

★ 일괄 상정에 주의. 「제260호『…』, 제261호『…』을 일괄 상정하여」처럼 한 문장에
  안건이 여러 개 붙는다. 번호별로 나눠 센다.

산출
  _out/안건_원장.csv       안건 1건 = 1행
  _out/안건_텍스트.parquet  토픽모델 입력용
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import pandas as pd

ROOT = Path("data/minutes")
OUT = ROOT / "_out"
TXT = OUT / "의사록_텍스트"

# 안건 블록의 시작.
#   2012년 이후  「□ 의결안건 제385호」 · 「□보고안건 제12호」
#   2008~2011    「□ 의안 제218호」          ← 표기가 다르다
# 앞의 것만 잡으면 초기 4년이 통째로 빠진다(실측: 미검출 59회 중 33회가 2008~2011).
_BLOCK = re.compile(r"□\s*(?:(의결|보고)\s*안건|(의안))\s*제\s*\d+\s*호")
# 블록 안의 안건 번호와 제목 — 일괄 상정이면 여러 번 나온다
_ITEM = re.compile(r"제\s*(\d+)\s*호\s*[『「]([^』」]{2,200})[』」]")
# 설명 주체 — 「금융감독원 금융투자검사2국장이 내용을 설명함」
_SPEAKER = re.compile(
    r"(금융위원회|금융위|금융감독원|금감원|기획재정부|한국은행|예금보험공사)?\s*"
    r"([가-힣A-Za-z0-9·\s]{2,30}?(?:국장|과장|팀장|실장|부국장|위원장|처장|본부장))"
    r"\s*(?:이|가)\s*(?:내용을\s*)?설명")
_RESULT = [
    ("수정의결", re.compile(r"수정\s*의결")),
    ("원안의결", re.compile(r"원안\s*(?:대로\s*)?의결")),
    ("보류", re.compile(r"보류")),
    ("접수", re.compile(r"접수함")),
    ("부결", re.compile(r"부결")),
]
_VOICE = re.compile(r"ㅇ\s*\((위원|보고자|위원장)\)")


def agency_of(org: str | None, title: str) -> str:
    s = (org or "") + " " + title
    if "금융감독원" in s or "금감원" in s:
        return "금감원"
    if "금융위" in s:
        return "금융위"
    return "기타"


def split_items(text: str) -> list[dict]:
    """안건 블록으로 자른 뒤, 블록 안의 안건 번호별로 행을 만든다."""
    t = " ".join(text.split())
    marks = [m.start() for m in _BLOCK.finditer(t)]
    if not marks:
        return []
    marks.append(len(t))
    rows = []
    for i in range(len(marks) - 1):
        blk = t[marks[i]:marks[i + 1]]
        # 「의안」 표기에는 의결/보고 구분이 없다. 접수·보고 어휘로 가른다.
        if re.match(r"□\s*의결", blk):
            kind = "의결"
        elif re.match(r"□\s*보고", blk):
            kind = "보고"
        else:
            kind = "보고" if re.search(r"접수함|보고함|서면보고", blk) else "의결"
        sp = _SPEAKER.search(blk)
        org, post = (sp.group(1), sp.group(2).strip()) if sp else (None, "")
        result = next((n for n, rx in _RESULT if rx.search(blk)), "")
        voice = "Y" if _VOICE.search(blk) else ""
        items = _ITEM.findall(blk)
        if not items:
            continue
        for no, name in items:
            rows.append({
                "안건번호": int(no), "종류": kind, "안건명": name.strip(),
                "설명기관": agency_of(org, post), "설명직위": post,
                "의결결과": result, "토의": voice,
                "일괄": "Y" if len(items) > 1 else "",
                "블록길이": len(blk),
                "블록": blk[:1500],
            })
    return rows


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--limit", type=int, default=0)
    a = ap.parse_args()

    led = pd.read_csv(OUT / "의사록_원장.csv")
    man = pd.read_csv(ROOT / "manifest.csv", encoding="utf-8-sig")
    man = man[(man["문서종류"] == "의사록") & (man["상태"] == "ok")]
    man = man[["저장파일명", "sha256"]].rename(columns={"저장파일명": "파일명"})
    d = led.merge(man, on="파일명", how="left").dropna(subset=["sha256"])
    d = d.drop_duplicates("sha256")
    d = d[d["회의일"].astype(str).str.len() == 10]
    if a.limit:
        d = d.head(a.limit)
    print(f"고유 회의 {len(d):,}건")

    rows, empty = [], 0
    for r in d.itertuples():
        p = TXT / (Path(r.파일명).stem + ".txt")
        if not p.exists():
            continue
        items = split_items(p.read_text(encoding="utf-8", errors="replace"))
        if not items:
            empty += 1
        for it in items:
            it.update({"회의일": r.회의일, "회차": r.회차, "구분": r.구분,
                       "게시글번호": r.게시글번호, "파일명": r.파일명})
            rows.append(it)

    df = pd.DataFrame(rows)
    df["연도"] = df["회의일"].astype(str).str[:4].astype(int)
    cols = ["회의일", "연도", "회차", "구분", "안건번호", "종류", "안건명",
            "설명기관", "설명직위", "의결결과", "토의", "일괄", "블록길이",
            "게시글번호", "파일명", "블록"]
    df[cols].to_csv(OUT / "안건_원장.csv", index=False, encoding="utf-8-sig")
    df[cols].to_parquet(OUT / "안건_원장.parquet", index=False)

    print(f"\n안건 {len(df):,}건 · 안건이 안 잡힌 회의 {empty}건")
    print(f"회의당 평균 {len(df)/max(1,len(d)-empty):.1f}건")
    print("\n[종류]", dict(df["종류"].value_counts()))
    print("[설명기관]", dict(df["설명기관"].value_counts()))
    print("[의결결과]", dict(df["의결결과"].value_counts()))
    print("[토의 있음]", int((df["토의"] == "Y").sum()))
    print("\n연도별 안건 수")
    print(df.groupby("연도").size().to_string())
    print(f"\n산출: {OUT/'안건_원장.csv'}")


if __name__ == "__main__":
    sys.exit(main())
