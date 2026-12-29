# -*- coding: utf-8 -*-
# [공개판] 보안 마스킹: 검사 결과 가릴 비밀값이나 개인정보가 없었음.
# API 키와 비밀번호는 코드에 두지 않고, 수집한 자료와 분석 결과도 이 저장소에 넣지 않았다.
"""
a03 · 워드클라우드 (불용어 검증용)
==================================
설계 근거: 현저성_분석계획.md §8-6, §4

목적은 예쁜 그림이 아니라 **검증**이다.
  · 「배포」·「담당자」·「금융감독원」이 크게 뜨면 a01 절단·마스킹이 실패한 것
  · 「금융」·「관련」·「경우」가 화면을 덮으면 불용어 목록이 부족한 것
그래서 불용어 적용 전/후 두 벌을 나란히 그린다.

시간 단위
  현재 코퍼스는 2026-01~08 (8개월) 이므로 월별 8칸이 최대다.
  본분석에서는 연도(28칸) 또는 시기 구간(3~4칸)으로 바꾼다.
"""
from __future__ import annotations

from collections import Counter
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
from wordcloud import WordCloud

matplotlib.rcParams["font.family"] = "Malgun Gothic"
matplotlib.rcParams["axes.unicode_minus"] = False

OUT = Path(__file__).resolve().parent / "_out"
FIG = Path(__file__).resolve().parent / "_fig"
FIG.mkdir(exist_ok=True)
FONT = r"C:\Windows\Fonts\malgun.ttf"

# ─────────────────────────────────────────────────────────────────────────────
# 불용어
#   ① 형식어 — 절단이 놓친 잔재
#   ② 도메인 무정보어 — 모든 문서에 있어 변별력이 0
#      「금융」이 대표적이다. 금융 보도자료에서 '금융'은 정보가 아니다.
#   ③ 일반 기능어
# ─────────────────────────────────────────────────────────────────────────────

STOP_FORM = {
    "보도", "자료", "참고", "별첨", "붙임", "배포", "담당", "부서", "책임자",
    "담당자", "팀장", "국장", "과장", "사무관", "주무관", "조사역", "선임",
    "문의", "연락처", "목차", "광부", "기관", "표지",
}
STOP_DOMAIN = {
    "금융", "관련", "경우", "대비", "주요", "사항", "필요", "예정", "계획",
    "추진", "방안", "가능", "대상", "내용", "결과", "현황", "제고", "등",
    "이번", "기존", "해당", "위원장", "위원회", "정부", "국내", "우리",
}
STOP_GEN = {
    "지난", "올해", "내년", "작년", "당초", "향후", "최근", "일부", "전체",
    "이후", "이전", "동안", "때문", "정도", "수준", "가운데", "위해",
}
STOPWORDS = STOP_FORM | STOP_DOMAIN | STOP_GEN


def counts_from(series, stop: set) -> Counter:
    c = Counter()
    for toks in series:
        for w in str(toks).split():
            if len(w) < 2 or w in stop:
                continue
            c[w] += 1
    return c


def draw(ax, counter: Counter, title: str, max_words=120):
    if not counter:
        ax.text(.5, .5, "(자료 없음)", ha="center", va="center")
        ax.set_title(title, fontsize=11)
        ax.axis("off")
        return
    wc = WordCloud(font_path=FONT, width=900, height=560,
                   background_color="white", colormap="tab20b",
                   max_words=max_words, prefer_horizontal=0.95,
                   relative_scaling=0.45, min_font_size=9)
    wc.generate_from_frequencies(counter)
    ax.imshow(wc, interpolation="bilinear")
    ax.set_title(title, fontsize=12, pad=6)
    ax.axis("off")


def main():
    cd = pd.read_parquet(OUT / "corpus_tokenized.parquet")
    print(f"문서 {len(cd)}건 · 기간 {cd['등록일'].min()} ~ {cd['등록일'].max()}")

    raw = counts_from(cd["토큰_토픽"], set())
    cln = counts_from(cd["토큰_토픽"], STOPWORDS)

    # ── ① 불용어 적용 전/후 대조 (검증용) ──
    fig, axes = plt.subplots(1, 2, figsize=(17, 5.6))
    draw(axes[0], raw, f"불용어 적용 전  (고유어 {len(raw):,})")
    draw(axes[1], cln, f"불용어 적용 후  (고유어 {len(cln):,})")
    fig.suptitle("보도자료 명사 워드클라우드 — 불용어 검증  ·  2026.01~08 · 949문서",
                 fontsize=13)
    fig.tight_layout()
    fig.savefig(FIG / "wc1_불용어_전후.png", dpi=140, bbox_inches="tight")
    plt.close(fig)

    # ── ② 기관별 대비 ──
    fig, axes = plt.subplots(1, 2, figsize=(17, 5.6))
    for ax, ag in zip(axes, ["금융위", "금감원"]):
        sub = cd[cd["기관"] == ag]
        draw(ax, counts_from(sub["토큰_토픽"], STOPWORDS),
             f"{ag}  ({len(sub)}건)")
    fig.suptitle("기관별 대비  ·  불용어 적용 후", fontsize=13)
    fig.tight_layout()
    fig.savefig(FIG / "wc2_기관별.png", dpi=140, bbox_inches="tight")
    plt.close(fig)

    # ── ③ 월별 격자 (시간 격자 프로토타입) ──
    cd["연월"] = cd["등록일"].str[:7]
    months = sorted(cd["연월"].dropna().unique())
    ncol = 4
    nrow = (len(months) + ncol - 1) // ncol
    fig, axes = plt.subplots(nrow, ncol, figsize=(4.6 * ncol, 3.0 * nrow))
    for ax, m in zip(axes.ravel(), months):
        sub = cd[cd["연월"] == m]
        draw(ax, counts_from(sub["토큰_토픽"], STOPWORDS),
             f"{m}  ({len(sub)}건)", max_words=45)
    for ax in axes.ravel()[len(months):]:
        ax.axis("off")
    fig.suptitle("월별 변천  ·  본분석에서는 연도(28칸) 또는 시기 구간으로 대체",
                 fontsize=13)
    fig.tight_layout()
    fig.savefig(FIG / "wc3_월별.png", dpi=130, bbox_inches="tight")
    plt.close(fig)

    # ── 검증 보고 ──
    print("\n[불용어 적용 전 상위 25]")
    for w, n in raw.most_common(25):
        mark = "  ← 불용어" if w in STOPWORDS else ""
        print(f"  {n:>6}  {w}{mark}")

    print("\n[불용어 적용 후 상위 30]")
    for w, n in cln.most_common(30):
        print(f"  {n:>6}  {w}")

    print("\n[오염 검증] 절단·마스킹이 실패했으면 아래가 상위에 뜬다")
    for w in ("배포", "담당자", "책임자", "금융감독원", "금융위원회", "광부"):
        n = raw.get(w, 0)
        rank = next((i for i, (x, _) in enumerate(raw.most_common(200), 1)
                     if x == w), None)
        print(f"  '{w}': {n}회" + (f" · 전체 {rank}위" if rank else " · 200위 밖"))

    print(f"\n산출: {FIG}")


if __name__ == "__main__":
    main()
