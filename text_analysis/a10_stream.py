# -*- coding: utf-8 -*-
# [공개판] 보안 마스킹: 검사 결과 가릴 비밀값이나 개인정보가 없었음.
# API 키와 비밀번호는 코드에 두지 않고, 수집한 자료와 분석 결과도 이 저장소에 넣지 않았다.
"""
a10 · 토픽 스트림그래프 (1년 단위)
==================================
설계 근거: 현저성_분석계획.md §8-1, 토픽모델_결과_260820.md §7

a08 이 만든 문서-토픽 배정을 연도로 묶어 쌓아 그린다. 두 장을 낸다.

  건수판  그 해에 그 주제가 몇 건이었나
  비율판  그 해 보도자료 중 몇 %가 그 주제였나

비율판이 필요한 이유: 총량이 연도마다 다르다(1998년 780건 → 2016년 1,692건).
건수로만 보면 총량 증가가 특정 주제의 증가처럼 보인다.

미분류(-1)는 빼지 않고 회색으로 그린다. 빼면 '설명하지 못한 몫'이 그림에서
사라져 나중에 따로 해명해야 한다.

산출
  _fig/tp2_스트림_건수.png
  _fig/tp2_스트림_비율.png
  _out/토픽x연도.csv
"""
from __future__ import annotations

from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd

matplotlib.rcParams["font.family"] = "Malgun Gothic"
matplotlib.rcParams["axes.unicode_minus"] = False

OUT = Path(__file__).resolve().parent / "_out"
FIG = Path(__file__).resolve().parent / "_fig"
FIG.mkdir(exist_ok=True)

TOP_N = 20                 # 이보다 많으면 색이 구분되지 않는다
BREAKS = [2008, 2015]      # 개입 시점 — 계획서 §8-1


def load() -> pd.DataFrame:
    """토픽 배정 + 날짜. doc_topics 에는 날짜가 없어 코퍼스에서 붙인다.

    날짜 정본은 등록일이다(D8, 2026-08-25 확정). 배포일은 본문 머리말에서
    뽑아야 하는데 결측·양식 편차가 커서 주계열에 쓰지 않는다.
    """
    d = pd.read_parquet(OUT / "doc_topics.parquet")
    cp = pd.read_parquet(OUT / "corpus.parquet")[["기관", "번호", "등록일"]]
    for f in (d, cp):
        f["번호"] = f["번호"].astype(str)
    d = d.merge(cp, on=["기관", "번호"], how="left")
    miss = d["등록일"].isna().sum()
    if miss:
        print(f"  ⚠ 날짜 못 붙인 문서 {miss:,}건 — 제외한다")
    d["연도"] = pd.to_numeric(d["등록일"].astype(str).str[:4], errors="coerce")
    return d.dropna(subset=["연도"])


def build(d: pd.DataFrame):
    name = (d[d["토픽"] != -1].groupby("토픽")["토픽명"].first()
            if "토픽명" in d.columns else None)
    piv = pd.crosstab(d["연도"].astype(int), d["토픽"])

    sizes = piv.drop(columns=[-1], errors="ignore").sum().sort_values(
        ascending=False)
    top = list(sizes.index[:TOP_N])
    rest = [c for c in piv.columns if c not in top and c != -1]

    out = pd.DataFrame(index=piv.index)
    for t in top:
        label = f"{t}. " + (str(name[t])[:28] if name is not None and t in name
                            else str(t))
        out[label] = piv[t]
    if rest:
        out["기타 토픽"] = piv[rest].sum(axis=1)
    if -1 in piv.columns:
        out["미분류"] = piv[-1]
    return out


def draw(df: pd.DataFrame, share: bool, path: Path):
    x = df.index.to_numpy()
    vals = df.to_numpy(dtype=float).T
    if share:
        tot = vals.sum(axis=0)
        tot[tot == 0] = 1
        vals = vals / tot * 100

    n = vals.shape[0]
    # 미분류·기타는 회색 계열로 빼고, 나머지에 색을 준다
    colors = []
    cmap = plt.get_cmap("tab20")
    ci = 0
    for lab in df.columns:
        if lab == "미분류":
            colors.append("#B9C0CA")
        elif lab == "기타 토픽":
            colors.append("#8A93A0")
        else:
            colors.append(cmap(ci % 20))
            ci += 1

    fig, ax = plt.subplots(figsize=(15, 8.2))
    ax.stackplot(x, vals, labels=list(df.columns), colors=colors,
                 baseline="wiggle" if not share else "zero",
                 edgecolor="white", linewidth=0.3)

    for b in BREAKS:
        if x.min() <= b <= x.max():
            ax.axvline(b, color="#333", ls="--", lw=1.1, alpha=0.8)
            # 축 안쪽에 그린다. 축 위에 얹으면 제목과 겹친다.
            ax.annotate(str(b), xy=(b, 1), xycoords=("data", "axes fraction"),
                        xytext=(3, -12), textcoords="offset points",
                        fontsize=9, color="#333", ha="left", va="top")

    ax.set_xlim(x.min(), x.max())
    ax.set_xticks([v for v in x if v % 2 == 0])
    ax.set_xlabel("연도")
    ax.set_ylabel("문서 비율 (%)" if share else "문서 수")
    ax.set_title("금융위·금감원 보도자료 토픽 구성 변화"
                 + ("  (비율)" if share else "  (건수)"),
                 fontsize=15, pad=14)
    if share:
        ax.set_ylim(0, 100)
    else:
        ax.set_yticks([])          # wiggle 기준선은 절대값이 의미 없다
    ax.legend(loc="center left", bbox_to_anchor=(1.005, 0.5), fontsize=9,
              frameon=False)
    fig.tight_layout()
    fig.savefig(path, dpi=150, bbox_inches="tight")
    plt.close(fig)
    print(f"  → {path.name}")


def main():
    d = load()
    print(f"문서 {len(d):,}건 · 연도 {int(d['연도'].min())}~{int(d['연도'].max())}")
    df = build(d)
    df.to_csv(OUT / "토픽x연도.csv", encoding="utf-8-sig")
    print(f"토픽 {df.shape[1]}열 (상위 {TOP_N} + 기타 + 미분류)")
    draw(df, False, FIG / "tp2_스트림_건수.png")
    draw(df, True, FIG / "tp2_스트림_비율.png")

    # 시대 편향 진단 — 특정 구간에만 몰린 토픽은 주제가 아니라 시대일 수 있다
    share = df.div(df.sum(axis=1), axis=0)
    print("\n[진단] 특정 연도 쏠림 상위 — 시대 한정 어휘로 갈린 토픽일 수 있다")
    for lab in df.columns:
        if lab in ("미분류", "기타 토픽"):
            continue
        s = df[lab]
        if s.sum() == 0:
            continue
        conc = s.max() / s.sum()
        span = int((s > 0).sum())
        if conc > 0.25 or span <= 5:
            print(f"  {lab[:44]:<46} 최대연도 비중 {conc*100:.0f}% · "
                  f"등장 {span}개 연도")


if __name__ == "__main__":
    main()
