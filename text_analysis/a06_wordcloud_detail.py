# -*- coding: utf-8 -*-
# [공개판] 보안 마스킹: 검사 결과 가릴 비밀값이나 개인정보가 없었음.
# API 키와 비밀번호는 코드에 두지 않고, 수집한 자료와 분석 결과도 이 저장소에 넣지 않았다.
"""
a06 · 워드클라우드 세분화 (월 × 기관) + 원자료 엑셀
====================================================
설계 근거: 현저성_분석계획.md §8

만드는 것
  _fig/wc4_월별기관별.png   2행(기관) × 8열(월) = 16칸
  _out/워드빈도_상세.xlsx    워드클라우드에 들어간 수치 전량

엑셀에는 해석을 넣지 않는다. 수치만 넣는다.
함의는 사용자가 엑셀에서 직접 뽑는다.

정규화 주의
  월별 문서 수가 다르다(2026-01 70건 ~ 2026-03 176건, 08월은 32건).
  절대 빈도만 보면 문서가 많은 달이 무조건 커 보인다.
  그래서 셀마다 문서수·문서비율·문서당평균을 함께 넣는다.
"""
from __future__ import annotations

from collections import Counter, defaultdict
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from wordcloud import WordCloud

import config

matplotlib.rcParams["font.family"] = "Malgun Gothic"
matplotlib.rcParams["axes.unicode_minus"] = False

OUT = Path(__file__).resolve().parent / "_out"
FIG = Path(__file__).resolve().parent / "_fig"
FIG.mkdir(exist_ok=True)
FONT = r"C:\Windows\Fonts\malgun.ttf"

TOP_N_DETAIL = 800        # 상세 시트에 넣을 어휘 수 (전체는 별도 시트)
AGENCIES = ["금융위", "금감원"]


def tokenize_series(series) -> list[list[str]]:
    return [[w for w in str(t).split() if w not in config.STOP_TOPIC]
            for t in series]


def draw(ax, counter: Counter, title: str, max_words=40):
    if not counter:
        ax.text(.5, .5, "(문서 없음)", ha="center", va="center", fontsize=9)
        ax.set_title(title, fontsize=10)
        ax.axis("off")
        return
    wc = WordCloud(font_path=FONT, width=760, height=560,
                   background_color="white", colormap="tab20b",
                   max_words=max_words, prefer_horizontal=0.95,
                   relative_scaling=0.45, min_font_size=8)
    wc.generate_from_frequencies(counter)
    ax.imshow(wc, interpolation="bilinear")
    ax.set_title(title, fontsize=10, pad=4)
    ax.axis("off")


def main():
    cd = pd.read_parquet(OUT / "corpus_tokenized.parquet")
    cd["연월"] = cd["등록일"].str[:7]
    cd["_toks"] = tokenize_series(cd["토큰_토픽"])
    months = sorted(cd["연월"].dropna().unique())
    print(f"문서 {len(cd)}건 · 월 {len(months)}개 · 기관 {len(AGENCIES)}")

    # ── 셀별 집계 ──
    #   tf : 총 등장 횟수      df : 등장한 문서 수
    cell_tf, cell_df, cell_docs, cell_tok = {}, {}, {}, {}
    for ag in AGENCIES:
        for m in months:
            sub = cd[(cd["기관"] == ag) & (cd["연월"] == m)]
            tf, df_ = Counter(), Counter()
            ntok = 0
            for toks in sub["_toks"]:
                tf.update(toks)
                df_.update(set(toks))
                ntok += len(toks)
            cell_tf[(ag, m)] = tf
            cell_df[(ag, m)] = df_
            cell_docs[(ag, m)] = len(sub)
            cell_tok[(ag, m)] = ntok

    # ── 그림: 2행 × 8열 ──
    ncol = len(months)
    fig, axes = plt.subplots(len(AGENCIES), ncol,
                             figsize=(3.3 * ncol, 3.0 * len(AGENCIES)))
    if len(AGENCIES) == 1:
        axes = np.array([axes])
    for r, ag in enumerate(AGENCIES):
        for c, m in enumerate(months):
            n = cell_docs[(ag, m)]
            draw(axes[r, c], cell_tf[(ag, m)], f"{ag} {m[5:]}월 ({n}건)")
    fig.suptitle("월 × 기관 워드클라우드  ·  2026.01~08  ·  명사, 불용어 제거 후",
                 fontsize=13)
    fig.tight_layout()
    fig.savefig(FIG / "wc4_월별기관별.png", dpi=130, bbox_inches="tight")
    plt.close(fig)
    print(f"그림: {FIG / 'wc4_월별기관별.png'}")

    # ── 전체 어휘 ──
    total_tf, total_df = Counter(), Counter()
    for toks in cd["_toks"]:
        total_tf.update(toks)
        total_df.update(set(toks))
    vocab = [w for w, _ in total_tf.most_common(TOP_N_DETAIL)]
    print(f"전체 어휘 {len(total_tf):,} · 상세 대상 {len(vocab)}")

    # ── ① 롱포맷 (피벗 재료) ──
    rows = []
    for w in vocab:
        for ag in AGENCIES:
            for m in months:
                tf = cell_tf[(ag, m)].get(w, 0)
                dfq = cell_df[(ag, m)].get(w, 0)
                nd = cell_docs[(ag, m)]
                nt = cell_tok[(ag, m)]
                rows.append({
                    "단어": w, "기관": ag, "연월": m,
                    "빈도": tf, "출현문서수": dfq, "총문서수": nd,
                    "문서비율": round(dfq / nd, 4) if nd else 0,
                    "문서당빈도": round(tf / nd, 3) if nd else 0,
                    "총토큰수": nt,
                    "천토큰당": round(tf / nt * 1000, 2) if nt else 0,
                })
    long = pd.DataFrame(rows)

    # ── ② 피벗: 단어 × 연월 (기관별) ──
    piv_tf = long.pivot_table(index="단어", columns=["기관", "연월"],
                              values="빈도", aggfunc="sum", fill_value=0)
    piv_tf = piv_tf.loc[vocab]
    piv_rate = long.pivot_table(index="단어", columns=["기관", "연월"],
                                values="문서비율", aggfunc="sum", fill_value=0)
    piv_rate = piv_rate.loc[vocab]

    # ── ③ 기관 대비 (전 기간) ──
    ag_tf = {ag: Counter() for ag in AGENCIES}
    ag_df = {ag: Counter() for ag in AGENCIES}
    ag_docs, ag_tok = {}, {}
    for ag in AGENCIES:
        sub = cd[cd["기관"] == ag]
        for toks in sub["_toks"]:
            ag_tf[ag].update(toks)
            ag_df[ag].update(set(toks))
        ag_docs[ag] = len(sub)
        ag_tok[ag] = sum(len(t) for t in sub["_toks"])

    comp = []
    V = len(total_tf)
    for w in vocab:
        a, b = ag_tf["금융위"][w], ag_tf["금감원"][w]
        pa = (a + 1) / (ag_tok["금융위"] + V)
        pb = (b + 1) / (ag_tok["금감원"] + V)
        comp.append({
            "단어": w,
            "총빈도": total_tf[w], "총출현문서수": total_df[w],
            "금융위_빈도": a, "금감원_빈도": b,
            "금융위_문서수": ag_df["금융위"][w], "금감원_문서수": ag_df["금감원"][w],
            "금융위_천토큰당": round(a / ag_tok["금융위"] * 1000, 2),
            "금감원_천토큰당": round(b / ag_tok["금감원"] * 1000, 2),
            "로그오즈비": round(float(np.log(pa / pb)), 3),
        })
    comp = pd.DataFrame(comp)

    # ── ④ 셀 요약 (분모) ──
    summ = []
    for ag in AGENCIES:
        for m in months:
            summ.append({"기관": ag, "연월": m,
                         "문서수": cell_docs[(ag, m)],
                         "총토큰수": cell_tok[(ag, m)],
                         "고유어수": len(cell_tf[(ag, m)]),
                         "문서당토큰": round(
                             cell_tok[(ag, m)] / cell_docs[(ag, m)], 1)
                         if cell_docs[(ag, m)] else 0})
    summ = pd.DataFrame(summ)

    # ── ⑤ 셀별 상위 30 ──
    tops = []
    for ag in AGENCIES:
        for m in months:
            for rank, (w, n) in enumerate(cell_tf[(ag, m)].most_common(30), 1):
                tops.append({"기관": ag, "연월": m, "순위": rank,
                             "단어": w, "빈도": n,
                             "출현문서수": cell_df[(ag, m)][w],
                             "총문서수": cell_docs[(ag, m)]})
    tops = pd.DataFrame(tops)

    # ── ⑥ 전체 어휘 목록 (숨기는 것 없이) ──
    full = pd.DataFrame(
        [{"단어": w, "총빈도": n, "총출현문서수": total_df[w],
          "문서비율": round(total_df[w] / len(cd), 4)}
         for w, n in total_tf.most_common()])

    # ── 저장 ──
    xls = OUT / "워드빈도_상세.xlsx"
    with pd.ExcelWriter(xls, engine="openpyxl") as xw:
        summ.to_excel(xw, sheet_name="0_셀요약", index=False)
        long.to_excel(xw, sheet_name="1_롱포맷", index=False)
        piv_tf.to_excel(xw, sheet_name="2_피벗_빈도")
        piv_rate.to_excel(xw, sheet_name="3_피벗_문서비율")
        comp.to_excel(xw, sheet_name="4_기관대비", index=False)
        tops.to_excel(xw, sheet_name="5_셀별상위30", index=False)
        full.to_excel(xw, sheet_name="6_전체어휘", index=False)

    # 서식 — 틀고정 · 필터
    from openpyxl import load_workbook
    wb = load_workbook(xls)
    for name in wb.sheetnames:
        ws = wb[name]
        ws.freeze_panes = "A3" if name.startswith(("2_", "3_")) else "A2"
        if not name.startswith(("2_", "3_")):
            ws.auto_filter.ref = ws.dimensions
        ws.column_dimensions["A"].width = 14
    wb.save(xls)

    print(f"\n엑셀: {xls}")
    print(f"  0_셀요약      {len(summ)}행   기관×월 분모")
    print(f"  1_롱포맷      {len(long):,}행  단어×기관×월")
    print(f"  2_피벗_빈도   {piv_tf.shape[0]}×{piv_tf.shape[1]}")
    print(f"  3_피벗_문서비율 {piv_rate.shape[0]}×{piv_rate.shape[1]}")
    print(f"  4_기관대비    {len(comp)}행")
    print(f"  5_셀별상위30  {len(tops)}행")
    print(f"  6_전체어휘    {len(full):,}행")

    print("\n[셀 요약]")
    print(summ.pivot_table(index="연월", columns="기관",
                           values=["문서수", "총토큰수"]).to_string())


if __name__ == "__main__":
    main()
