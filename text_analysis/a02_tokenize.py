# -*- coding: utf-8 -*-
# [공개판] 보안 마스킹: 검사 결과 가릴 비밀값이나 개인정보가 없었음.
# API 키와 비밀번호는 코드에 두지 않고, 수집한 자료와 분석 결과도 이 저장소에 넣지 않았다.
"""
a02 · 형태소 분석 · 사용자 사전 후보 추출
=========================================
설계 근거: 현저성_분석계획.md §4-5

하는 일
  ① kiwipiepy 로 형태소 분석
  ② 전처리 결과를 두 벌 만든다 (§4-4)
       토픽용   : 명사만          — 내용축
       분류용   : 명사+동사+형용사+부정어 — 방향축
     방향은 동사에 실린다. 명사만 쓰면 「규제 완화」의 '완화'가 날아가
     규제로 오분류된다.
  ③ 사용자 사전 후보 추출
     - 쪼개진 복합명사 (연속 명사쌍의 빈도)
     - 미등록어(NNG 아닌 것으로 잘못 태깅된 고빈도 토큰)

산출
  a02_사전후보_복합명사.csv   사람이 검토해 사용자 사전에 넣을 후보
  a02_빈도_명사.csv           명사 빈도표
  a02_빈도_용언.csv           동사·형용사 빈도표 (방향 사전의 재료)
"""
from __future__ import annotations

import re
from collections import Counter
from pathlib import Path

import pandas as pd
from kiwipiepy import Kiwi

import config

OUT = Path(__file__).resolve().parent / "_out"

# 품사 태그
NOUN = {"NNG", "NNP"}                    # 일반명사 · 고유명사
VERB = {"VV", "VA"}                      # 순수 동사 · 형용사
SUFV = {"XSV", "XSA"}                    # 하/되 접사 — 앞 명사와 합쳐야 뜻이 산다
NEG = {"VX", "MAG"}                      # 보조용언(않다·못하다) · 부사(안·못)

# 자리표시자. 형태소 분석 중에는 보호했다가 토큰에서 뺀다.
PLACEHOLDER = {"기관표지", "부서표지", "기관", "부서", "표지"}

# 기능동사. 빈도만 높고 방향 정보가 없다.
STOP_PRED = {"하다", "되다", "있다", "위하다", "대하다", "통하다", "따르다",
             "같다", "보다", "지나다", "이루어지다", "인하다", "관하다",
             "없다", "많다", "크다", "높다", "낮다", "받다", "가지다"}


def main():
    cd = pd.read_parquet(OUT / "corpus.parquet")
    print(f"문서 {len(cd)}건 로드")

    kiwi = Kiwi()
    # 사용자 사전 — 「가계부채」가 가계+부채로 쪼개지면 어휘가 흐려진다
    added = 0
    for w in config.USER_DICT:
        try:
            kiwi.add_user_word(w, "NNP")
            added += 1
        except Exception as e:
            print(f"  사전 등록 실패 {w}: {e}")
    print(f"kiwi 준비 완료 · 사용자 사전 {added}/{len(config.USER_DICT)}")

    noun_freq = Counter()
    pred_freq = Counter()
    bigram_noun = Counter()      # 연속 명사쌍 → 쪼개진 복합명사 후보
    tok_topic, tok_clf = [], []

    for i, text in enumerate(cd["본문_마스킹"], 1):
        # 자리표시자는 형태소 분석에서 보호
        t = text.replace("<기관>", " 기관표지 ").replace("<부서>", " 부서표지 ")
        toks = kiwi.tokenize(t)

        nouns, clf = [], []
        prev_noun = None
        n = len(toks)
        for j, tk in enumerate(toks):
            tag, form = tk.tag, tk.form
            if form in PLACEHOLDER:
                prev_noun = None
                continue

            if tag in NOUN and len(form) >= 2:
                # ── 서술성 명사 판정 ──
                # 한국어에서 「강화하다」는 강화(NNG)+하(XSV)로 쪼개진다.
                # 방향 신호는 동사가 아니라 이 서술성 명사에 실려 있으므로,
                # 뒤에 하/되 접사가 붙으면 하나로 합쳐 방향어로 살린다.
                nxt = toks[j + 1] if j + 1 < n else None
                if nxt is not None and nxt.tag in SUFV:
                    pred = form + ("되다" if nxt.form in ("되", "돼") else "하다")
                    pred_freq[pred] += 1
                    clf.append(pred)
                else:
                    clf.append(form)
                nouns.append(form)
                noun_freq[form] += 1
                if prev_noun:
                    bigram_noun[(prev_noun, form)] += 1
                prev_noun = form
                continue

            prev_noun = None
            if tag in VERB:
                w = form + "다"
                if w not in STOP_PRED:
                    clf.append(w)
                    pred_freq[w] += 1
            elif tag in NEG and form in ("안", "못", "않", "말"):
                clf.append("NEG_" + form)

        # 불용어는 용도마다 다르다(§4-4)
        tok_topic.append(" ".join(w for w in nouns
                                  if w not in config.STOP_TOPIC))
        tok_clf.append(" ".join(w for w in clf
                                if w.rstrip("하다되다") not in config.STOP_CLF
                                and w not in config.STOP_CLF))
        if i % 200 == 0:
            print(f"  {i}/{len(cd)}", flush=True)

    cd["토큰_토픽"] = tok_topic
    cd["토큰_분류"] = tok_clf
    cd.to_parquet(OUT / "corpus_tokenized.parquet", index=False)

    # ── 빈도표 ──
    pd.DataFrame(noun_freq.most_common(3000),
                 columns=["명사", "빈도"]).to_csv(
        OUT / "a02_빈도_명사.csv", index=False, encoding="utf-8-sig")
    pd.DataFrame(pred_freq.most_common(1500),
                 columns=["용언", "빈도"]).to_csv(
        OUT / "a02_빈도_용언.csv", index=False, encoding="utf-8-sig")

    # ── 사용자 사전 후보: 자주 붙어 다니는 명사쌍 ──
    # 「가계」+「부채」처럼 붙어 다니면 원래 한 단어일 가능성이 높다.
    cand = []
    for (a, b), n in bigram_noun.most_common(500):
        if n < 15:
            continue
        # 결합했을 때 실제 문서에 그대로 등장하는지 확인
        joined = a + b
        appears = int(cd["본문_마스킹"].str.contains(joined, regex=False).sum())
        cand.append({"후보": joined, "앞": a, "뒤": b, "쌍빈도": n,
                     "결합형_문서수": appears,
                     "앞_단독빈도": noun_freq[a], "뒤_단독빈도": noun_freq[b]})
    dfc = pd.DataFrame(cand).sort_values("쌍빈도", ascending=False)
    dfc.to_csv(OUT / "a02_사전후보_복합명사.csv", index=False,
               encoding="utf-8-sig")

    print(f"\n명사 종류 {len(noun_freq)} · 용언 종류 {len(pred_freq)}")
    print(f"사전 후보 {len(dfc)}개 → a02_사전후보_복합명사.csv")

    print("\n=== 명사 빈도 상위 40 ===")
    for w, n in noun_freq.most_common(40):
        print(f"  {n:>6}  {w}")

    print("\n=== 용언 빈도 상위 40 (방향 사전 재료) ===")
    for w, n in pred_freq.most_common(40):
        print(f"  {n:>6}  {w}")

    print("\n=== 복합명사 후보 상위 30 ===")
    for _, r in dfc.head(30).iterrows():
        print(f"  쌍 {r['쌍빈도']:>4} · 결합형 문서 {r['결합형_문서수']:>3}  "
              f"{r['앞']} + {r['뒤']}  →  {r['후보']}")


if __name__ == "__main__":
    main()
