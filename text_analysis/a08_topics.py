# -*- coding: utf-8 -*-
# [공개판] 보안 마스킹: 검사 결과 가릴 비밀값이나 개인정보가 없었음.
# API 키와 비밀번호는 코드에 두지 않고, 수집한 자료와 분석 결과도 이 저장소에 넣지 않았다.
"""
a08 · 토픽모델 (BERTopic) — 프로토타입
======================================
설계 근거: 현저성_분석계획.md §2-4, §2-5, §6-2

토픽모델로 현저성을 재지 않는다. 네 군데에만 쓴다.
  ① 사전에 넣을 어휘 발견
  ② 결과 해설 (어느 시기에 무슨 내용이 오갔나)
  ③ 이슈 체인 구성용 문서 임베딩 (§6-2)
  ④ 토픽 × 방향 교차표 — 두 축이 직교함을 데이터로 증명

k(토픽 수)는 `min_topic_size` 가 사실상 결정한다. 임의성이 이름만 바뀐 것이므로
**토픽 수치를 논문 본문에 싣지 않는다**는 원칙은 유지한다.

산출
  _out/토픽_상세.xlsx        토픽 목록 · 문서 배정 · 시기별 · 기관별 · 방향 교차표
  _out/doc_embeddings.npy    문서 임베딩 (이슈 체인 a11 에서 재사용)
  _fig/tp1_토픽분포.png
"""
from __future__ import annotations

import re
import warnings
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd

import config

warnings.filterwarnings("ignore")
matplotlib.rcParams["font.family"] = "Malgun Gothic"
matplotlib.rcParams["axes.unicode_minus"] = False

OUT = Path(__file__).resolve().parent / "_out"
FIG = Path(__file__).resolve().parent / "_fig"
FIG.mkdir(exist_ok=True)

EMB_MODEL = "jhgan/ko-sroberta-multitask"
EMB_CHARS = 1200             # 임베딩 입력 길이 (제목 + 본문 앞부분)
_LATIN = re.compile(r"[A-Za-z]{1,4}[0-9]*")   # 짧은 로마자 약어 (AXA·STX·BNK…)
SEED = 20260825              # UMAP 고정. 없으면 재실행마다 토픽이 달라진다


def min_topic_size(n_docs: int) -> int:
    """문서 수에 맞춘 최소 토픽 크기.

    949건에서 12였다(1.26%). 전수 36,000건에 12를 그대로 쓰면 토픽이 수백 개
    나온다. 비율을 그대로 적용하면 450이라 이번엔 너무 커진다 — 군집 개수는
    문서 수에 선형으로 늘지 않기 때문이다. 제곱근 눈금으로 중간을 잡는다.
        949 → 12 · 10,000 → 39 · 36,000 → 74
    """
    return max(12, round(12 * (n_docs / 949) ** 0.5))


def build_input(cd: pd.DataFrame) -> list[str]:
    """임베딩 입력 — 제목 + 본문 앞부분.

    제목만으로는 「2026년 6월 가계대출 동향」과 「7월 가계대출 동향」이 구분되지 않는다.
    """
    out = []
    for _, r in cd.iterrows():
        body = str(r["본문_마스킹"]).replace("\n", " ")[:EMB_CHARS]
        out.append(f"{r['제목']} {body}")
    return out


def main():
    from bertopic import BERTopic
    from bertopic.vectorizers import ClassTfidfTransformer
    from sentence_transformers import SentenceTransformer
    from sklearn.feature_extraction.text import CountVectorizer

    cd = pd.read_parquet(OUT / "corpus_tokenized.parquet").reset_index(drop=True)
    cd["연월"] = cd["등록일"].str[:7]
    print(f"문서 {len(cd)}건")

    # ── 임베딩 ──
    #   36,000건이면 88분짜리다. 파라미터를 바꿔가며 재실행하려면 캐시가 필수다.
    #   단, 벡터만 저장하면 안 된다. 코퍼스를 다시 만들면서 정렬이 바뀌면
    #   1번 문서의 벡터가 5번 문서에 붙는다 — 에러 없이 결과만 전부 틀린다.
    #   그래서 문서 키를 함께 저장하고 매번 대조한다.
    emb_path = OUT / "doc_embeddings.npy"
    key_path = OUT / "doc_embeddings_keys.parquet"
    keys = (cd["기관"].astype(str) + "|" + cd["번호"].astype(str)).tolist()

    # 캐시는 '순서'가 아니라 '키'로 찾는다. 순서로 붙이면 문서가 하나만 늘어도
    # 전부 한 칸씩 밀려 1999년 문서에 2004년 벡터가 붙는다 — 에러 없이 결과만
    # 틀린다. 키로 찾으면 못 찾은 것만 새로 계산하면 되고 밀릴 여지가 없다.
    emb = None
    cache = {}
    if emb_path.exists() and key_path.exists():
        try:
            cached_keys = pd.read_parquet(key_path)["키"].tolist()
            cached_emb = np.load(emb_path)
            if len(cached_keys) == len(cached_emb):
                cache = {k: i for i, k in enumerate(cached_keys)}
                hit = sum(1 for k in keys if k in cache)
                print(f"임베딩 캐시 {len(cached_keys):,}건 중 {hit:,}건 재사용 "
                      f"({hit/len(keys)*100:.0f}%) · 신규 {len(keys)-hit:,}건")
                if hit == len(keys):
                    emb = np.stack([cached_emb[cache[k]] for k in keys])
            else:
                print("⚠ 캐시 키/벡터 개수 불일치 — 캐시를 버린다")
                cache = {}
        except Exception as e:
            print(f"⚠ 캐시 읽기 실패({type(e).__name__}) — 재계산한다")
            cache = {}

    if emb is None and cache:
        # 부분 재사용 — 없는 것만 계산해 키 순서대로 다시 쌓는다
        need = [k for k in keys if k not in cache]
        print(f"임베딩 모델 로드: {EMB_MODEL}")
        emb_model_load = SentenceTransformer(EMB_MODEL)
        docs_all = build_input(cd)
        idx = {k: i for i, k in enumerate(keys)}
        new_docs = [docs_all[idx[k]] for k in need]
        print(f"신규 {len(new_docs):,}건 임베딩 "
              f"(약 {len(new_docs)*0.147/60:.0f}분)")
        new_emb = (emb_model_load.encode(new_docs, show_progress_bar=True,
                                         batch_size=32)
                   if new_docs else np.zeros((0, cached_emb.shape[1]),
                                             dtype=cached_emb.dtype))
        new_map = {k: i for i, k in enumerate(need)}
        emb = np.stack([cached_emb[cache[k]] if k in cache
                        else new_emb[new_map[k]] for k in keys])
        np.save(emb_path, emb)
        pd.DataFrame({"키": keys}).to_parquet(key_path)
        print(f"임베딩 {emb.shape} → 캐시 갱신")
        emb_model = emb_model_load

    if emb is None:
        print(f"임베딩 모델 로드: {EMB_MODEL}")
        emb_model_load = SentenceTransformer(EMB_MODEL)
        docs = build_input(cd)
        print(f"임베딩 계산 중… {len(docs)}건 (약 {len(docs)*0.147/60:.0f}분)")
        emb = emb_model_load.encode(docs, show_progress_bar=True, batch_size=32)
        np.save(emb_path, emb)
        pd.DataFrame({"키": keys}).to_parquet(key_path)
        print(f"임베딩 {emb.shape} → doc_embeddings.npy (+ 키 저장)")
        emb_model = emb_model_load
    else:
        emb_model = None      # 캐시를 쓰면 모델을 올릴 필요가 없다

    # ── 토픽 어휘는 형태소 토큰을 쓴다 ──
    #   BERTopic 의 기본 토크나이저는 공백 분리라 한국어에서 조사가 붙는다.
    #   a02 에서 만든 토픽용 토큰(명사, 불용어 제거)을 그대로 넣는다.
    # 토픽 어휘에서 숫자·짧은 로마자 약어를 미리 걸러 문자열로 다시 만든다.
    #
    # 전수(34,944건)에서 토픽 83개의 대표어가 전부 「27 · 29 · CR · 25」 꼴로
    # 나왔다. 토큰 자체는 깨끗한데(숫자·1글자 0.0%), c-TF-IDF 의
    # reduce_frequent_words 가 83개 토픽 전부에 나타나는 흔한 명사를 눌러버려
    # 한 토픽에만 등장하는 기업 약어·연도 숫자가 대표어로 올라온 것이다.
    # 21개 토픽이던 예비분석에서는 안 드러났고 규모가 커지며 나타났다.
    #
    # 필터를 CountVectorizer 의 tokenizer 로 넣으면 ClassTfidfTransformer 가
    # scipy 에서 죽는다(실측). 토큰 문자열 단계에서 거른 뒤 공백 분리로 넘긴다.
    def _clean_tokens(x: str) -> str:
        return " ".join(w for w in x.split()
                        if len(w) >= 2 and not w.isdigit()
                        and not _LATIN.fullmatch(w))

    tokens = [_clean_tokens(x) for x in cd["토큰_토픽"].fillna("")]
    vectorizer = CountVectorizer(
        tokenizer=str.split, preprocessor=lambda x: x,
        # max_df 는 '문서'가 아니라 '토픽'을 단위로 적용된다. BERTopic 이
        # 토픽별로 합친 문서에 벡터라이저를 맞추기 때문이다. 0.5 로 두면
        # 토픽 83개 중 42개 이상에 나오는 흔한 명사가 전부 잘려나간다.
        min_df=3, max_df=1.0, token_pattern=None)

    from umap import UMAP
    mts = min_topic_size(len(cd))
    print(f"min_topic_size = {mts} (문서 {len(cd):,}건 기준) · seed {SEED}")

    # UMAP 시드 고정 — 없으면 재실행마다 좌표가 달라져 경계 문서 배정이 바뀐다.
    # 밤새 돌린 결과를 다음날 재현하지 못하는 상태로 두지 않는다.
    umap_model = UMAP(n_neighbors=15, n_components=5, min_dist=0.0,
                      metric="cosine", random_state=SEED)

    # ★ language=None 이 없으면 BERTopic 이 기본값 "english" 로 전처리하면서
    #   _preprocess_text 가 비ASCII 문자를 전부 지운다 — 한국어가 통째로 사라지고
    #   숫자·로마자 약어만 남아 토픽 대표어가 「9 · 12 · GS · AIA」 꼴이 된다.
    #   예비분석에서 안 드러난 이유: 그때는 embedding_model 객체를 넘겨서
    #   BERTopic 이 language 를 무시했다. 캐시를 쓰며 None 을 넘기자 드러났다.
    topic_model = BERTopic(
        language=None,
        embedding_model=emb_model,
        umap_model=umap_model,
        vectorizer_model=vectorizer,
        ctfidf_model=ClassTfidfTransformer(reduce_frequent_words=True),
        min_topic_size=mts,
        calculate_probabilities=False,
        verbose=False,
    )
    print("토픽 추출 중…")
    topics, _ = topic_model.fit_transform(tokens, embeddings=emb)
    cd["토픽"] = topics

    info = topic_model.get_topic_info()
    n_topic = len(info[info.Topic != -1])
    n_out = int((cd["토픽"] == -1).sum())
    print(f"토픽 {n_topic}개 · 미분류 {n_out}건 ({n_out/len(cd)*100:.1f}%)")

    # ── 토픽 이름 (상위 6개 어휘) ──
    names = {}
    for t in info.Topic:
        if t == -1:
            names[t] = "(미분류)"
            continue
        words = [w for w, _ in topic_model.get_topic(t)[:6]]
        names[t] = " · ".join(words)
    cd["토픽명"] = cd["토픽"].map(names)

    # ── 시트 ① 토픽 목록 ──
    rows = []
    for t in info.Topic:
        sub = cd[cd["토픽"] == t]
        if len(sub) == 0:
            continue
        top = topic_model.get_topic(t)[:10] if t != -1 else []
        rows.append({
            "토픽": t, "문서수": len(sub),
            "비중": round(len(sub) / len(cd), 4),
            "상위어휘": ", ".join(w for w, _ in top),
            "금융위": int((sub["기관"] == "금융위").sum()),
            "금감원": int((sub["기관"] == "금감원").sum()),
            "금감원비율": round((sub["기관"] == "금감원").mean(), 3),
            "대표문서1": sub.iloc[0]["제목"][:70],
            "대표문서2": sub.iloc[1]["제목"][:70] if len(sub) > 1 else "",
        })
    t_list = pd.DataFrame(rows).sort_values("문서수", ascending=False)

    # ── 시트 ② 문서별 배정 ──
    t_doc = cd[["기관", "번호", "등록일", "연월", "담당부서", "제목",
                "토픽", "토픽명", "본문_글자수"]].copy()

    # ── 시트 ③ 토픽 × 연월 ──
    t_time = pd.crosstab(cd["토픽명"], cd["연월"])

    # ── 시트 ④ 토픽 × 기관 ──
    t_ag = pd.crosstab(cd["토픽명"], cd["기관"])
    t_ag["합계"] = t_ag.sum(axis=1)
    t_ag["금감원비율"] = (t_ag.get("금감원", 0) / t_ag["합계"]).round(3)

    # ── 시트 ⑤ 토픽 × 방향 (직교성 증명, §2-4 ④) ──
    #   AI 초벌 라벨이 있으면 붙인다. 없으면 건너뛴다.
    t_dir = None
    gold = Path(__file__).resolve().parent / "_gold" / "골드_2차_본문.xlsx"
    if gold.exists():
        try:
            g = pd.read_excel(gold, sheet_name="코딩")
            g = g.rename(columns={"방향": "_방향"})
            key = ["기관", "번호"]
            g["번호"] = g["번호"].astype(str) if "번호" in g else None
            if "번호" not in g.columns:
                # 골드 시트에 번호가 없으면 제목으로 매칭
                mm = cd.merge(g[["제목", "_방향"]], on="제목", how="inner")
            else:
                cd["번호"] = cd["번호"].astype(str)
                mm = cd.merge(g[key + ["_방향"]], on=key, how="inner")
            mm = mm[mm["_방향"].notna()]
            if len(mm):
                t_dir = pd.crosstab(mm["토픽명"], mm["_방향"])
                t_dir["합계"] = t_dir.sum(axis=1)
                print(f"토픽 × 방향 교차표: {len(mm)}건 매칭")
        except Exception as e:
            print(f"  (방향 교차표 생략: {e})")

    # ── 저장 ──
    xls = OUT / "토픽_상세.xlsx"
    with pd.ExcelWriter(xls, engine="openpyxl") as xw:
        t_list.to_excel(xw, sheet_name="1_토픽목록", index=False)
        t_doc.to_excel(xw, sheet_name="2_문서배정", index=False)
        t_time.to_excel(xw, sheet_name="3_토픽×연월")
        t_ag.to_excel(xw, sheet_name="4_토픽×기관")
        if t_dir is not None:
            t_dir.to_excel(xw, sheet_name="5_토픽×방향")

    cd[["기관", "번호", "토픽", "토픽명"]].to_parquet(
        OUT / "doc_topics.parquet", index=False)

    # ── 그림 ──
    top20 = t_list[t_list["토픽"] != -1].head(20).iloc[::-1]
    fig, ax = plt.subplots(figsize=(11, 8))
    y = np.arange(len(top20))
    ax.barh(y, top20["금융위"], color="#f0883e", label="금융위")
    ax.barh(y, top20["금감원"], left=top20["금융위"],
            color="#3fb950", label="금감원")
    ax.set_yticks(y)
    ax.set_yticklabels([f"{r.토픽:>3} {r.상위어휘[:38]}"
                        for r in top20.itertuples()], fontsize=8)
    ax.set_xlabel("문서 수")
    ax.set_title(f"토픽 상위 20 · 기관 구성  (min_topic_size={mts}, "
                 f"토픽 {n_topic}개, 미분류 {n_out}건)", fontsize=11)
    ax.legend()
    fig.tight_layout()
    fig.savefig(FIG / "tp1_토픽분포.png", dpi=140, bbox_inches="tight")
    plt.close(fig)

    print(f"\n엑셀: {xls}")
    print(f"그림: {FIG / 'tp1_토픽분포.png'}")
    print(f"\n[토픽 상위 15]")
    for r in t_list[t_list["토픽"] != -1].head(15).itertuples():
        print(f"  #{r.토픽:>3} {r.문서수:>3}건 (금감원 {r.금감원비율:.0%})  "
              f"{r.상위어휘[:60]}")


if __name__ == "__main__":
    main()
