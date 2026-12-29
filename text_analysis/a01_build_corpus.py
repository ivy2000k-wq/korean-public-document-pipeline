# -*- coding: utf-8 -*-
# [공개판] 보안 마스킹: 가리거나 대체한 항목은 개인 폴더 경로.
# API 키와 비밀번호는 코드에 두지 않고, 수집한 자료와 분석 결과도 이 저장소에 넣지 않았다.
"""
a01 · 문서 단위 코퍼스 구축
===========================
설계 근거: 현저성_분석계획.md §4 (텍스트 준비)

하는 일
  ① 첨부 단위 txt (2,432개) → 게시글 단위 문서 (950개) 로 통합
       붙임1 (HWP/HWPX)  = 보도자료 본문   → 채택
       붙임2 (PDF 사본)  = 같은 내용       → 버림 (어절 경계 손상)
       붙임3 이상        = 별첨 자료       → 분리 보관
  ② 앞뒤 정형 블록 절단
       앞  : 보도자료 / 보도시점 / 배포 블록
       뒤  : 담당부서 / 책임자 / 담당자 연락처 블록  (실측 254/400이 뒤쪽)
  ③ 절단 성공 여부를 플래그로 남기고 실패율을 보고
       조용히 통과시키면 그 문서만 기관명·부서명이 남아 규제 점수가 부풀려진다

산출
  corpus.parquet        게시글 단위 문서 (본문)
  corpus_attach.parquet 별첨 (민감도 분석용)
  a01_report.txt        통계 · 절단 실패 목록
"""
from __future__ import annotations

import csv
import io
import re
import sys
import unicodedata
from collections import Counter, defaultdict
from datetime import date
from pathlib import Path

import pandas as pd

SRC = Path("data/press_raw")
TXT = Path("data/press_text")
OUT = Path(__file__).resolve().parent / "_out"
OUT.mkdir(exist_ok=True)

HWP_FAMILY = {"hwp", "hwpx"}

# ─────────────────────────────────────────────────────────────────────────────
# 앞뒤 블록 절단
# ─────────────────────────────────────────────────────────────────────────────

_PHONE = re.compile(r"\(?0\d{1,2}[-‑–)]\s?\d{3,4}[-‑–]\d{4}\)?")

# 머리말 블록을 이루는 줄의 어휘. 정규식 한 방으로 잡으려 하면
# 비탐욕 매칭이 첫 날짜에서 멈춰 「배포 + 날짜」가 남는다(실측).
# 줄 단위로 훑으며 머리말 어휘·날짜·짧은 줄이 이어지는 동안만 소비한다.
_HEAD_KEY = re.compile(
    r"^(?:"
    r"광부|보\s*도\s*(?:참고\s*)?자\s*료|보도\s*시점|보도\s*일시|"
    r"배\s*포(?:\s*시|\s*일시)?|즉시|조간|석간|엠바고|보도\s*협조|ㄴ|"
    # ↓ 1998~2003년(HWP3) 양식. 실측 예:
    #   「이 자료는 2월 일 ( )간부터 / 취급하여 주시기 바랍니다」
    #   「금감위('99.11.12) 의결안건」 · 「작성부서」
    r"이\s*자료는.*|.*취급하여\s*주시기.*|.*보도하여\s*주시기.*|"
    r"작\s*성\s*부\s*서|금감위\s*\(.*\)\s*의결안건|의\s*결\s*안\s*건|"
    r"참\s*고\s*자\s*료|해\s*명\s*자\s*료|설\s*명\s*자\s*료"
    r")\s*$")

# 날짜·시각 줄. 요일 표기 (수)·(금) 때문에 문자 클래스로는 안 잡힌다.
_DATE_LINE = re.compile(
    r"\d{2,4}\s*[.\-]\s*\d{1,2}\s*[.\-]\s*\d{1,2}|"     # 2026.8.19 / ’26.7.7
    r"\d{1,2}\s*:\s*\d{2}")                              # 09:10

# 연락처 블록의 시작 표지
_TAIL_KEY = re.compile(r"^\s*(?:담\s*당\s*부\s*서|책\s*임\s*자|담\s*당\s*자|"
                       r"문\s*의(?:\s*처)?|담\s*당\s*과|<\s*총괄\s*>|<\s*공동\s*>)\s*$")

_MAX_HEAD_LINES = 14        # 이보다 길면 머리말이 아니라 본문이다

# ─────────────────────────────────────────────────────────────────────────────
# 기관명·부서명 마스킹
#
#   두 기관을 '같은' 토큰 <기관> 으로 바꾼다. 서로 다른 토큰으로 바꾸거나
#   한쪽만 바꾸면 기관 정체성이 그대로 남아 분류기가 그것을 학습한다.
#   실측: 「금융감독원」이 금감원 문서 61.6%, 「금융위원회」가 금융위 문서 57.9%에
#   등장하므로 기관 식별이 사실상 완벽해진다(타겟 누수).
#
#   「의결하였다」·「검사하였다」 같은 정당한 방향 신호는 그대로 남는다.
# ─────────────────────────────────────────────────────────────────────────────

_MASK_AGENCY = re.compile(
    r"금융위원회|금융감독원|금\s*감\s*원|금\s*융\s*위(?![원])|"
    r"증권선물위원회|증선위|금융정보분석원|FIU")

_MASK_DEPT: re.Pattern | None = None      # main() 에서 manifest 부서명으로 구성


def mask_entities(t: str) -> str:
    """기관명·부서명을 자리표시자로 치환."""
    t = _MASK_AGENCY.sub("<기관>", t)
    if _MASK_DEPT is not None:
        t = _MASK_DEPT.sub("<부서>", t)
    return t


_ENTITY = re.compile(r"&#(\d{2,7});|&([a-zA-Z]{2,8});")


def _clean_entities(t: str) -> str:
    """한글 TEXT 내보내기가 남긴 문자 참조를 정리한다.

    HWP3 변환분의 82%가 `&#56194;` 같은 참조를 포함한다(2015년분은 0%).
    대부분 한컴 전용 영역(서라게이트·PUA)의 글머리표라 문자로 되살릴 수 없다.
    되살릴 수 있는 것만 문자로 바꾸고 나머지는 공백으로 지운다 — 남겨두면
    형태소 분석기가 `56194` 를 숫자 토큰으로 집어삼킨다.
    """
    if "&" not in t:
        return t

    def rep(m):
        if m.group(1):
            cp = int(m.group(1))
            # 서라게이트(D800~DFFF)·PUA(E000~F8FF)는 복원 불가
            if 0xD800 <= cp <= 0xDFFF or 0xE000 <= cp <= 0xF8FF or cp > 0x10FFFF:
                return " "
            try:
                ch = chr(cp)
            except ValueError:
                return " "
            return ch if ch.isprintable() else " "
        return {"amp": "&", "lt": "<", "gt": ">", "quot": '"',
                "apos": "'", "nbsp": " "}.get(m.group(2), " ")

    return _ENTITY.sub(rep, t)


def _norm(s: str) -> str:
    """제목 대조용 정규화 — 공백·괄호·문장부호 제거."""
    s = unicodedata.normalize("NFC", s or "")
    s = re.sub(r"[\s]", "", s)
    s = re.sub(r"[「」｢｣<>〈〉《》\[\]（）()·・,，.\.\-–—‘’'\"“”…!?~]", "", s)
    return s


_TITLE_TAG = re.compile(
    r"^\s*(?:[\[(<【]\s*[^\]\)>】]{1,14}\s*[\]\)>】]\s*)+")


def _strip_title_tag(title: str) -> str:
    """제목 앞 분류 태그를 떼어낸다.

    manifest 제목에는 「[보도자료]」·「[보도참고]」·「[금융위]」 같은 태그가 붙지만
    본문 안의 제목 줄에는 없다. 태그를 그대로 두면 대조 키 12자가 태그로 채워져
    본문에서 영영 못 찾는다.

    실측: 절단 실패 8,987건 중 태그 제목이 39.4%인데 코퍼스 전체에서는 17.0% —
    2.3배 몰려 있다. 2016~2024년 실패율이 높은 주된 이유다.
    """
    return _TITLE_TAG.sub("", title or "").strip()


def _strip_head_by_title(t: str, title: str) -> tuple[str, str] | None:
    """제목 줄을 찾아 그 앞을 전부 잘라낸다.

    머리말 어휘를 열거하는 방식은 「배포시점」·「업무보고 시작 시」·
    「국무회의 직후」 같은 변형이 계속 나와 한계가 있다(실측 311건 실패).
    제목은 manifest에 있으므로 그것을 기준으로 삼는 편이 견고하다.
    연락처 블록이 앞에 오는 문서(금감원 형식)도 이 방식이면 함께 잘린다.
    """
    key = _norm(_strip_title_tag(title))[:12]
    if len(key) < 6:
        # 태그를 떼니 너무 짧아지면 원제목으로 한 번 더 시도한다
        key = _norm(title)[:12]
    if len(key) < 6:
        return None
    lines = t.split("\n")
    limit = max(1, int(len(lines) * 0.4))
    acc, pos = "", 0
    for i, ln in enumerate(lines[:limit]):
        # 제목이 두 줄로 쪼개진 경우가 흔하므로 누적해서 대조한다
        acc = (acc + _norm(ln))[-60:]
        if key in acc:
            return "\n".join(lines[i:]).lstrip("\n"), "\n".join(lines[:i])
    return None


def _strip_head(t: str) -> tuple[str, str]:
    """머리말 블록 제거 (어휘 기반 폴백). (본문, 제거된 머리말) 반환."""
    lines = t.split("\n")
    i = 0
    consumed_any = False
    while i < len(lines) and i < _MAX_HEAD_LINES:
        ln = lines[i].strip()
        if ln == "":
            i += 1
            continue
        # 머리말 어휘이거나, 짧으면서 날짜·시각을 담은 줄이면 소비한다.
        if len(ln) <= 40 and (_HEAD_KEY.match(ln) or _DATE_LINE.search(ln)):
            consumed_any = True
            i += 1
            continue
        break
    if not consumed_any:
        return t, ""
    # 소비한 마지막 줄이 날짜였는지 확인 — 날짜로 끝나야 머리말이 온전히 잘린 것
    head = "\n".join(lines[:i])
    return "\n".join(lines[i:]).lstrip("\n"), head


_CONTACT_KEY = re.compile(
    r"^[\s·․○□*·]*"
    r"(?:작\s*성\s*부\s*서|담\s*당\s*부\s*서|담\s*당\s*자|책\s*임\s*자|"
    r"배\s*포\s*일(?:시)?|보\s*도\s*일(?:시)?|문\s*의(?:\s*처)?|"
    r"담\s*당\s*팀|과\s*장|팀\s*장)")
_MAX_CONTACT_LINES = 26


def _strip_head_by_contact(t: str) -> tuple[str, str] | None:
    """연락처 블록이 앞에 오는 양식(2004~2012 금감원)을 구조로 잘라낸다.

    이 시기 문서는 머리말이 「작성부서 / 담당자 / 배포일 / 전화」로 길게 이어지고,
    제목이 본문에 그대로 없는 경우가 있어 제목 대조가 듣지 않는다(실측: 이 구간
    실패분의 82%가 제목 대조 실패). 표지 줄이 2개 이상이고 전화번호가 있으면
    그 블록의 마지막 줄까지를 머리말로 본다.

    본문이 300자 미만으로 남으면 잘못 자른 것으로 보고 포기한다 — 머리말 판정이
    본문을 먹어치우는 쪽이 남기는 쪽보다 해롭다.
    """
    lines = t.split("\n")
    last, marks, phones = -1, 0, 0
    for i, ln in enumerate(lines[:_MAX_CONTACT_LINES]):
        st = ln.strip()
        if not st:
            continue
        if _CONTACT_KEY.match(st):
            marks += 1
            last = i
        if _PHONE.search(st) or re.search(r"\d{3,4}[-‐-―]\d{4}", st):
            phones += 1
            last = max(last, i)
    if marks < 2 or phones < 1 or last < 0:
        return None
    body = "\n".join(lines[last + 1:]).lstrip("\n")
    if len(body.strip()) < 300:
        return None
    return body, "\n".join(lines[:last + 1])


def _strip_tail(t: str) -> tuple[str, int]:
    """연락처 블록 제거. (본문, 제거 길이) 반환.

    판정: 문서 뒤쪽 30% 이후에 표지 줄이 있고, 그 뒤로 전화번호가 2개 이상.
    전화번호를 요구하는 이유는 본문 중의 '담당자' 언급과 구분하기 위해서다.
    """
    lines = t.split("\n")
    starts, pos = [], 0
    for ln in lines:
        starts.append(pos)
        pos += len(ln) + 1
    floor = int(len(t) * 0.30)

    for idx, ln in enumerate(lines):
        if starts[idx] < floor:
            continue
        if not _TAIL_KEY.match(ln):
            continue
        rest = t[starts[idx]:]
        if len(_PHONE.findall(rest)) >= 2:
            return t[:starts[idx]].rstrip(), len(rest)
    return t, 0


def strip_blocks(text: str, title: str = "") -> tuple[str, dict]:
    """앞뒤 정형 블록 제거. (본문, 진단정보) 반환.

    앞은 제목 매칭을 1순위로, 어휘 스캔을 폴백으로 쓴다.
    """
    method = "none"
    r = _strip_head_by_title(text, title) if title else None
    if r is not None:
        t, head = r
        method = "title"
    else:
        # 2004~2012 금감원 양식 — 연락처 블록이 앞에 오고 제목이 본문에 없다
        r2 = _strip_head_by_contact(text)
        if r2 is not None:
            t, head = r2
            method = "contact"
        else:
            t, head = _strip_head(text)
            method = "vocab" if head else "none"
    head_ok = bool(head)
    head_full = method in ("title", "contact") or bool(
        _DATE_LINE.search(head or ""))

    t2, tail_len = _strip_tail(t)
    has_tail_block = tail_len > 0

    # 연락처 블록이 애초에 없는 문서와 절단 실패를 구분한다
    tail_exists = has_tail_block or (
        len(_PHONE.findall(t[int(len(t) * 0.5):])) >= 2)

    return t2.strip(), {
        "head_cut": len(head), "tail_cut": tail_len,
        "head_ok": head_ok, "head_full": head_full,
        "tail_ok": has_tail_block, "tail_exists": tail_exists,
        "head_raw": head[:400], "head_method": method,
    }


# ─────────────────────────────────────────────────────────────────────────────

def load_manifest() -> pd.DataFrame:
    """manifest 를 전부 읽어 합친다.

    기관별 2프로세스로 돌리면서 append 충돌을 피하려고 manifest_fsc.csv /
    manifest_fss.csv 로 나뉘었다. manifest.csv 하나만 읽으면 오늘 수집분
    대부분이 빠진다 — 에러 없이 코퍼스만 작아지는 유형이라 눈에 안 띈다.
    깨진 원본·구헤더 백업은 이름으로 제외한다.
    """
    files = sorted(f for f in SRC.glob("manifest*.csv")
                   if "깨진원본" not in f.name and "구헤더" not in f.name)
    rows, seen = [], set()
    for f in files:
        n0 = len(rows)
        for r in csv.DictReader(io.open(f, encoding="utf-8-sig")):
            key = (r.get("기관"), r.get("번호"), r.get("첨부순번"))
            if key in seen:          # 같은 첨부가 두 파일에 있으면 첫 것만
                continue
            seen.add(key)
            rows.append(r)
        print(f"  {f.name}: +{len(rows)-n0:,}행")
    df = pd.DataFrame([r for r in rows if r["상태"] == "ok"])
    df["첨부순번"] = df["첨부순번"].astype(int)
    df["바이트수"] = pd.to_numeric(df["바이트수"], errors="coerce")
    return df


def txt_path_for(row) -> Path | None:
    """manifest 행 → 파싱된 txt 경로."""
    saved = Path(row["저장경로"])            # 예: 금감원\2026\20233_….hwp
    p = TXT / saved.parent / (saved.stem + ".txt")
    return p if p.exists() else None


# 별첨 표지. 「참고」는 넣지 않는다 — 「(금융위 보도참고  5.26일)」이
# 오탐으로 걸려 실제 보도자료가 별첨으로 분류됐다(실측 4건).
_ATTACH_MARK = re.compile(r"별\s*첨|붙\s*임|첨\s*부|별\s*지")
# 본문 표지
_BODY_MARK = re.compile(r"보도\s*자료|보도\s*참고")


def is_hwp_like(ext_real: str, ext_decl: str) -> bool:
    """HWP 계열인가.

    확장자가 .hwp 인데 매직바이트가 PK 인 파일은 HWPX 를 잘못 이름 붙인 것이다.
    실제확장자만 보면 'zip' 이라 HWP 계열에서 빠지고, 그 게시글이 통째로
    '본문 없음'이 된다(실측 4건). 선언 확장자를 함께 봐서 가른다.
    """
    er = (ext_real or "").lower()
    ed = (ext_decl or "").lower()
    if er in HWP_FAMILY:
        return True
    if er == "zip" and ed in ("hwp", "hwpx", ""):
        return True          # HWPX 오표기
    return False


def classify_attachment(name: str, ext_real: str, ext_decl: str) -> str:
    """본문 / 사본 / 별첨 판정."""
    n = name or ""
    if not is_hwp_like(ext_real, ext_decl):
        return "사본"                       # pdf·진짜 zip 등
    if _ATTACH_MARK.search(n):
        return "별첨"
    return "본문"


def main():
    log = []
    def p(*a):
        s = " ".join(str(x) for x in a)
        print(s, flush=True)
        log.append(s)

    df = load_manifest()
    p(f"manifest 첨부 행 {len(df)} · 게시글 {df.groupby(['기관','번호']).ngroups}")

    # ── 첨부 역할 판정 ──
    df["역할"] = [classify_attachment(r["원본파일명"], r["실제확장자"],
                                     r.get("선언확장자", ""))
                 for _, r in df.iterrows()]
    p(f"\n첨부 역할: {dict(Counter(df['역할']))}")

    # ── 기관명·부서명 마스킹 사전 (§4-3, §5-5) ──
    # 두 기관을 '같은' 토큰으로 바꾸는 것이 핵심이다.
    # 서로 다른 토큰으로 바꾸면 분류기가 기관 정체성을 그대로 학습해
    # "금감원 문서를 금감원으로 분류했더니 금감원이 규제적이더라"가 된다.
    depts = set()
    for v in df["담당부서_원본"].fillna(""):
        for d in re.split(r"[/+]", v):
            d = d.strip()
            if len(d) >= 2:
                depts.add(d)
    p(f"마스킹 대상 부서명 {len(depts)}개")
    global _MASK_DEPT
    _MASK_DEPT = re.compile("|".join(re.escape(d) for d in
                                     sorted(depts, key=len, reverse=True)))

    # ── 게시글별 본문 선택 ──
    docs, attaches, no_body = [], [], []
    for (ag, no), g in df.groupby(["기관", "번호"], sort=False):
        g = g.sort_values("첨부순번")
        body_rows = g[g["역할"] == "본문"]
        body, body_src = None, ""
        if len(body_rows):
            # 파일명에 「보도자료/보도참고」 표지가 있으면 그것을 우선한다.
            marked = body_rows[body_rows["원본파일명"].fillna("").str.contains(
                _BODY_MARK, regex=True)]
            pick = marked if len(marked) else body_rows
            body = pick.loc[pick["바이트수"].idxmax()]
            body_src = "표지" if len(marked) else "최대"
        else:
            # 본문 표지가 없고 별첨만 있는 경우 — 별첨 중 가장 큰 것을 본문으로.
            # 실측: 금융위 14993 처럼 붙임1이 [별첨], 붙임3이 (보도참고)인 배치가 있다.
            alt = g[g["역할"] == "별첨"]
            if len(alt):
                body = alt.loc[alt["바이트수"].idxmax()]
                body_src = "별첨대체"

        meta = g.iloc[0]
        base = {
            "기관": ag, "번호": no, "게시글ID": meta["게시글ID"],
            "등록일": meta["등록일"], "연도": meta["연도"], "월": meta["월"],
            "주차_ISO": meta["주차_ISO"],
            "담당부서": meta["담당부서_원본"], "부서_수": meta["부서_수"],
            "담당팀": meta.get("담당팀", ""), "제목": meta["제목"],
            "상세URL": meta["상세URL"], "조회수": meta["조회수"],
            "중복그룹ID": meta.get("중복그룹ID", ""),
            "첨부총수": len(g),
        }

        if body is None:
            no_body.append((ag, no, meta["제목"][:50]))
            continue

        tp = txt_path_for(body)
        if tp is None:
            no_body.append((ag, no, "txt 없음: " + meta["제목"][:40]))
            continue

        raw = _clean_entities(tp.read_text(encoding="utf-8"))
        body_text, info = strip_blocks(raw, meta["제목"])
        docs.append({**base,
                     "원본파일명": body["원본파일명"],
                     "실제확장자": body["실제확장자"],
                     "원문_글자수": len(raw),
                     "본문": unicodedata.normalize("NFC", body_text),
                     "본문_마스킹": mask_entities(
                         unicodedata.normalize("NFC", body_text)),
                     "본문_글자수": len(body_text),
                     "본문선택": body_src,
                     "머리말": info["head_raw"][:400],
                     "앞절단": info["head_ok"], "앞절단_완전": info["head_full"],
                     "앞절단_방식": info["head_method"],
                     "뒤절단": info["tail_ok"], "뒤블록_존재": info["tail_exists"],
                     "앞절단_길이": info["head_cut"], "뒤절단_길이": info["tail_cut"]})

        used = body["첨부순번"] if body is not None else -1
        for _, r in g[(g["역할"] == "별첨") & (g["첨부순번"] != used)].iterrows():
            ap = txt_path_for(r)
            if ap is None:
                continue
            at = _clean_entities(ap.read_text(encoding="utf-8"))
            attaches.append({**base, "첨부순번": r["첨부순번"],
                             "원본파일명": r["원본파일명"],
                             "본문": unicodedata.normalize("NFC", at),
                             "본문_글자수": len(at)})

    cd = pd.DataFrame(docs)
    ca = pd.DataFrame(attaches)

    p(f"\n문서 {len(cd)}건 · 별첨 {len(ca)}건 · 본문 없음 {len(no_body)}건")
    if no_body:
        p("  본문 없는 게시글:")
        for ag, no, t in no_body[:10]:
            p(f"    {ag} {no} {t}")

    # ── 절단 성과 ──
    p(f"\n[절단 성과]")
    p(f"  앞 블록 발견 {cd['앞절단'].sum()}/{len(cd)} "
      f"({cd['앞절단'].mean()*100:.1f}%) · 날짜까지 온전 절단 "
      f"{cd['앞절단_완전'].sum()} ({cd['앞절단_완전'].mean()*100:.1f}%)")
    _has = int(cd['뒤블록_존재'].sum())
    p(f"  뒤 블록 존재 {_has}/{len(cd)} · 절단 성공 {cd['뒤절단'].sum()} "
      f"({cd['뒤절단'].sum()/max(1,_has)*100:.1f}% of 존재)")
    p(f"  앞절단 방식: {dict(Counter(cd['앞절단_방식']))}")
    p(f"  평균 제거량: 앞 {cd['앞절단_길이'].mean():.0f}자 · "
      f"뒤 {cd['뒤절단_길이'].mean():.0f}자")
    p(f"  원문 중앙 {cd['원문_글자수'].median():.0f}자 → "
      f"본문 중앙 {cd['본문_글자수'].median():.0f}자")

    p(f"  본문 선택 방식: {dict(Counter(cd['본문선택']))}")

    p("")
    p("[마스킹 효과] 기관명·부서명 → <기관>/<부서>")
    for w in ("금융감독원", "금융위원회"):
        a = int(cd["본문"].str.contains(w, regex=False).sum())
        b = int(cd["본문_마스킹"].str.contains(w, regex=False).sum())
        p(f"  {w!r}: 원문 {a}건 → 마스킹 후 {b}건")
    p(f"  <기관> 치환 {int(cd['본문_마스킹'].str.contains('<기관>').sum())}건 · "
      f"<부서> 치환 {int(cd['본문_마스킹'].str.contains('<부서>').sum())}건")

    # ── 오염 잔존 검사 (계획서 §3-2) ──
    p(f"\n[오염 잔존 검사] 절단 후에도 남아 있으면 규제 점수가 부풀려진다")
    for w in ("금융감독원", "금융위원회", "담당부서", "책임자", "담당자", "배포"):
        n = cd["본문"].str.contains(w, regex=False).sum()
        p(f"  '{w}' 포함 문서 {n}/{len(cd)} ({n/len(cd)*100:.1f}%)")

    cd.to_parquet(OUT / "corpus.parquet", index=False)
    if len(ca):
        ca.to_parquet(OUT / "corpus_attach.parquet", index=False)
    (OUT / "a01_report.txt").write_text("\n".join(log), encoding="utf-8")

    # 절단 실패 표본 저장 — 사람이 눈으로 확인할 것
    fail = cd[~cd["앞절단_완전"] | (cd["뒤블록_존재"] & ~cd["뒤절단"])]
    if len(fail):
        fail[["기관", "번호", "등록일", "제목", "앞절단", "앞절단_완전",
              "뒤블록_존재", "뒤절단", "원문_글자수", "본문_글자수"]].to_csv(
            OUT / "a01_절단실패.csv", index=False, encoding="utf-8-sig")
        p(f"\n절단 실패 {len(fail)}건 → a01_절단실패.csv")

    p(f"\n산출: {OUT}")


if __name__ == "__main__":
    main()
