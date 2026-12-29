# -*- coding: utf-8 -*-
# [공개판] 보안 마스킹: 가리거나 대체한 항목은 개인 폴더 경로.
# API 키와 비밀번호는 코드에 두지 않고, 수집한 자료와 분석 결과도 이 저장소에 넣지 않았다.
"""
금융위원회 · 금융감독원 보도자료 수집기
=======================================
설계 근거: 금융보도자료_수집계획.md

핵심 원칙
  1. 전수성  — 현저성은 비율이므로 결측이 곧 결과 왜곡. 번호 연속성으로 검증한다.
  2. 대칭성  — 두 기관을 동일 규칙으로 수집한다. 수집률 차이 자체가 교란이 된다.
  3. 무결성  — 완료 판정은 파일 존재가 아니라 명시적 상태 레코드(SQLite)로 한다.
  4. 정직성  — 파싱 실패를 기본값으로 메우지 않는다. 미확정은 미확정으로 남긴다.

사용법
  python press_crawler.py --probe              # 1페이지만 파싱해 출력 (다운로드 없음)
  python press_crawler.py --year 2026          # 2026년 전량 수집
  python press_crawler.py --year 2026 --agency fsc
  python press_crawler.py --year 2026 --no-attach   # 메타·본문만 (경량)
"""
from __future__ import annotations

import argparse
import csv
import hashlib
import io
import os
import re
import sqlite3
import sys
import time
import unicodedata
from datetime import date, datetime
from pathlib import Path
from urllib.parse import unquote, urljoin

import requests
from bs4 import BeautifulSoup

# ─────────────────────────────────────────────────────────────────────────────
# 설정
# ─────────────────────────────────────────────────────────────────────────────

ROOT = Path("data/press_raw")

REQUEST_INTERVAL = 0.8          # 초. 공공기관 서버. 0.5 미만으로 내리지 말 것
BACKOFF_INTERVAL = 1.2          # 서버가 싫은 티를 내면 이 값으로 물러선다
BACKOFF_MIN_INTERVAL = 0.5      # --delay 하한. 이보다 낮게는 못 준다
TIMEOUT = 60
MAX_RETRY = 3
RETRY_BACKOFF = [5, 15, 40]

UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36")

AGENCIES = {
    "fsc": {
        "label": "금융위",
        "base": "https://www.fsc.go.kr",
        "list": "https://www.fsc.go.kr/no010101?curPage={page}",
        "max_page": 1529,
    },
    "fss": {
        "label": "금감원",
        "base": "https://www.fss.or.kr",
        "list": ("https://www.fss.or.kr/fss/bbs/B0000188/list.do"
                 "?menuNo=200218&bbsId=&cl1Cd=&pageIndex={page}"),
        "max_page": 2079,
    },
}

MANIFEST_COLS = [
    "기관", "번호", "게시글ID", "등록일", "본문_배포일시", "날짜_정본", "날짜_출처",
    "연도", "월", "주차_ISO",
    "담당부서_원본", "담당부서_정규화", "부서_수", "담당팀", "담당자", "연락처", "문의",
    "제목", "상세URL", "조회수",
    "첨부순번", "첨부총수", "첨부URL", "원본파일명", "저장파일명", "저장경로",
    "sha256", "바이트수", "선언확장자", "실제확장자", "중복그룹ID",
    "본문파일", "본문_글자수",
    "본문출처포맷", "예외코드", "판정자", "판정시각", "판정메모",
    "상태", "실패사유", "수집시각",
]

# 포맷 일관성 (계획서 §12)
#   1998~2026 내내 존재하는 유일한 공통 포맷이 HWP다. PDF는 절반의 기간에만 있다.
#   포맷이 시기에 따라 갈리면 추출 텍스트의 성격이 2011년을 경계로 계단식으로 바뀌고,
#   개입(2008·2015)과 무관한 인공 단절이 시계열에 들어온다.
HWP_FAMILY = {"hwp", "hwpx"}

NA = "NA_확인필요"          # 파싱 실패. 빈 문자열("")과 반드시 구분한다.

# ─────────────────────────────────────────────────────────────────────────────
# 파일명 정규화
# ─────────────────────────────────────────────────────────────────────────────

_FORBIDDEN = r'\\/:*?"<>|'
_CTRL = "".join(chr(c) for c in range(32))

# Windows 예약어. 확장자가 붙어도 예약되므로 stem 기준으로 판정한다.
_RESERVED = {
    "CON", "PRN", "AUX", "NUL",
    *(f"COM{i}" for i in range(1, 10)),
    *(f"LPT{i}" for i in range(1, 10)),
}


def clean_component(s: str, limit: int | None = None) -> str:
    """파일명 구성요소 1개를 Windows 안전 문자열로.

    계획서 §6의 순서를 그대로 따른다. 순서가 바뀌면 결과가 달라진다.
    """
    if not s:
        return ""
    # ① NFC 정규화 — NFD면 문자열 비교·엑셀 조인이 전부 어긋난다
    s = unicodedata.normalize("NFC", s)
    # ② 경로 구분자 → +
    s = s.replace("/", "+").replace("\\", "+")
    # ③ 금지문자·제어문자 제거
    s = s.translate({ord(c): None for c in _FORBIDDEN + _CTRL})
    # ④ 연속 공백 축약, 앞뒤 공백·마침표 제거
    s = re.sub(r"\s+", " ", s).strip()
    s = s.strip(". ")
    # ⑤ 길이 제한
    if limit and len(s) > limit:
        s = s[:limit].strip(". ")
    if s.upper() in _RESERVED:
        s = s + "_"
    return s


def build_filename(no: str, ymd: str, dept: str, title: str,
                   ext: str, seq: int, total: int,
                   title_limit: int = 60) -> str:
    """{번호}_{YYYY-MM-DD}_{담당부서}_{제목}[_붙임{n}].{확장자}"""
    parts = [
        clean_component(no) or "NA",
        clean_component(ymd) or "NA",
        clean_component(dept, 60) or "부서미상",
        clean_component(title, title_limit) or "제목없음",
    ]
    stem = "_".join(parts)
    if total > 1:
        stem += f"_붙임{seq}"
    if not ext.startswith("."):
        ext = "." + ext if ext else ""
    return stem + ext


def fit_path(directory: Path, filename: str, limit: int = 250) -> str:
    """전체 경로가 limit을 넘으면 제목 부분을 더 줄인다. 확장자는 보존."""
    full = len(str(directory)) + 1 + len(filename)
    if full <= limit:
        return filename
    stem, ext = os.path.splitext(filename)
    over = full - limit
    keep = max(20, len(stem) - over)
    return stem[:keep].strip(". ") + ext


def unique_path(directory: Path, filename: str) -> Path:
    """이미 존재하면 _dup{n}. 조용한 덮어쓰기를 만들지 않는다."""
    p = directory / filename
    if not p.exists():
        return p
    stem, ext = os.path.splitext(filename)
    for i in range(1, 1000):
        cand = directory / f"{stem}_dup{i}{ext}"
        if not cand.exists():
            return cand
    raise RuntimeError(f"파일명 충돌 해소 실패: {filename}")


# ─────────────────────────────────────────────────────────────────────────────
# Content-Disposition 디코딩
# ─────────────────────────────────────────────────────────────────────────────

_HANGUL = re.compile(r"[가-힣]")


def _hangul_ratio(s: str) -> float:
    if not s:
        return 0.0
    return len(_HANGUL.findall(s)) / len(s)


def decode_disposition(cd: str) -> str:
    """Content-Disposition에서 파일명 복원.

    ① filename*= (RFC 5987)
    ② filename= 를 UTF-8 → CP949 → latin-1 재해석 후 CP949 순으로 시도,
       한글 음절 비율이 가장 높은 결과를 채택
    """
    if not cd:
        return ""

    m = re.search(r"filename\*\s*=\s*([^;]+)", cd, re.I)
    if m:
        v = m.group(1).strip().strip('"')
        if "''" in v:
            enc, _, raw = v.partition("''")
            try:
                return unquote(raw, encoding=enc.strip() or "utf-8", errors="strict")
            except Exception:
                pass
        try:
            return unquote(v, encoding="utf-8", errors="strict")
        except Exception:
            pass

    m = re.search(r'filename\s*=\s*"?([^";]+)"?', cd, re.I)
    if not m:
        return ""
    raw = m.group(1).strip()
    if "%" in raw:
        for enc in ("utf-8", "cp949"):
            try:
                cand = unquote(raw, encoding=enc, errors="strict")
                if _hangul_ratio(cand) > 0:
                    return cand
            except Exception:
                continue

    candidates = [raw]
    try:
        b = raw.encode("latin-1", errors="strict")
        for enc in ("utf-8", "cp949", "euc-kr"):
            try:
                candidates.append(b.decode(enc))
            except Exception:
                pass
    except Exception:
        pass

    best = max(candidates, key=_hangul_ratio)
    # 한글이 전혀 없으면 원문 유지 (영문 파일명일 수 있다)
    return best if _hangul_ratio(best) > 0 else raw


# ─────────────────────────────────────────────────────────────────────────────
# 매직바이트 — 선언 확장자를 믿지 않는다
# ─────────────────────────────────────────────────────────────────────────────

def sniff_ext(head: bytes, declared: str) -> str:
    d = (declared or "").lower().lstrip(".")
    if head.startswith(b"\xd0\xcf\x11\xe0"):
        # OLE 컨테이너: HWP 5.x / DOC / XLS 공통
        return d if d in ("hwp", "doc", "xls", "ppt") else "hwp"
    if head.startswith(b"PK\x03\x04"):
        return d if d in ("hwpx", "docx", "xlsx", "pptx", "zip") else "zip"
    if head.startswith(b"%PDF"):
        return "pdf"
    if head.startswith(b"{\\rt"):
        return "rtf"
    if head.startswith(b"\x89PNG"):
        return "png"
    if head.startswith(b"\xff\xd8\xff"):
        return "jpg"
    if head.startswith(b"HWP Document File"):
        return "hwp"
    return d or "bin"


# ─────────────────────────────────────────────────────────────────────────────
# 상태 DB — 완료 판정의 유일한 근거
# ─────────────────────────────────────────────────────────────────────────────

# ─────────────────────────────────────────────────────────────────────────────
# 파일명 헤더 역파싱
#
#   파일명 = {번호}_{YYYY-MM-DD}_{부서}_{제목}[_붙임n][_dupN].{확장자}
#
#   앞 두 칸(번호·날짜)만 읽는다. 부서·제목에는 밑줄이 들어갈 수 있어
#   전체를 되짚으면 모호해지지만, **헤더 두 칸은 형식이 고정이라 항상 안전하다.**
#   이것이 "파일명이 곧 원장(ledger)"이 성립하는 근거다.
# ─────────────────────────────────────────────────────────────────────────────

_HEADER_RE = re.compile(r"^(\d+)_(\d{4}-\d{2}-\d{2})_")


def parse_filename_header(name: str) -> tuple[str, str] | None:
    """파일명에서 (번호, 등록일)을 복원. 규약에 안 맞으면 None."""
    m = _HEADER_RE.match(name)
    return (m.group(1), m.group(2)) if m else None


class State:
    def __init__(self, path: Path):
        # timeout: 기관별 2프로세스가 같은 DB 를 쓸 때 잠금 대기
        self.con = sqlite3.connect(str(path), timeout=30)
        # WAL — 읽기와 쓰기가 서로를 막지 않는다. 동시 실행의 전제.
        try:
            self.con.execute("PRAGMA journal_mode=WAL")
            self.con.execute("PRAGMA busy_timeout=30000")
        except Exception:
            pass
        self.con.execute("""
            CREATE TABLE IF NOT EXISTS item (
                agency TEXT, no TEXT, seq INTEGER,
                status TEXT, bytes INTEGER, sha256 TEXT, path TEXT, ts TEXT,
                PRIMARY KEY (agency, no, seq)
            )""")
        self.con.execute("""
            CREATE TABLE IF NOT EXISTS post (
                agency TEXT, no TEXT, status TEXT, ts TEXT,
                PRIMARY KEY (agency, no)
            )""")
        # 진척도의 분모. 목록에서 확인된 '있어야 할' 게시글 번호.
        # 번호가 연속이므로 이 표가 곧 결번 검사의 기준표이기도 하다.
        self.con.execute("""
            CREATE TABLE IF NOT EXISTS target (
                agency TEXT, year INTEGER, no TEXT, reg TEXT, n_att INTEGER,
                PRIMARY KEY (agency, no)
            )""")
        self.con.commit()

    def add_target(self, agency, year, no, reg, n_att):
        self.con.execute("INSERT OR REPLACE INTO target VALUES (?,?,?,?,?)",
                         (agency, int(year), str(no), reg, int(n_att)))
        self.con.commit()

    def targets(self, agency=None, year=None) -> list[tuple]:
        q = "SELECT agency, year, no, reg, n_att FROM target WHERE 1=1"
        p = []
        if agency:
            q += " AND agency=?"; p.append(agency)
        if year:
            q += " AND year=?"; p.append(int(year))
        return self.con.execute(q, p).fetchall()

    def done_item(self, agency, no, seq) -> bool:
        r = self.con.execute(
            "SELECT status, bytes FROM item WHERE agency=? AND no=? AND seq=?",
            (agency, str(no), seq)).fetchone()
        return bool(r and r[0] == "ok" and (r[1] or 0) > 0)

    def done_post(self, agency, no) -> bool:
        r = self.con.execute(
            "SELECT status FROM post WHERE agency=? AND no=?",
            (agency, str(no))).fetchone()
        return bool(r and r[0] == "ok")

    def mark_item(self, agency, no, seq, status, nbytes=0, sha="", path=""):
        self.con.execute(
            "INSERT OR REPLACE INTO item VALUES (?,?,?,?,?,?,?,?)",
            (agency, str(no), seq, status, nbytes, sha, path,
             datetime.now().isoformat(timespec="seconds")))
        self.con.commit()

    def mark_post(self, agency, no, status):
        self.con.execute(
            "INSERT OR REPLACE INTO post VALUES (?,?,?,?)",
            (agency, str(no), status,
             datetime.now().isoformat(timespec="seconds")))
        self.con.commit()


# ─────────────────────────────────────────────────────────────────────────────
# 수집기
# ─────────────────────────────────────────────────────────────────────────────

class Crawler:
    def __init__(self, root: Path, year: int, agencies: list[str],
                 fetch_attach: bool = True, fetch_body: bool = True,
                 hwp_only: bool = False,
                 interval: float = REQUEST_INTERVAL):
        self.root = root
        self.year = year
        self.agencies = agencies
        self.fetch_attach = fetch_attach
        self.fetch_body = fetch_body
        self.hwp_only = hwp_only

        self.s = requests.Session()
        self.s.headers.update({
            "User-Agent": UA,
            "Accept-Language": "ko-KR,ko;q=0.9",
            "Accept": ("text/html,application/xhtml+xml,application/xml;q=0.9,"
                       "image/avif,image/webp,*/*;q=0.8"),
        })

        root.mkdir(parents=True, exist_ok=True)
        (root / "_probe").mkdir(exist_ok=True)
        for a in AGENCIES.values():
            (root / a["label"]).mkdir(exist_ok=True)
            (root / "본문" / a["label"]).mkdir(parents=True, exist_ok=True)

        self.state = State(root / "state.db")
        # 기관별 2프로세스 동시 실행 시 같은 CSV 에 두 프로세스가 append 하면
        # 행이 섞일 수 있다. 단일 기관 모드면 파일을 분리하고 나중에 합친다.
        # (state.db 는 WAL + busy_timeout 으로 동시 쓰기가 안전하다.)
        self.manifest_path = (root / f"manifest_{agencies[0]}.csv"
                              if len(agencies) == 1 else root / "manifest.csv")
        self._init_manifest()

        self.log_path = root / f"crawl_log_{datetime.now():%y%m%d_%H%M%S}.txt"
        self.hash_seen: dict[str, str] = {}     # sha256 -> 중복그룹ID(첫 저장명)
        self.e1_posts: list[dict] = []          # HWP 없는 게시글 — 종료 시 명단 보고
        self.stats = {"posts": 0, "files_ok": 0, "files_fail": 0, "bytes": 0,
                      "body_ok": 0, "skipped": 0,
                      "url_only": 0, "url_only_bytes_saved": 0, "e1": 0}
        self.failures: list[tuple] = []

        # 적응형 간격 — 평소엔 self.interval, 서버가 거부 신호를 보내면
        # BACKOFF_INTERVAL 로 올리고 그 실행 동안 되돌리지 않는다.
        # 되돌리지 않는 이유: 차단은 즉시 풀리지 않고, 회복을 낙관해 다시
        # 조이면 같은 신호를 반복해서 받는다. 손실이 절감보다 크다.
        self.interval = interval
        self.throttled = False

    # ---------- 로그 ----------
    def log(self, msg: str):
        line = f"[{datetime.now():%H:%M:%S}] {msg}"
        print(line, flush=True)
        with io.open(self.log_path, "a", encoding="utf-8") as f:
            f.write(line + "\n")

    # ---------- manifest ----------
    def _init_manifest(self):
        """헤더가 현재 MANIFEST_COLS 와 다르면 즉시 알린다.

        실측 사고: 파일이 있으면 헤더를 쓰지 않는 구조라, 코드에 컬럼이
        추가된 뒤에도 옛 31열 헤더가 남아 41열 행이 그 아래에 쌓였다.
        읽는 쪽은 이름으로 매핑하므로 제목 자리에 담당자가 들어가는 식으로
        조용히 어긋난다. 에러가 안 나서 발견이 늦는 게 이 결함의 성질이다.
        """
        if not self.manifest_path.exists():
            with io.open(self.manifest_path, "w", encoding="utf-8-sig",
                         newline="") as f:
                csv.writer(f).writerow(MANIFEST_COLS)
            return
        try:
            with io.open(self.manifest_path, encoding="utf-8-sig",
                         newline="") as f:
                hdr = next(csv.reader(f), [])
        except Exception:
            return
        if hdr and hdr != MANIFEST_COLS:
            self.log(f"⚠ manifest 헤더 불일치 — 파일 {len(hdr)}열 / 코드 "
                     f"{len(MANIFEST_COLS)}열. 이대로 append 하면 컬럼이 "
                     f"어긋난다. 기존 파일을 옮기고 새로 만든다.")
            bak = self.manifest_path.with_name(
                f"{self.manifest_path.stem}_구헤더_"
                f"{datetime.now():%y%m%d_%H%M%S}.csv")
            self.manifest_path.rename(bak)
            self.log(f"   기존 파일 → {bak.name} (수동 병합 대상)")
            with io.open(self.manifest_path, "w", encoding="utf-8-sig",
                         newline="") as f:
                csv.writer(f).writerow(MANIFEST_COLS)

    def write_manifest(self, row: dict):
        with io.open(self.manifest_path, "a", encoding="utf-8-sig",
                     newline="") as f:
            csv.writer(f).writerow([row.get(c, "") for c in MANIFEST_COLS])

    # ---------- 적응형 백오프 ----------
    def back_off(self, reason: str):
        """서버 거부 신호 — 간격을 올리고 남은 실행 내내 유지한다.

        차단이 항상 403 으로 오지 않는다. HTTP 200 + 빈 목록으로 오는 경우가
        실측됐고(금융위 38건 조용한 누락), 그 경로가 가장 위험하다.
        """
        if self.throttled:
            return
        self.throttled = True
        old = self.interval
        self.interval = max(self.interval, BACKOFF_INTERVAL)
        self.log(f"⚠ 서버 거부 신호({reason}) — 요청 간격 "
                 f"{old}초 → {self.interval}초. 이 실행 동안 유지한다.")

    # ---------- 일시정지 ----------
    def wait_if_paused(self):
        """루트에 _PAUSE 파일이 있으면 사라질 때까지 멈춘다.

        GUI 가 프로세스를 죽이지 않고 세우기 위한 훅. 요청 직전에만 검사하므로
        진행 중인 다운로드는 끝까지 마치고 멈춘다 — 절단 파일이 안 생긴다.
        """
        flag = self.root / "_PAUSE"
        if not flag.exists():
            return
        self.log("⏸ 일시정지 — _PAUSE 파일이 사라지면 재개한다")
        t0 = time.time()
        while flag.exists():
            time.sleep(1.0)
        self.log(f"▶ 재개 ({time.time()-t0:.0f}초 정지)")

    # ---------- HTTP ----------
    def get(self, url: str, referer: str = "", stream: bool = False):
        self.wait_if_paused()
        headers = {"Referer": referer} if referer else {}
        last = None
        for attempt in range(MAX_RETRY):
            try:
                r = self.s.get(url, timeout=TIMEOUT, headers=headers,
                               stream=stream)
                time.sleep(self.interval)
                if r.status_code == 200:
                    return r
                if r.status_code in (429, 403, 503):
                    self.back_off(f"HTTP {r.status_code}")
                last = f"HTTP {r.status_code}"
            except Exception as e:
                last = f"{type(e).__name__}: {e}"
            if attempt < MAX_RETRY - 1:
                w = RETRY_BACKOFF[attempt]
                self.log(f"    재시도 {attempt+1}/{MAX_RETRY-1} ({last}) — {w}초 대기")
                time.sleep(w)
        raise RuntimeError(last or "unknown")

    # ---------- 목록 파싱 ----------
    def parse_list_fsc(self, html: str) -> list[dict]:
        so = BeautifulSoup(html, "html.parser")
        out = []
        for li in so.find_all("li"):
            a = li.find("a", href=re.compile(r"/no010101/\d+"))
            if not a:
                continue
            cnt = li.select_one("div.count")
            no = cnt.get_text(strip=True) if cnt else NA
            pid = re.search(r"/no010101/(\d+)", a["href"]).group(1)
            title = (a.get("title") or a.get_text(" ", strip=True)).strip()
            title = re.sub(r"\s*\.\s*금일 등록된 게시글\s*$", "", title)
            title = " ".join(title.split())

            dept, views = NA, ""
            for sp in li.select("div.info span"):
                t = " ".join(sp.get_text(" ", strip=True).split())
                if t.startswith("담당부서"):
                    dept = t.split(":", 1)[1].strip() if ":" in t else NA
                elif t.startswith("조회수"):
                    views = t.split(":", 1)[1].strip() if ":" in t else ""

            m = re.search(r"(\d{4}-\d{2}-\d{2})",
                          li.get_text(" ", strip=True))
            reg = m.group(1) if m else NA

            atts = []
            for fa in li.select("div.file a[href*='getFile']"):
                href = fa.get("href")
                # 다운로드 아이콘(중복 링크)은 title이 '파일 다운로드'
                nm = (fa.get("title") or "").strip()
                if not href or nm == "파일 다운로드":
                    continue
                url = urljoin(AGENCIES["fsc"]["base"], href)
                if any(x["url"] == url for x in atts):
                    continue
                atts.append({"url": url, "name": nm})

            out.append({
                "no": no, "pid": pid, "title": title, "dept": dept,
                "views": views, "reg": reg,
                "detail": f"{AGENCIES['fsc']['base']}/no010101/{pid}",
                "atts": atts,
            })
        return out

    def parse_list_fss(self, html: str) -> list[dict]:
        so = BeautifulSoup(html, "html.parser")
        out = []
        for tr in so.select("table tbody tr"):
            tds = tr.find_all("td")
            if len(tds) < 5:
                continue
            a = tds[1].find("a", href=re.compile(r"view\.do"))
            if not a:
                continue
            no = tds[0].get_text(strip=True) or NA
            title = " ".join((a.get("title") or a.get_text(" ", strip=True)).split())
            dept = " ".join(tds[2].get_text(" ", strip=True).split()) or NA
            reg = tds[3].get_text(strip=True)
            if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", reg or ""):
                reg = NA
            views = tds[6].get_text(strip=True) if len(tds) > 6 else ""
            pid_m = re.search(r"nttId=(\d+)", a["href"])
            pid = pid_m.group(1) if pid_m else NA

            atts = []
            for fa in tds[4].find_all("a", href=re.compile(r"fileDown\.do")):
                url = urljoin(AGENCIES["fss"]["base"], fa.get("href"))
                nm = " ".join((fa.get("title") or
                               fa.get_text(" ", strip=True)).split())
                nm = re.sub(r"^다운로드할 파일을 선택하세요\.?\s*", "", nm)
                nm = re.sub(r"\s*다운로드\s*$", "", nm).strip()
                if any(x["url"] == url for x in atts):
                    continue
                atts.append({"url": url, "name": nm})

            out.append({
                "no": no, "pid": pid, "title": title, "dept": dept,
                "views": views, "reg": reg,
                "detail": urljoin(AGENCIES["fss"]["base"], a["href"]),
                "atts": atts,
            })
        return out

    # ---------- 본문 ----------
    # 본문 컨테이너. 기관마다 다르므로 순서대로 시도한다.
    #   금감원 = div.dbdata / 금융위 = div.cont
    _BODY_SELECTORS = ("div.dbdata", "div.cont", "div.bbs-view-cont",
                       "div.view-cont", "div.bbsViewCont")

    def fetch_detail(self, agency: str, item: dict) -> tuple[str, str, dict]:
        """(본문텍스트, 본문내_배포일시, 부가메타) 반환.

        실패해도 예외를 올리지 않는다 — 본문은 있으면 좋은 것이지
        수집 자체를 중단시킬 사유가 아니다.
        """
        try:
            r = self.get(item["detail"],
                         referer=AGENCIES[agency]["list"].format(page=1))
            so = BeautifulSoup(r.text, "html.parser")
            node = None
            for sel in self._BODY_SELECTORS:
                node = so.select_one(sel)
                if node:
                    break
            body = re.sub(r"\n{3,}", "\n\n",
                          node.get_text("\n", strip=True)) if node else ""

            pub = ""
            m = re.search(r"배포\s*(?:일시|일자)?\s*[:：]?\s*"
                          r"(\d{4})[.\-/]\s*(\d{1,2})[.\-/]\s*(\d{1,2})", r.text)
            if m:
                pub = (f"{int(m.group(1)):04d}-{int(m.group(2)):02d}"
                       f"-{int(m.group(3)):02d}")

            # 담당팀·담당자·연락처 — 담당부서보다 세밀한 조직 단위.
            # 부서 기반 규제/진흥 분류의 해상도를 높일 수 있어 지금 받아둔다.
            #
            # ★ 반드시 본문 컨테이너 안에서만 찾는다.
            #   페이지 전체를 훑으면 사이트 푸터(주소·대표전화·SNS)를 '문의'로 집어온다.
            #   실측으로 확인된 오염이다.
            extra = {}
            scope = (so.select_one("div.bd-view") if agency == "fss"
                     else so.select_one("div.info"))
            if scope is not None:
                flat = " ".join(scope.get_text(" ", strip=True).split())
                for key in ("담당팀", "담당자", "연락처", "문의"):
                    mm = re.search(
                        rf"{key}\s+([^\s].{{0,150}}?)"
                        r"(?=\s*(?:담당부서|담당팀|담당자|연락처|문의|목록|이전글|다음글)|$)",
                        flat)
                    if mm:
                        v = mm.group(1).strip()
                        # 푸터성 문자열 방어
                        if len(v) <= 150 and "ALL RIGHTS RESERVED" not in v.upper():
                            extra[key] = v
            return body, pub, extra
        except Exception as e:
            self.log(f"    [본문실패] {e}")
            return "", "", {}

    # ---------- 첨부 ----------
    def download(self, agency: str, item: dict, att: dict, seq: int,
                 total: int, ymd: str) -> dict:
        label = AGENCIES[agency]["label"]
        outdir = self.root / label / str(self.year)
        outdir.mkdir(parents=True, exist_ok=True)

        r = self.get(att["url"], referer=item["detail"], stream=True)

        ctype = (r.headers.get("Content-Type") or "").lower()
        cd = r.headers.get("Content-Disposition") or ""
        server_name = decode_disposition(cd) or att.get("name") or ""

        data = r.content
        # ① HTML이면 실패 (HTTP 200이어도 로그인/오류 페이지)
        if "text/html" in ctype and not cd:
            raise RuntimeError(f"HTML 응답 (Content-Type={ctype})")
        # ② 0바이트 실패
        if len(data) == 0:
            raise RuntimeError("0바이트")

        declared = os.path.splitext(server_name)[1].lstrip(".").lower()
        real = sniff_ext(data[:64], declared)
        if real == "bin" and "text/html" in ctype:
            raise RuntimeError("HTML 본문 (매직바이트 불일치)")

        fname = build_filename(item["no"], ymd, item["dept"], item["title"],
                               real, seq, total)
        fname = fit_path(outdir, fname)
        path = unique_path(outdir, fname)
        path.write_bytes(data)

        sha = hashlib.sha256(data).hexdigest()
        return {
            "path": path, "sha": sha, "bytes": len(data),
            "declared": declared, "real": real, "server_name": server_name,
        }

    # ---------- 시작 페이지 탐색 ----------
    def find_start_page(self, agency, cfg, parse) -> int:
        """목록을 1페이지부터 훑지 않고, 대상 연도가 처음 나오는 페이지로 점프.

        목록은 최신순이므로 '페이지 내 최소 날짜'는 페이지가 뒤로 갈수록
        단조 감소한다. 이분탐색으로 (페이지 최소연도 <= 대상연도)를 만족하는
        가장 앞 페이지를 찾고, 안전 여유 3페이지를 빼고 시작한다.

        상단 고정공지는 날짜가 최신이라 '최대'는 오염되지만 '최소'는 안전하다.
        탐색 실패(빈 목록·파싱 실패)는 보수적으로 '더 앞쪽'으로 해석해
        절대 건너뛰지 않는 쪽으로 기운다. 실패해도 1페이지로 되돌아갈 뿐이다.
        """
        def min_year(page: int):
            url = cfg["list"].format(page=page)
            for k in range(2):
                try:
                    r = self.get(url, referer=cfg["base"])
                    items = parse(r.text)
                except Exception:
                    items = []
                ys = [int(x["reg"][:4]) for x in items
                      if x["reg"] != NA and x["reg"][:4].isdigit()]
                if ys:
                    return min(ys)
                time.sleep(RETRY_BACKOFF[k])
            return None      # 알 수 없음

        lo, hi = 1, cfg["max_page"]
        first = min_year(1)
        if first is None or first <= self.year:
            return 1                      # 1페이지에 이미 대상 연도
        probes = 0
        while lo < hi and probes < 14:
            mid = (lo + hi) // 2
            my = min_year(mid)
            probes += 1
            if my is None:
                hi = mid                  # 모르면 앞쪽으로 — 건너뛰지 않는다
            elif my <= self.year:
                hi = mid
            else:
                lo = mid + 1
        start = max(1, lo - 3)
        self.log(f"[{cfg['label']}] 시작 페이지 탐색: p{start}부터 "
                 f"(탐색 {probes}회, 약 {start-1}페이지 생략)")
        return start

    # ---------- 메인 루프 ----------
    def run_agency(self, agency: str):
        cfg = AGENCIES[agency]
        label = cfg["label"]
        parse = self.parse_list_fsc if agency == "fsc" else self.parse_list_fss
        self.log("")
        self.log("=" * 68)
        self.log(f"  {label}  —  {self.year}년 수집 시작")
        self.log("=" * 68)

        page = self.find_start_page(agency, cfg, parse)
        stop = False
        empty_streak = 0
        seen_no: set[str] = set()
        page_stats = []

        while not stop and page <= cfg["max_page"]:
            url = cfg["list"].format(page=page)
            try:
                r = self.get(url, referer=cfg["base"])
            except Exception as e:
                self.log(f"[{label}] 목록 p{page} 실패: {e}")
                self.failures.append((label, f"list_p{page}", str(e)))
                page += 1
                continue

            if page == 1:
                (self.root / "_probe" / f"{agency}_list_p1.html").write_text(
                    r.text, encoding="utf-8")

            items = parse(r.text)

            # ★ 빈 목록을 '끝'으로 해석하지 않는다.
            #   실측: HTTP 200 + 빈 목록이 일시적으로 발생하며(서버 딸꾹질),
            #   이를 종료로 처리하면 크롤이 조용히 잘린다. 실제로 금융위가
            #   400/438에서 잘렸다. 종료는 오직 '더 오래된 날짜'로만 판정한다.
            if not items:
                for k in range(3):
                    w = RETRY_BACKOFF[k]
                    self.log(f"[{label}] p{page}: ⚠ 빈 목록 — {w}초 후 재확인 "
                             f"({k+1}/3)")
                    time.sleep(w)
                    try:
                        r = self.get(url, referer=cfg["base"])
                        items = parse(r.text)
                    except Exception as e:
                        self.log(f"    재확인 실패: {e}")
                    if items:
                        self.log(f"[{label}] p{page}: 재확인 성공 — {len(items)}건")
                        break
            if not items:
                empty_streak += 1
                self.log(f"[{label}] p{page}: ⚠ 빈 목록 확정 (연속 {empty_streak})")
                self.back_off("빈 목록 확정")
                self.failures.append((label, f"list_p{page}", "빈 목록"))
                if empty_streak >= 5:
                    self.log(f"[{label}] 빈 목록 5회 연속 — 실제 끝으로 판단하고 종료")
                    break
                page += 1
                continue
            empty_streak = 0

            in_year = [x for x in items if x["reg"][:4] == str(self.year)]
            older = [x for x in items if x["reg"] != NA and x["reg"][:4] < str(self.year)]
            if older:
                stop = True

            self.log(f"[{label}] p{page}: 목록 {len(items)}건 · "
                     f"{self.year}년 {len(in_year)}건"
                     + ("  ← 경계 도달, 이 페이지까지" if stop else ""))
            page_stats.append((page, len(items), len(in_year)))

            for it in in_year:
                if it["no"] in seen_no:
                    continue
                seen_no.add(it["no"])
                # 진척도 분모를 먼저 심는다. 처리 도중 죽어도 '있어야 할 목록'은 남는다.
                self.state.add_target(agency, self.year, it["no"], it["reg"],
                                      len(it["atts"]))
                self.process(agency, it)

            page += 1

        self.log(f"[{label}] 목록 순회 종료 — {len(seen_no)}건 확인 "
                 f"(페이지 {page-1}까지)")
        return seen_no

    def process(self, agency: str, it: dict):
        label = AGENCIES[agency]["label"]
        no = it["no"]
        self.stats["posts"] += 1

        # 날짜 파생
        reg = it["reg"]
        try:
            d = date.fromisoformat(reg)
            y, mo = d.year, d.month
            iso = f"{d.isocalendar()[0]}-W{d.isocalendar()[1]:02d}"
        except Exception:
            d, y, mo, iso = None, NA, NA, NA

        # 본문
        body_file, body_len, pub, extra = "", "", "", {}
        if self.fetch_body and not self.state.done_post(agency, no):
            body, pub, extra = self.fetch_detail(agency, it)
            if body:
                bp = (self.root / "본문" / label /
                      f"{clean_component(no)}_{clean_component(reg)}.txt")
                bp.write_text(body, encoding="utf-8")
                body_file = str(bp.relative_to(self.root))
                body_len = len(body)
                self.stats["body_ok"] += 1
            self.state.mark_post(agency, no, "ok" if body else "empty")

        # 날짜 정본 결정
        if pub and pub != reg:
            date_final, date_src = pub, "본문배포일시(등록일과 불일치)"
        else:
            date_final, date_src = reg, "등록일"

        dept_raw = it["dept"]
        dept_norm = clean_component(dept_raw, 80)
        dept_n = len([x for x in re.split(r"[/+]", dept_raw) if x.strip()]) \
            if dept_raw and dept_raw != NA else 0

        base = {
            "기관": label, "번호": no, "게시글ID": it["pid"],
            "등록일": reg, "본문_배포일시": pub, "날짜_정본": date_final,
            "날짜_출처": date_src, "연도": y, "월": mo, "주차_ISO": iso,
            "담당부서_원본": dept_raw, "담당부서_정규화": dept_norm,
            "부서_수": dept_n, "제목": it["title"], "상세URL": it["detail"],
            "조회수": it["views"], "본문파일": body_file, "본문_글자수": body_len,
            "담당팀": extra.get("담당팀", ""), "담당자": extra.get("담당자", ""),
            "연락처": extra.get("연락처", ""), "문의": extra.get("문의", ""),
            "수집시각": datetime.now().isoformat(timespec="seconds"),
        }

        atts = it["atts"]
        total = len(atts)

        if not atts or not self.fetch_attach:
            row = dict(base)
            row.update({"첨부순번": 0, "첨부총수": total,
                        "상태": "첨부없음" if not atts else "첨부생략"})
            self.write_manifest(row)
            self.log(f"  · [{no}] {it['title'][:44]}  (첨부 {total}건"
                     + (", 생략)" if atts else ")"))
            return

        # ── 포맷 일관성 (§12): HWP 계열이 하나도 없으면 E1 ──────────────
        has_hwp = any(
            os.path.splitext(a.get("name") or "")[1].lstrip(".").lower()
            in HWP_FAMILY for a in atts)
        exc_code = "정상"
        if atts and not has_hwp:
            exc_code = "E1_HWP없음"
            self.stats["e1"] += 1
            self.e1_posts.append({
                "기관": label, "번호": no, "등록일": reg,
                "제목": it["title"], "상세URL": it["detail"],
                "첨부수": total,
                "첨부목록": " | ".join(a.get("name", "") for a in atts),
                "첨부URL목록": " | ".join(a["url"] for a in atts),
            })
        base["예외코드"] = exc_code

        self.log(f"  · [{no}] {reg} {it['title'][:44]}  첨부 {total}건"
                 + ("  ⚠E1(HWP없음)" if exc_code != "정상" else ""))
        for i, att in enumerate(atts, 1):
            if self.state.done_item(agency, no, i):
                self.stats["skipped"] += 1
                continue
            row = dict(base)
            row.update({"첨부순번": i, "첨부총수": total, "첨부URL": att["url"],
                        "원본파일명": att.get("name", "")})

            # HWP 전용 모드: 비-HWP는 받지 않고 URL만 남긴다.
            # 전부 버리면 복구 불가, 전부 받으면 용량 2배. URL 보존이 최소 비용이다.
            declared0 = os.path.splitext(
                att.get("name") or "")[1].lstrip(".").lower()
            if (self.hwp_only and declared0 and declared0 not in HWP_FAMILY
                    and has_hwp):
                row.update({"선언확장자": declared0, "상태": "URL만기록",
                            "실패사유": "HWP 전용 모드 — 사후 선택 다운로드 대상"})
                self.state.mark_item(agency, no, i, "url_only")
                self.stats["url_only"] += 1
                self.write_manifest(row)
                self.log(f"      · {i}/{total} [{declared0}] URL만 기록")
                continue

            try:
                res = self.download(agency, it, att, i, total, reg)
                grp = self.hash_seen.setdefault(res["sha"], f"{label}:{no}:{i}")
                row.update({
                    "원본파일명": res["server_name"],
                    "저장파일명": res["path"].name,
                    "저장경로": str(res["path"].relative_to(self.root)),
                    "sha256": res["sha"], "바이트수": res["bytes"],
                    "선언확장자": res["declared"], "실제확장자": res["real"],
                    "중복그룹ID": grp, "상태": "ok",
                })
                self.state.mark_item(agency, no, i, "ok", res["bytes"],
                                     res["sha"], str(res["path"]))
                self.stats["files_ok"] += 1
                self.stats["bytes"] += res["bytes"]
                mark = "" if res["declared"] == res["real"] else \
                    f"  ⚠확장자 {res['declared']}→{res['real']}"
                self.log(f"      ✓ {i}/{total} {res['path'].name[:60]} "
                         f"({res['bytes']/1024:.0f} KB){mark}")
            except Exception as e:
                row.update({"상태": "실패", "실패사유": f"{type(e).__name__}: {e}"})
                self.state.mark_item(agency, no, i, "fail")
                self.stats["files_fail"] += 1
                self.failures.append((label, f"{no}#{i}", str(e)))
                self.log(f"      ✗ {i}/{total} 실패: {e}")
            self.write_manifest(row)

    # ---------- 독립 분모 ----------
    def site_year_count(self, agency: str) -> int | None:
        """사이트의 날짜범위 검색으로 그 해 총 건수를 독립적으로 구한다.

        ★ 왜 필요한가
          번호 연속성 검사는 '수집한 구간 안의 결번'만 잡는다.
          구간 자체가 잘리면(= 마지막 N건을 통째로 못 받으면) 결번이 안 생기므로
          "결번 없음 ✓"이 뜨면서 누락을 놓친다. 실제로 그렇게 놓쳤다.
          그래서 우리 수집과 무관한 출처에서 분모를 따로 가져와야 한다.
        """
        y = self.year
        try:
            if agency == "fsc":
                u = (f"https://www.fsc.go.kr/no010101?curPage=1&srchCtgry="
                     f"&srchKey=&srchText=&srchBeginDt={y}-01-01"
                     f"&srchEndDt={y}-12-31")
                r = self.get(u, referer=AGENCIES["fsc"]["base"])
                so = BeautifulSoup(r.text, "html.parser")
                lis = [li for li in so.find_all("li")
                       if li.find("a", href=re.compile(r"/no010101/\d+"))]
                cnt = lis[0].select_one("div.count") if lis else None
                # 검색 모드의 div.count 는 '검색결과 내 일련번호'이므로
                # 첫 행의 값이 곧 총 건수다.
                return int(cnt.get_text(strip=True)) if cnt else None
            else:
                u = (f"https://www.fss.or.kr/fss/bbs/B0000188/list.do"
                     f"?menuNo=200218&bbsId=&cl1Cd=&pageIndex=1"
                     f"&sdate={y}-01-01&edate={y}-12-31")
                r = self.get(u, referer=AGENCIES["fss"]["base"])
                m = re.search(r"전체\s*<[^>]*>\s*([\d,]+)\s*</[^>]*>\s*건", r.text)
                if not m:
                    m = re.search(r"전체\s*([\d,]+)\s*건", r.text)
                return int(m.group(1).replace(",", "")) if m else None
        except Exception as e:
            self.log(f"  (독립 분모 조회 실패 [{agency}]: {e})")
            return None

    # ---------- 검증 ----------
    def verify(self, collected: dict[str, set]):
        self.log("")
        self.log("=" * 68)
        self.log("  검증")
        self.log("=" * 68)
        for agency, nos in collected.items():
            label = AGENCIES[agency]["label"]
            nums = sorted(int(n) for n in nos if str(n).isdigit())
            if not nums:
                self.log(f"[{label}] 번호 없음 — 확인 필요")
                continue
            lo, hi = nums[0], nums[-1]
            expected = set(range(lo, hi + 1))
            missing = sorted(expected - set(nums))
            self.log(f"[{label}] 번호 {lo}~{hi} · 수집 {len(nums)}건 · "
                     f"구간크기 {hi-lo+1}")
            if missing:
                self.log(f"  ⚠ 결번 {len(missing)}건: "
                         f"{missing[:20]}{' …' if len(missing) > 20 else ''}")
                self.log("    → 게시판에서 삭제·비공개되었거나 수집 누락이다. "
                         "본분석 전에 원인을 확인할 것.")
            else:
                self.log("  ✓ 결번 없음 — 구간 내 전수 확보")

            # ★ 독립 분모 대조 — 구간 자체가 잘렸는지는 이것만이 잡는다
            site_n = self.site_year_count(agency)
            if site_n is None:
                self.log("  ? 사이트 총건수 조회 불가 — 구간 절단 여부 미확인")
            elif site_n == len(nums):
                self.log(f"  ✓ 사이트 총건수 {site_n} = 수집 {len(nums)} — 전수 일치")
            else:
                self.log(f"  🔴 사이트 총건수 {site_n} ≠ 수집 {len(nums)} "
                         f"(차이 {site_n - len(nums)}건)")
                self.log("     → 구간이 잘렸다. 결번 검사로는 안 잡히는 유형이다. "
                         "재실행할 것(이어하기가 완료분을 건너뛴다).")

        s = self.stats
        self.log("")
        self.log(f"게시글 {s['posts']}건 · 본문 {s['body_ok']}건")
        self.log(f"첨부 성공 {s['files_ok']} · 실패 {s['files_fail']} · "
                 f"이미완료 건너뜀 {s['skipped']}")
        if self.hwp_only:
            self.log(f"URL만 기록(비-HWP) {s['url_only']}건 — 필요 시 사후 선택 다운로드")
            self.log(f"⚠ E1(HWP 없음, PDF만 존재) {s['e1']}건 "
                     "— 예외 판정 GUI 대상")
        self.log(f"용량 {s['bytes']/1024/1024:.1f} MB")
        if s["files_ok"]:
            self.log(f"첨부 평균 {s['bytes']/s['files_ok']/1024:.0f} KB")
        dup = sum(1 for _ in self.hash_seen)
        self.log(f"고유 파일(sha256) {dup}개 / 저장 {s['files_ok']}개 "
                 f"→ 중복 {s['files_ok']-dup}개")
        # ── 예외 명단 보고 (계획서 §12) ────────────────────────────────
        #   0.4% 규모라 도구를 만들 일이 아니다. 명단으로 뽑아 사람이 보면 된다.
        self.log("")
        if self.e1_posts:
            cols = ["기관", "번호", "등록일", "제목", "상세URL",
                    "첨부수", "첨부목록", "첨부URL목록"]
            p = self.root / "예외_E1_HWP없음.csv"
            with io.open(p, "w", encoding="utf-8-sig", newline="") as f:
                w = csv.writer(f)
                w.writerow(cols)
                for r in self.e1_posts:
                    w.writerow([r.get(c, "") for c in cols])
            rate = self.stats["e1"] / max(1, self.stats["posts"]) * 100
            self.log(f"⚠ E1 (HWP 없음, 첨부는 있음) {len(self.e1_posts)}건 "
                     f"— 전체의 {rate:.2f}%")
            self.log(f"   명단: {p.name}")
            for r in self.e1_posts[:20]:
                self.log(f"     {r['기관']} {r['번호']} {r['등록일']} "
                         f"{r['제목'][:40]} [{r['첨부목록'][:60]}]")
            if len(self.e1_posts) > 20:
                self.log(f"     … 외 {len(self.e1_posts)-20}건 (CSV 참조)")
        else:
            self.log("✓ E1 (HWP 없는 게시글) 없음")

        if self.failures:
            self.log("")
            self.log(f"실패 {len(self.failures)}건:")
            for a, k, e in self.failures[:40]:
                self.log(f"  {a} {k}: {e[:100]}")

    def run(self):
        t0 = time.time()
        collected = {}
        for a in self.agencies:
            collected[a] = self.run_agency(a)
        self.verify(collected)
        self.log("")
        self.log(f"총 소요 {(time.time()-t0)/60:.1f}분")
        self.log(f"산출물: {self.root}")


# ─────────────────────────────────────────────────────────────────────────────

# ─────────────────────────────────────────────────────────────────────────────
# 진척도 — 고정 디렉토리 스캔 + 3원 대조
#
#   ★ 설계 원칙: 파일명은 '표시'용이고 '판정'은 state.db가 한다.
#
#   v1.7.0-dev에서 파일명 글롭으로 완료를 판정했다가 접두사가 겹치는 문서가
#   오류 없이 누락됐다. 같은 실수를 반복하지 않는다.
#   대신 파일명 헤더 스캔은 다른 값을 준다 —
#     · state.db 없이 받은 폴더(연구원 배포본 등)에서도 진척을 복원할 수 있고
#     · state.db와 실물이 어긋나는 순간을 잡아낸다.
#   그래서 셋을 나란히 놓고 **불일치를 드러내는** 것이 이 기능의 목적이다.
# ─────────────────────────────────────────────────────────────────────────────

def scan_files(root: Path) -> dict:
    """고정 디렉토리를 훑어 파일명 헤더로 (기관, 연도) → {번호: 파일수} 집계."""
    found: dict[tuple[str, int], dict[str, int]] = {}
    orphans: list[str] = []
    for agency_cfg in AGENCIES.values():
        label = agency_cfg["label"]
        adir = root / label
        if not adir.is_dir():
            continue
        for ydir in sorted(adir.iterdir()):
            if not ydir.is_dir() or not ydir.name.isdigit():
                continue
            year = int(ydir.name)
            bucket = found.setdefault((label, year), {})
            with os.scandir(ydir) as it:
                for e in it:
                    if not e.is_file():
                        continue
                    h = parse_filename_header(e.name)
                    if h is None:
                        orphans.append(str(Path(ydir.name) / e.name))
                        continue
                    bucket[h[0]] = bucket.get(h[0], 0) + 1
    return {"found": found, "orphans": orphans}


def bar(done: int, total: int, width: int = 34) -> str:
    if total <= 0:
        return "─" * width
    f = min(1.0, done / total)
    n = int(f * width)
    return "█" * n + "░" * (width - n)


def status(root: Path, watch: int = 0):
    """진척도 표시. watch>0 이면 그 간격(초)으로 갱신."""
    dbp = root / "state.db"
    while True:
        scan = scan_files(root)
        found, orphans = scan["found"], scan["orphans"]

        st = State(dbp) if dbp.exists() else None
        lines = []
        lines.append("=" * 74)
        lines.append(f"  진척도  ·  {root}")
        lines.append(f"  {datetime.now():%Y-%m-%d %H:%M:%S}")
        lines.append("=" * 74)

        # state.db 기준 목표치
        tgt: dict[tuple[str, int], set] = {}
        if st:
            for a, y, no, _reg, _n in st.targets():
                tgt.setdefault((AGENCIES[a]["label"], int(y)), set()).add(no)

        keys = sorted(set(found) | set(tgt))
        if not keys:
            lines.append("  (아직 수집된 것이 없습니다)")

        total_files = 0
        for k in keys:
            label, year = k
            files = found.get(k, {})
            have = set(files)                      # 실물 파일이 있는 번호
            want = tgt.get(k, set())               # 목록에서 확인된 번호
            nfile = sum(files.values())
            total_files += nfile

            denom = len(want) if want else len(have)
            lines.append("")
            lines.append(f"  [{label}] {year}년")
            lines.append(f"    {bar(len(have), denom)}  "
                         f"{len(have)}/{denom}건"
                         + (f"  ({len(have)/denom*100:.1f}%)" if denom else ""))
            lines.append(f"    파일 {nfile}개")

            if want:
                missing = sorted(want - have, key=lambda x: -int(x)
                                 if x.isdigit() else 0)
                extra = sorted(have - want)
                if missing:
                    lines.append(f"    ⬜ 미수집 {len(missing)}건: "
                                 f"{missing[:10]}{' …' if len(missing) > 10 else ''}")
                if extra:
                    lines.append(f"    ⚠ 목록에 없는 번호 {len(extra)}건: {extra[:10]}")
                    lines.append("       → state.db와 실물이 어긋난다. 확인 필요.")

            # 번호 연속성 (진척도와 전수성 검사는 같은 계산이다)
            nums = sorted(int(n) for n in have if n.isdigit())
            if nums:
                gaps = sorted(set(range(nums[0], nums[-1] + 1)) - set(nums))
                lines.append(f"    번호 {nums[0]}~{nums[-1]}"
                             + (f" · 결번 {len(gaps)}건" if gaps else " · 결번 없음 ✓"))

        lines.append("")
        lines.append("-" * 74)
        lines.append(f"  총 파일 {total_files}개")
        if orphans:
            lines.append(f"  ⚠ 파일명 규약 불일치 {len(orphans)}개: {orphans[:5]}")
            lines.append("     → 헤더({번호}_{YYYY-MM-DD}_)를 못 읽었다. 수동 확인 대상.")
        try:
            used = sum(f.stat().st_size for f in root.rglob("*") if f.is_file())
            lines.append(f"  용량 {used/1073741824:.2f} GB")
        except Exception:
            pass
        lines.append("=" * 74)

        out = "\n".join(lines)
        if watch:
            os.system("cls" if os.name == "nt" else "clear")
        print(out, flush=True)
        if not watch:
            return
        time.sleep(watch)


def probe():
    """1페이지씩만 파싱해 출력. 다운로드 없음."""
    c = Crawler(ROOT, 2026, [], fetch_attach=False, fetch_body=False)
    for agency in ("fsc", "fss"):
        cfg = AGENCIES[agency]
        r = c.get(cfg["list"].format(page=1), referer=cfg["base"])
        items = (c.parse_list_fsc if agency == "fsc" else c.parse_list_fss)(r.text)
        print(f"\n{'='*68}\n{cfg['label']}  p1 — {len(items)}건\n{'='*68}")
        for it in items[:4]:
            print(f"  번호={it['no']}  ID={it['pid']}  등록일={it['reg']}")
            print(f"  부서={it['dept']}  조회수={it['views']}")
            print(f"  제목={it['title'][:70]}")
            print(f"  첨부={len(it['atts'])}건")
            for a in it["atts"][:3]:
                print(f"     - {a['name'][:70]}")
            fn = build_filename(it["no"], it["reg"], it["dept"], it["title"],
                                "hwp", 1, len(it["atts"]) or 1)
            print(f"  → 파일명: {fn}")
            print()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--probe", action="store_true")
    ap.add_argument("--status", action="store_true",
                    help="고정 디렉토리를 스캔해 진척도 표시 (수집 안 함)")
    ap.add_argument("--watch", type=int, default=0, metavar="초",
                    help="--status 를 N초 간격으로 갱신")
    ap.add_argument("--year", type=int, default=2026,
                    help="단일 연도. --to-year 와 함께 쓰면 범위의 한쪽 끝")
    ap.add_argument("--to-year", type=int, default=None,
                    help="연도 범위의 다른 쪽 끝. 기본은 최신→과거 역순")
    ap.add_argument("--delay", type=float, default=REQUEST_INTERVAL,
                    metavar="초",
                    help=f"요청 간격 (기본 {REQUEST_INTERVAL}). 거부 신호를 받으면 "
                         f"자동으로 {BACKOFF_INTERVAL}초로 물러선다")
    ap.add_argument("--ascending", action="store_true",
                    help="과거→최신 순으로 진행")
    ap.add_argument("--agency", choices=["fsc", "fss", "both"], default="both")
    ap.add_argument("--no-attach", action="store_true")
    ap.add_argument("--no-body", action="store_true")
    ap.add_argument("--hwp-only", action="store_true",
                    help="HWP 계열만 받고 PDF 등은 URL만 기록 (본분석 기본값, 계획서 §12)")
    ap.add_argument("--root", default=str(ROOT))
    a = ap.parse_args()

    if a.probe:
        probe()
        return

    if a.status:
        status(Path(a.root), watch=a.watch)
        return

    agencies = ["fsc", "fss"] if a.agency == "both" else [a.agency]

    # 연도 범위. 기본은 최신 → 과거 역순.
    #   중단돼도 최근 구간이 먼저 확보되고, 규칙이 가장 잘 맞는 구간부터
    #   시작해 과거로 가며 예외를 만나는 편이 안전하다.
    if a.to_year is not None:
        lo, hi = sorted((a.year, a.to_year))
        years = list(range(hi, lo - 1, -1)) if not a.ascending \
            else list(range(lo, hi + 1))
    else:
        years = [a.year]

    delay = max(BACKOFF_MIN_INTERVAL, a.delay)
    if delay != a.delay:
        print(f"⚠ --delay {a.delay} 는 하한 {BACKOFF_MIN_INTERVAL}초 미만 — "
              f"{delay}초로 올린다.")
    if delay != REQUEST_INTERVAL:
        print(f"요청 간격 {delay}초 (기본 {REQUEST_INTERVAL}). "
              f"거부 신호 시 {BACKOFF_INTERVAL}초로 자동 후퇴.")

    t0 = time.time()
    for k, y in enumerate(years, 1):
        print("\n" + "#" * 70)
        print(f"#  {y}년  ({k}/{len(years)})   경과 {(time.time()-t0)/60:.0f}분")
        print("#" * 70, flush=True)
        c = Crawler(Path(a.root), y, agencies,
                    fetch_attach=not a.no_attach, fetch_body=not a.no_body,
                    hwp_only=a.hwp_only, interval=delay)
        if k == 1 and a.hwp_only:
            c.log("★ HWP 전용 모드 — HWP 있는 게시글의 PDF는 URL만 기록한다.")
            c.log("   HWP가 아예 없는 게시글(E1)은 PDF를 받는다. (계획서 §14)")
        try:
            c.run()
        except KeyboardInterrupt:
            print(f"\n중단됨 — {y}년 처리 중. 같은 명령으로 재실행하면 이어집니다.")
            raise
        except Exception as e:
            print(f"\n[{y}년] 실패: {type(e).__name__}: {e}")
            print("  다음 연도로 넘어갑니다. 이 연도는 재실행으로 보완할 것.")

    if len(years) > 1:
        print(f"\n전체 {len(years)}개 연도 완료 · 총 {(time.time()-t0)/60:.0f}분")


if __name__ == "__main__":
    main()
