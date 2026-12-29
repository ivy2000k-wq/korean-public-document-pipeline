# -*- coding: utf-8 -*-
# [공개판] 보안 마스킹: 가리거나 대체한 항목은 개인 폴더 경로.
# API 키와 비밀번호는 코드에 두지 않고, 수집한 자료와 분석 결과도 이 저장소에 넣지 않았다.
"""
금융위원회 의사록·의결서 수집기
===============================
설계 근거: `의사록_수집계획_260825.md`

press_crawler.py 와 **분리한다.** 같은 사이트지만 구조가 다르다.

| | 보도자료 (press_crawler) | 의사록 (이 파일) |
|---|---|---|
| 게시판 | no010101 · no020101 두 기관 | no020101 하나 |
| 순회 | 연도별 (`--year`) | 전체 53페이지 |
| 관측 단위 | 게시글 | **첨부 파일** (파일 하나 = 회의/의결 하나) |
| 날짜 | 게시글 등록일 | 본문에서 추출 (파싱 단계) |
| 첨부 규칙 | HWP 전용, PDF 는 URL 만 | HWP 우선, 없으면 PDF |
| 특수 | — | 안건이 ZIP 으로 오고 그 안에 의결서 수십 건 |

★ 관측 단위가 다른 이유
  게시글은 「제N차」라는 회차 번호로 묶이고 그 안에 연도별 회의가 누적된다.
  실측: 2008-03-21 게시글 하나에 2008·2010·2011·2012·2013년 회의록이 함께 있고
  내용·해시가 전부 다르다. 게시글 등록일을 회의 날짜로 쓰면 2013년 회의가
  2008년으로 잡힌다.

★ 파일명 규약 — 보도자료와 같은 결
    보도자료  {번호}_{YYYY-MM-DD}_{담당부서}_{제목}[_붙임n].{확장자}
    여기      {게시글번호}_{YYYY-MM-DD}_{종류}_{원본이름}.{확장자}

  세 번째 칸(보도자료의 담당부서 자리)에 종류를 넣는다. 한 폴더에 의사록과
  의결서가 섞이므로 파일명만으로 걸러져야 한다 — `glob("*_의사록_*")`.

  원본 파일명은 정보를 버리지 않고 그대로 붙인다. 260자 제한에 걸릴 때만
  잘라내고, 잘린 건은 `파일명_절단.csv` 에 원본과 함께 남긴다.

실행
    python -X utf8 minutes_crawler.py                전량 (이어하기)
    python -X utf8 minutes_crawler.py --pages 3      앞 3페이지만
    python -X utf8 minutes_crawler.py --no-zip       ZIP(안건) 건너뛰기
    python -X utf8 minutes_crawler.py --status       진척만 보기
"""
from __future__ import annotations

import argparse
import csv
import hashlib
import io
import re
import sqlite3
import sys
import time
import unicodedata
import zipfile
from datetime import datetime
from pathlib import Path

import requests
from bs4 import BeautifulSoup

ROOT = Path("data/minutes")
LIST = ("https://www.fsc.go.kr/no020101?curPage={page}"
        "&srchCtgry=&srchEndDt=&srchKey=sj&srchBeginDt="
        "&srchText=%EC%9D%98%EC%82%AC%EB%A1%9D")
BASE = "https://www.fsc.go.kr/no020101"
HOST = "https://www.fsc.go.kr"
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36")

MAX_PAGE = 60
TIMEOUT = 60
MAX_RETRY = 3
RETRY_BACKOFF = [5, 15, 40]
DELAY = 0.5
BACKOFF_DELAY = 1.2

# Windows 경로 한계 260자. 루트가 약 44자이므로 파일명에 190자를 준다.
# 원본 이름을 최대한 살리되, 넘치면 잘라내고 그 사실을 CSV 에 남긴다.
NAME_BUDGET = 190
TRUNC_LOG = "파일명_절단.csv"

MANIFEST_COLS = [
    "게시글번호", "게시글ID", "등록일", "게시글제목", "첨부순번", "첨부총수",
    "원본파일명", "zip원본", "문서종류", "의결번호", "저장파일명", "저장경로",
    "확장자", "파일명절단", "sha256", "바이트수", "상태", "실패사유", "수집시각",
]

# 「금융위 의결서(제2025-355호)_아이엠뱅크에 대한 부문검사 결과 조치안(공개용).pdf」
_RESO = re.compile(r"제\s*(\d{4})\s*[-\u2013]\s*(\d+)\s*호")


def norm(s: str) -> str:
    s = unicodedata.normalize("NFC", str(s or "")).strip()
    s = re.sub(r'[\\/:*?"<>|\r\n\t]', "_", s)
    return re.sub(r"\s+", " ", s).strip()


def doc_kind(name: str) -> str:
    """파일명으로 문서 종류를 가른다."""
    n = re.sub(r"\s+", "", name)
    if "의사록" in n:
        return "의사록"
    if "의결서" in n:
        return "의결서"
    if "안건" in n or n.lower().endswith(".zip"):
        return "안건"
    return "기타"


def build_name(no: str, reg: str, kind: str, original: str) -> tuple[str, bool]:
    """{게시글번호}_{등록일}_{종류}_{원본이름}.{확장자}

    원본 이름을 그대로 살린다. 예산을 넘으면 확장자와 앞머리를 지키고 가운데를
    잘라낸다. 잘렸는지를 함께 돌려준다 — 호출부가 기록해야 한다.
    """
    original = norm(original)
    m = re.search(r"\.([A-Za-z0-9]{1,5})$", original)
    ext = m.group(0).lower() if m else ""
    stem = original[:-len(ext)] if ext else original
    head = f"{no}_{reg}_{kind}_"
    room = NAME_BUDGET - len(head) - len(ext)
    if len(stem) <= room:
        return head + stem + ext, False
    return head + stem[:max(1, room)] + ext, True


class State:
    """수집 상태. 파일 존재가 아니라 이 기록이 완료의 정본이다."""

    def __init__(self, path: Path):
        self.con = sqlite3.connect(str(path), timeout=30)
        self.con.execute("PRAGMA journal_mode=WAL")
        self.con.execute("""
            CREATE TABLE IF NOT EXISTS post (
                no TEXT PRIMARY KEY, pid TEXT, reg TEXT, title TEXT,
                n_att INTEGER, status TEXT, ts TEXT)""")
        self.con.execute("""
            CREATE TABLE IF NOT EXISTS item (
                no TEXT, seq INTEGER, name TEXT, kind TEXT,
                status TEXT, bytes INTEGER, sha256 TEXT, path TEXT, ts TEXT,
                PRIMARY KEY (no, seq))""")
        self.con.commit()

    def post_done(self, no: str) -> bool:
        return self.con.execute(
            "SELECT 1 FROM post WHERE no=? AND status='ok'",
            (no,)).fetchone() is not None

    def item_done(self, no: str, seq: int) -> bool:
        return self.con.execute(
            "SELECT 1 FROM item WHERE no=? AND seq=? AND "
            "((status='ok' AND bytes>0) OR status='url_only')",
            (no, seq)).fetchone() is not None

    def mark_post(self, no, pid, reg, title, n_att, status):
        self.con.execute("INSERT OR REPLACE INTO post VALUES (?,?,?,?,?,?,?)",
                         (no, pid, reg, title, n_att, status,
                          datetime.now().isoformat()))
        self.con.commit()

    def mark_item(self, no, seq, name, kind, status, size=0, sha="", path=""):
        self.con.execute("INSERT OR REPLACE INTO item VALUES (?,?,?,?,?,?,?,?,?)",
                         (no, seq, name, kind, status, size, sha, path,
                          datetime.now().isoformat()))
        self.con.commit()


class Crawler:
    def __init__(self, root: Path, delay: float = DELAY, keep_zip: bool = False,
                 do_zip: bool = True):
        self.root = root
        self.delay = delay
        self.keep_zip = keep_zip
        self.do_zip = do_zip
        self.throttled = False
        # 한 폴더에 모은다. 구분은 파일명 세 번째 칸이 한다.
        self.docs = root / "문서"
        self.docs.mkdir(parents=True, exist_ok=True)
        (root / "_probe").mkdir(exist_ok=True)
        (root / "_zip원본").mkdir(exist_ok=True)
        self.state = State(root / "state.db")
        self.manifest = root / "manifest.csv"
        if not self.manifest.exists():
            with io.open(self.manifest, "w", encoding="utf-8-sig",
                         newline="") as f:
                csv.writer(f).writerow(MANIFEST_COLS)
        self.trunc = root / TRUNC_LOG
        if not self.trunc.exists():
            with io.open(self.trunc, "w", encoding="utf-8-sig",
                         newline="") as f:
                csv.writer(f).writerow(
                    ["게시글번호", "등록일", "종류", "원본파일명", "저장파일명",
                     "원본길이", "저장길이"])
        self.log_path = root / f"log_{datetime.now():%y%m%d_%H%M%S}.txt"
        self.s = requests.Session()
        self.s.headers.update({"User-Agent": UA,
                               "Accept-Language": "ko-KR,ko;q=0.9"})
        self.stats = {"post": 0, "ok": 0, "url_only": 0, "fail": 0,
                      "bytes": 0, "zip": 0, "의결서": 0, "절단": 0}

    def log(self, msg: str):
        line = f"[{datetime.now():%H:%M:%S}] {msg}"
        print(line, flush=True)
        with io.open(self.log_path, "a", encoding="utf-8") as f:
            f.write(line + "\n")

    def back_off(self, why: str):
        if self.throttled:
            return
        self.throttled = True
        old, self.delay = self.delay, max(self.delay, BACKOFF_DELAY)
        self.log(f"⚠ 거부 신호({why}) — 간격 {old}→{self.delay}초, 유지")

    def get(self, url: str, referer: str = BASE):
        last = None
        for k in range(MAX_RETRY):
            try:
                r = self.s.get(url, timeout=TIMEOUT, headers={"Referer": referer})
                time.sleep(self.delay)
                if r.status_code == 200:
                    return r
                if r.status_code in (429, 403, 503):
                    self.back_off(f"HTTP {r.status_code}")
                last = f"HTTP {r.status_code}"
            except Exception as e:
                last = f"{type(e).__name__}: {e}"
            if k < MAX_RETRY - 1:
                self.log(f"    재시도 {k+1}/{MAX_RETRY-1} ({last}) — "
                         f"{RETRY_BACKOFF[k]}초")
                time.sleep(RETRY_BACKOFF[k])
        raise RuntimeError(last or "unknown")

    # ---------- 파싱 ----------
    def parse_list(self, html: str) -> list[dict]:
        so = BeautifulSoup(html, "html.parser")
        out = []
        for li in so.find_all("li"):
            a = li.find("a", href=re.compile(r"/no020101/\d+"))
            if not a:
                continue
            pid = re.search(r"/no020101/(\d+)", a["href"]).group(1)
            cnt = li.select_one("div.count")
            m = re.search(r"\d{4}-\d{2}-\d{2}", li.get_text(" ", strip=True))
            out.append({"no": cnt.get_text(strip=True) if cnt else pid,
                        "pid": pid, "reg": m.group() if m else "",
                        "title": (a.get("title") or a.get_text(strip=True)).strip()})
        return out

    def parse_detail(self, html: str) -> list[dict]:
        so = BeautifulSoup(html, "html.parser")
        seen, out = set(), []
        for x in so.select("a[href*='getFile']"):
            name = (x.get("title") or "").strip()
            if not name or name == "파일 다운로드" or name in seen:
                continue
            seen.add(name)
            out.append({"name": name,
                        "url": HOST + x["href"].replace("&amp;", "&")})
        return out

    def pick(self, atts: list[dict]) -> list[dict]:
        """HWP 우선, 없으면 PDF. 판단 단위는 확장자를 뗀 이름이다.

        2015~2016년은 같은 회의가 hwp·pdf 두 벌로 온다. HWP 를 받는다 —
        어절 경계가 보존돼 형태소 분석이 된다.
        2019년 이후는 PDF 만 있는데, 실측 결과 어절 구분이 정상이라 그대로 쓴다.
        """
        by_stem: dict[str, list[dict]] = {}
        for a in atts:
            stem = re.sub(r"\.[A-Za-z0-9]{1,5}$", "", a["name"]).strip()
            by_stem.setdefault(stem, []).append(a)
        out = []
        for group in by_stem.values():
            hwp = [g for g in group
                   if g["name"].lower().endswith((".hwp", ".hwpx"))]
            take = hwp[0] if hwp else group[0]
            for g in group:
                g["선택"] = (g is take)
                out.append(g)
        return out

    # ---------- 저장 ----------
    def _write(self, data: bytes, no, reg, kind, original, zip_src=""):
        fname, cut = build_name(no, reg, kind, original)
        path = self.docs / fname
        path.write_bytes(data)
        if cut:
            self.stats["절단"] += 1
            with io.open(self.trunc, "a", encoding="utf-8-sig", newline="") as f:
                csv.writer(f).writerow([no, reg, kind, original, fname,
                                        len(original), len(fname)])
        row = {c: "" for c in MANIFEST_COLS}
        m = _RESO.search(original)
        row.update({
            "게시글번호": no, "등록일": reg, "원본파일명": original,
            "zip원본": zip_src, "문서종류": kind,
            "의결번호": f"제{m.group(1)}-{m.group(2)}호" if m else "",
            "저장파일명": fname, "저장경로": str(path),
            "확장자": (re.search(r"\.([A-Za-z0-9]{1,5})$", original)
                    or [None, ""])[1].lower(),
            "파일명절단": "Y" if cut else "",
            "sha256": hashlib.sha256(data).hexdigest(),
            "바이트수": len(data), "상태": "ok",
            "수집시각": datetime.now().isoformat()})
        return row, path

    def unzip(self, data: bytes, no, reg, zip_name) -> list[dict]:
        """안건 ZIP 을 풀어 의결서 한 건 = 파일 한 개로 만든다.

        ZIP 째로 두면 파일명 규약이 무의미해지고 건별 분석이 안 된다.
        엔트리 이름은 이미 한글로 디코딩되므로(UTF-8 플래그는 꺼져 있으나
        zipfile 이 그대로 돌려준다) 추가 변환을 하면 오히려 깨진다.
        """
        rows = []
        try:
            z = zipfile.ZipFile(io.BytesIO(data))
        except Exception as e:
            self.log(f"      ✗ ZIP 열기 실패 {type(e).__name__}: {e}")
            return rows
        for zi in z.infolist():
            if zi.is_dir():
                continue
            inner = zi.filename.split("/")[-1]
            kind = doc_kind(inner)
            if kind == "기타":
                kind = "안건"
            try:
                blob = z.read(zi)
            except Exception as e:
                self.log(f"      ✗ ZIP 항목 실패 {inner[:40]} — {e}")
                continue
            row, path = self._write(blob, no, reg, kind, inner, zip_src=zip_name)
            rows.append(row)
            if kind == "의결서":
                self.stats["의결서"] += 1
        self.stats["zip"] += 1
        self.log(f"      ↳ ZIP 해제 {len(rows)}건 (의결서 "
                 f"{sum(1 for r in rows if r['문서종류']=='의결서')})")
        return rows

    def save(self, it: dict, no: str, seq: int, reg: str) -> list[dict]:
        kind = doc_kind(it["name"])
        if not it.get("선택", True):
            self.state.mark_item(no, seq, it["name"], kind, "url_only")
            self.stats["url_only"] += 1
            row = {c: "" for c in MANIFEST_COLS}
            row.update({"게시글번호": no, "등록일": reg, "첨부순번": seq,
                        "원본파일명": it["name"], "문서종류": kind,
                        "상태": "url_only", "실패사유": "동일 문서의 다른 형식",
                        "수집시각": datetime.now().isoformat()})
            return [row]
        is_zip = it["name"].lower().endswith(".zip")
        if is_zip and not self.do_zip:
            self.state.mark_item(no, seq, it["name"], kind, "url_only")
            self.stats["url_only"] += 1
            row = {c: "" for c in MANIFEST_COLS}
            row.update({"게시글번호": no, "등록일": reg, "첨부순번": seq,
                        "원본파일명": it["name"], "문서종류": kind,
                        "상태": "url_only", "실패사유": "--no-zip",
                        "수집시각": datetime.now().isoformat()})
            return [row]
        try:
            data = self.get(it["url"], referer=f"{BASE}/{no}").content
            if len(data) < 100:
                raise RuntimeError(f"{len(data)}바이트")
        except Exception as e:
            self.state.mark_item(no, seq, it["name"], kind, "fail")
            self.stats["fail"] += 1
            self.log(f"      ✗ {seq} {it['name'][:46]} — {e}")
            row = {c: "" for c in MANIFEST_COLS}
            row.update({"게시글번호": no, "등록일": reg, "첨부순번": seq,
                        "원본파일명": it["name"], "문서종류": kind,
                        "상태": "fail", "실패사유": f"{type(e).__name__}: {e}",
                        "수집시각": datetime.now().isoformat()})
            return [row]

        rows = []
        if is_zip:
            if self.keep_zip:
                (self.root / "_zip원본" / norm(it["name"])).write_bytes(data)
            rows = self.unzip(data, no, reg, it["name"])
            self.state.mark_item(no, seq, it["name"], kind, "ok", len(data),
                                 hashlib.sha256(data).hexdigest(), "(해제)")
        else:
            row, path = self._write(data, no, reg, kind, it["name"])
            self.state.mark_item(no, seq, it["name"], kind, "ok", len(data),
                                 row["sha256"], str(path))
            rows = [row]
            self.log(f"      ✓ {seq} [{kind}] {path.name[:62]} "
                     f"({len(data)/1024:.0f} KB)")
        for r in rows:
            r["첨부순번"] = seq
        self.stats["ok"] += len(rows)
        self.stats["bytes"] += len(data)
        return rows

    def write_manifest(self, rows: list[dict]):
        with io.open(self.manifest, "a", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f)
            for r in rows:
                w.writerow([r.get(c, "") for c in MANIFEST_COLS])

    def run(self, pages: int = MAX_PAGE):
        t0 = time.time()
        self.log("=" * 66)
        self.log(f"금융위 의사록·의결서 수집 — 최대 {pages}p · 간격 {self.delay}초"
                 f" · ZIP {'해제' if self.do_zip else '건너뜀'}")
        self.log(f"산출: {self.docs}")
        self.log("=" * 66)

        empty = 0
        for page in range(1, pages + 1):
            try:
                r = self.get(LIST.format(page=page))
            except Exception as e:
                self.log(f"[p{page}] 목록 실패: {e}")
                continue
            if page == 1:
                (self.root / "_probe" / "list_p1.html").write_text(
                    r.text, encoding="utf-8")
            items = self.parse_list(r.text)
            if not items:
                empty += 1
                self.log(f"[p{page}] ⚠ 빈 목록 (연속 {empty})")
                self.back_off("빈 목록")
                if empty >= 3:
                    self.log("빈 목록 3회 연속 — 끝으로 판단")
                    break
                continue
            empty = 0
            self.log(f"[p{page}] 게시글 {len(items)}건")

            for it in items:
                no = it["no"]
                if self.state.post_done(no):
                    continue
                try:
                    d = self.get(f"{BASE}/{it['pid']}")
                except Exception as e:
                    self.log(f"  ✗ [{no}] 상세 실패: {e}")
                    self.state.mark_post(no, it["pid"], it["reg"], it["title"],
                                         0, "fail")
                    continue
                atts = self.pick(self.parse_detail(d.text))
                self.log(f"  · [{no}] {it['reg']} {it['title'][:46]} "
                         f"첨부 {len(atts)}")
                rows = []
                for seq, a in enumerate(atts, 1):
                    if self.state.item_done(no, seq):
                        continue
                    for row in self.save(a, no, seq, it["reg"]):
                        row.update({"게시글ID": it["pid"],
                                    "게시글제목": it["title"],
                                    "첨부총수": len(atts)})
                        rows.append(row)
                self.write_manifest(rows)
                self.state.mark_post(no, it["pid"], it["reg"], it["title"],
                                     len(atts), "ok")
                self.stats["post"] += 1

        s = self.stats
        self.log("")
        self.log("=" * 66)
        self.log(f"게시글 {s['post']:,} · 저장 {s['ok']:,}건 "
                 f"(ZIP 해제 {s['zip']:,}개 · 의결서 {s['의결서']:,}건)")
        self.log(f"URL만 {s['url_only']:,} · 실패 {s['fail']:,} · "
                 f"파일명 절단 {s['절단']:,}")
        self.log(f"{s['bytes']/1048576:.1f} MB · {(time.time()-t0)/60:.1f}분")
        if s["절단"]:
            self.log(f"⚠ 파일명이 잘린 {s['절단']}건은 {TRUNC_LOG} 에 원본과 함께 기록")


def status(root: Path):
    db = root / "state.db"
    if not db.exists():
        print("수집 기록 없음")
        return
    con = sqlite3.connect(f"file:{db}?mode=ro", uri=True)
    print("게시글", con.execute(
        "SELECT COUNT(*) FROM post WHERE status='ok'").fetchone()[0])
    for k, n, b in con.execute(
            "SELECT kind, COUNT(*), COALESCE(SUM(bytes),0) FROM item "
            "WHERE status='ok' GROUP BY kind ORDER BY 2 DESC"):
        print(f"  {k:<8} {n:>6,}개  {b/1048576:>8.1f} MB")
    docs = root / "문서"
    if docs.exists():
        import collections
        c = collections.Counter(
            p.name.split("_")[2] if len(p.name.split("_")) > 2 else "?"
            for p in docs.iterdir() if p.is_file())
        print("  저장 문서:", dict(c))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--root", default=str(ROOT))
    ap.add_argument("--pages", type=int, default=MAX_PAGE)
    ap.add_argument("--delay", type=float, default=DELAY)
    ap.add_argument("--no-zip", dest="do_zip", action="store_false",
                    help="안건 ZIP 을 받지 않는다 (URL 만 기록)")
    ap.add_argument("--keep-zip", action="store_true",
                    help="해제 후 원본 ZIP 도 보관")
    ap.add_argument("--status", action="store_true")
    a = ap.parse_args()
    if a.status:
        status(Path(a.root))
        return 0
    Crawler(Path(a.root), delay=max(0.3, a.delay),
            keep_zip=a.keep_zip, do_zip=a.do_zip).run(pages=a.pages)
    return 0


if __name__ == "__main__":
    sys.exit(main())
