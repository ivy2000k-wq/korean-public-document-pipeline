# -*- coding: utf-8 -*-
# [공개판] 보안 마스킹: 검사 결과 가릴 비밀값이나 개인정보가 없었음.
# API 키와 비밀번호는 코드에 두지 않고, 수집한 자료와 분석 결과도 이 저장소에 넣지 않았다.
"""
HWP / HWPX / PDF → TXT 대용량 파서
=================================
설계 근거: 금융보도자료_수집계획.md §15, 현저성_분석계획.md §6

원칙
  1. 확장자를 믿지 않는다. 매직바이트로 실제 포맷을 판정해 분기한다.
     (금융위가 .hwpx 로 표기한 파일 다수가 실제로는 OLE = HWP 5.x 였다)
  2. 파일명 헤더({번호}_{YYYY-MM-DD}_)를 그대로 유지한다.
     수집기와 같은 원장을 써야 진척도 계산이 공유된다.
  3. 완료 판정은 파일 존재가 아니라 상태 레코드로 한다.
  4. 추출 실패(E2)를 조용히 넘기지 않는다. 명단으로 뱉는다.

사용법
  python hwp_parser.py --input  "C:\\...\\금융보도자료_예비_260819\\금감원" \\
                       --output "C:\\...\\텍스트\\금감원"
  python hwp_parser.py --input ... --output ... --workers 8 --recursive
  python hwp_parser.py --status --output ...        # 진척도만
  python hwp_parser.py --probe --input ...          # 10건만 시험 추출
"""
from __future__ import annotations

import argparse
import csv
import io
import multiprocessing as mp
import os
import re
import sqlite3
import struct
import sys
import time
import unicodedata
import zipfile
import zlib
from datetime import datetime
from pathlib import Path

# ─────────────────────────────────────────────────────────────────────────────
# 설정
# ─────────────────────────────────────────────────────────────────────────────

MIN_CHARS = 300          # 이보다 짧으면 E2 후보 (추출 실패 의심)
MIN_HANGUL_RATIO = 0.10  # 한글 비율이 이보다 낮으면 E2 후보
REPEAT_THRESHOLD = 12    # 같은 20자 조각이 이 횟수 이상 반복되면 E2 후보

_HANGUL = re.compile(r"[가-힣]")
_HEADER_RE = re.compile(r"^(\d+)_(\d{4}-\d{2}-\d{2})_")

# 처리 대상. PDF 는 E1(HWP 없음) 대체용이므로 포함한다.
# .zip 은 확장자가 .hwp 인데 매직바이트가 PK 인 HWPX 오표기 파일이 섞여 있다.
# 대상에서 빼면 그 게시글이 통째로 텍스트 없이 남는다(실측 20건).
PARSE_EXTS = {"hwp", "hwpx", "pdf", "zip"}


def parse_filename_header(name: str):
    """파일명에서 (번호, 등록일) 복원. 규약에 안 맞으면 None."""
    m = _HEADER_RE.match(name)
    return (m.group(1), m.group(2)) if m else None


def hangul_ratio(s: str) -> float:
    if not s:
        return 0.0
    return len(_HANGUL.findall(s)) / len(s)


def sniff(head: bytes) -> str:
    """매직바이트로 실제 포맷 판정."""
    if head.startswith(b"\xd0\xcf\x11\xe0"):
        return "ole"          # HWP 5.x / DOC / XLS
    if head.startswith(b"PK\x03\x04"):
        return "zip"          # HWPX / DOCX / ZIP
    if head.startswith(b"%PDF"):
        return "pdf"
    if head.startswith(b"{\\rt"):
        return "rtf"
    return "unknown"


# ─────────────────────────────────────────────────────────────────────────────
# HWP 5.x 추출
#
#   OLE 복합문서 구조:
#     FileHeader          — 256바이트. offset 36의 플래그 bit0 = 본문 압축 여부
#     BodyText/Section0..N — 본문. 압축이면 raw deflate(zlib -15)
#     ViewText/…           — 배포용(암호화) 문서. 본문 대신 이것만 있으면 추출 불가
#     PrvText              — 미리보기 텍스트(UTF-16LE). 약 1,000자로 잘려 있음
#
#   레코드 헤더(4바이트 LE):
#     tag_id = h & 0x3FF · level = (h>>10) & 0x3FF · size = (h>>20) & 0xFFF
#     size == 0xFFF 이면 이어지는 4바이트가 실제 크기
#   본문 텍스트 태그: HWPTAG_PARA_TEXT = HWPTAG_BEGIN(0x10) + 51 = 67
# ─────────────────────────────────────────────────────────────────────────────

HWPTAG_PARA_TEXT = 67

# 제어문자 분류 (HWP 5.0 명세)
_CTRL_CHAR = {0, 10, 13, 24, 25, 26, 27, 28, 29, 30, 31}       # 1워드
_CTRL_INLINE = {4, 5, 6, 7, 8, 9, 19, 20}                       # 8워드
_CTRL_EXTENDED = {1, 2, 3, 11, 12, 14, 15, 16, 17, 18, 21, 22, 23}  # 8워드


def _decode_para_text(payload: bytes) -> str:
    """PARA_TEXT 레코드 페이로드(UTF-16LE + 제어문자)를 문자열로.

    코드 단위마다 chr() 을 부르면 BMP 밖 문자의 서로게이트 쌍이 깨져
    UTF-8 로 저장할 때 UnicodeEncodeError 가 난다(실측 192건).
    본문 코드 단위를 바이트로 모아 마지막에 한 번에 디코딩한다.
    """
    buf = bytearray()
    n = len(payload) // 2
    i = 0
    while i < n:
        code = struct.unpack_from("<H", payload, i * 2)[0]
        if code >= 32:
            buf += payload[i * 2:i * 2 + 2]
            i += 1
        elif code in _CTRL_CHAR:
            if code in (10, 13):
                buf += b"\n\x00"
            i += 1
        elif code in _CTRL_INLINE or code in _CTRL_EXTENDED:
            i += 8          # 제어문자 1 + 파라미터 6 + 종료문자 1
        else:
            i += 1
    return bytes(buf).decode("utf-16-le", errors="replace")


def _iter_records(data: bytes):
    """섹션 스트림에서 (tag_id, payload) 순회."""
    i, n = 0, len(data)
    while i + 4 <= n:
        h = struct.unpack_from("<I", data, i)[0]
        i += 4
        tag = h & 0x3FF
        size = (h >> 20) & 0xFFF
        if size == 0xFFF:
            if i + 4 > n:
                break
            size = struct.unpack_from("<I", data, i)[0]
            i += 4
        if i + size > n:
            break
        yield tag, data[i:i + size]
        i += size


def extract_hwp(path: Path) -> tuple[str, str]:
    """HWP 5.x → (텍스트, 비고). 실패 시 예외를 올린다."""
    import olefile
    ole = olefile.OleFileIO(str(path))
    try:
        entries = {"/".join(e) for e in ole.listdir()}

        if not any(e.startswith("BodyText") for e in entries):
            if any(e.startswith("ViewText") for e in entries):
                raise RuntimeError("배포용(암호화) 문서 — BodyText 없음")
            raise RuntimeError("BodyText 스트림 없음")

        # 압축 여부
        compressed = True
        if "FileHeader" in entries:
            fh = ole.openstream("FileHeader").read()
            if len(fh) >= 40:
                flags = struct.unpack_from("<I", fh, 36)[0]
                compressed = bool(flags & 0x01)

        sections = sorted(
            (e for e in entries if e.startswith("BodyText/Section")),
            key=lambda s: int(re.sub(r"\D", "", s.split("Section")[-1]) or 0))

        parts = []
        for sec in sections:
            raw = ole.openstream(sec).read()
            if compressed:
                try:
                    raw = zlib.decompress(raw, -15)
                except zlib.error:
                    # 플래그가 거짓말인 경우가 있다. 비압축으로 재시도.
                    pass
            buf = []
            for tag, payload in _iter_records(raw):
                if tag == HWPTAG_PARA_TEXT:
                    buf.append(_decode_para_text(payload))
            parts.append("\n".join(buf))

        text = "\n".join(parts)

        # 본문이 비었으면 미리보기 텍스트로라도 확인 (E2 판정 근거용)
        note = ""
        if not text.strip() and "PrvText" in entries:
            prv = ole.openstream("PrvText").read().decode("utf-16-le", "ignore")
            if prv.strip():
                note = "본문 추출 0자 · PrvText에는 내용 있음"
        return text, note
    finally:
        ole.close()


# ─────────────────────────────────────────────────────────────────────────────
# HWPX 추출 (zip + XML)
# ─────────────────────────────────────────────────────────────────────────────

def extract_hwpx(path: Path) -> tuple[str, str]:
    import xml.etree.ElementTree as ET
    with zipfile.ZipFile(path) as z:
        names = [n for n in z.namelist()
                 if re.match(r"Contents/section\d+\.xml$", n)]
        if not names:
            # 일부 산출물은 소문자/다른 경로를 쓴다
            names = [n for n in z.namelist()
                     if re.search(r"section\d+\.xml$", n, re.I)]
        if not names:
            raise RuntimeError("section XML 없음 (HWPX 아님)")
        names.sort(key=lambda s: int(re.sub(r"\D", "", s.split("section")[-1]) or 0))

        parts = []
        for nm in names:
            root = ET.fromstring(z.read(nm))
            buf = []
            for el in root.iter():
                # 네임스페이스가 붙으므로 로컬명으로 판정
                tag = el.tag.rsplit("}", 1)[-1]
                if tag == "t" and el.text:
                    buf.append(el.text)
                elif tag == "p":
                    buf.append("\n")
            parts.append("".join(buf))
    return "\n".join(parts), ""


# ─────────────────────────────────────────────────────────────────────────────
# PDF 추출
# ─────────────────────────────────────────────────────────────────────────────

def extract_pdf(path: Path) -> tuple[str, str]:
    import fitz
    doc = fitz.open(str(path))
    try:
        pages = [doc.load_page(i).get_text("text") for i in range(doc.page_count)]
        note = f"{doc.page_count}p"
        return "\n".join(pages), note
    finally:
        doc.close()


# ─────────────────────────────────────────────────────────────────────────────
# 품질 판정 (E2 후보 선별)
# ─────────────────────────────────────────────────────────────────────────────

def quality_flags(text: str) -> list[str]:
    flags = []
    t = text.strip()
    if not t:
        flags.append("0자")
        return flags
    if len(t) < MIN_CHARS:
        flags.append(f"{len(t)}자(임계 {MIN_CHARS} 미만)")
    hr = hangul_ratio(t)
    if hr < MIN_HANGUL_RATIO:
        flags.append(f"한글비율 {hr:.2f}")
    # 반복 문자열 (OCR 환각·추출 오류에서 나타나는 패턴)
    if len(t) >= 200:
        chunk = t[50:70]
        if chunk.strip() and t.count(chunk) >= REPEAT_THRESHOLD:
            flags.append(f"반복문자열 {t.count(chunk)}회")
    return flags


# ─────────────────────────────────────────────────────────────────────────────
# 워커 (multiprocessing — 모듈 최상위 함수여야 pickle 된다)
# ─────────────────────────────────────────────────────────────────────────────

def parse_one(job: tuple) -> dict:
    src_s, dst_s = job
    src, dst = Path(src_s), Path(dst_s)
    r = {"src": src_s, "dst": dst_s, "name": src.name,
         "fmt": "", "chars": 0, "status": "", "note": "", "flags": ""}
    try:
        with open(src, "rb") as f:
            head = f.read(8)
        kind = sniff(head)
        declared = src.suffix.lstrip(".").lower()

        if kind == "ole":
            r["fmt"] = "hwp"
            text, note = extract_hwp(src)
        elif kind == "zip":
            if declared in ("hwpx",) or True:
                # zip 컨테이너는 hwpx 로 시도하고, 실패하면 아래 예외로 떨어진다
                r["fmt"] = "hwpx"
                text, note = extract_hwpx(src)
        elif kind == "pdf":
            r["fmt"] = "pdf"
            text, note = extract_pdf(src)
        else:
            raise RuntimeError(f"지원하지 않는 포맷 (magic={head[:4]!r})")

        text = unicodedata.normalize("NFC", text)
        text = re.sub(r"[ \t]+", " ", text)
        text = re.sub(r"\n{3,}", "\n\n", text).strip()

        dst.parent.mkdir(parents=True, exist_ok=True)
        dst.write_text(text, encoding="utf-8")

        r["chars"] = len(text)
        r["note"] = note
        fl = quality_flags(text)
        r["flags"] = " · ".join(fl)
        r["status"] = "E2" if fl else "ok"
    except Exception as e:
        r["status"] = "fail"
        r["note"] = f"{type(e).__name__}: {e}"
    return r


# ─────────────────────────────────────────────────────────────────────────────
# 상태 DB
# ─────────────────────────────────────────────────────────────────────────────

class ParseState:
    def __init__(self, path: Path):
        self.con = sqlite3.connect(str(path))
        self.con.execute("""
            CREATE TABLE IF NOT EXISTS parsed (
                src TEXT PRIMARY KEY, dst TEXT, fmt TEXT,
                chars INTEGER, status TEXT, note TEXT, flags TEXT, ts TEXT
            )""")
        self.con.commit()

    def done(self, src: str) -> bool:
        row = self.con.execute(
            "SELECT status, chars FROM parsed WHERE src=?", (src,)).fetchone()
        # 완료 = 성공 또는 E2 판정까지 끝난 것. 실패는 다시 시도한다.
        return bool(row and row[0] in ("ok", "E2") and (row[1] or 0) >= 0)

    def mark(self, r: dict):
        self.con.execute(
            "INSERT OR REPLACE INTO parsed VALUES (?,?,?,?,?,?,?,?)",
            (r["src"], r["dst"], r["fmt"], r["chars"], r["status"],
             r["note"], r["flags"],
             datetime.now().isoformat(timespec="seconds")))
        self.con.commit()

    def counts(self) -> dict:
        out = {}
        for status, n in self.con.execute(
                "SELECT status, COUNT(*) FROM parsed GROUP BY status"):
            out[status] = n
        return out

    def rows(self, status=None):
        q = "SELECT src, dst, fmt, chars, status, note, flags, ts FROM parsed"
        p = []
        if status:
            q += " WHERE status=?"
            p.append(status)
        return self.con.execute(q, p).fetchall()


# ─────────────────────────────────────────────────────────────────────────────
# 수집
# ─────────────────────────────────────────────────────────────────────────────

def collect_jobs(indir: Path, outdir: Path, recursive: bool) -> list[tuple]:
    it = indir.rglob("*") if recursive else indir.glob("*")
    jobs = []
    for p in sorted(it):
        if not p.is_file():
            continue
        ext = p.suffix.lstrip(".").lower()
        if ext not in PARSE_EXTS:
            continue
        # 입력 트리 구조를 출력에 그대로 옮긴다 (연도 하위폴더 유지)
        rel = p.relative_to(indir)
        dst = outdir / rel.parent / (p.stem + ".txt")
        jobs.append((str(p), str(dst)))
    return jobs


def fmt_eta(sec: float) -> str:
    if sec < 60:
        return f"{sec:.0f}초"
    if sec < 3600:
        return f"{sec/60:.0f}분"
    return f"{sec/3600:.1f}시간"


def bar(done: int, total: int, width: int = 30) -> str:
    if total <= 0:
        return "─" * width
    n = int(min(1.0, done / total) * width)
    return "█" * n + "░" * (width - n)


def run(indir: Path, outdir: Path, workers: int, recursive: bool,
        resume: bool, limit: int = 0):
    outdir.mkdir(parents=True, exist_ok=True)
    state = ParseState(outdir / "parse_state.db")

    jobs = collect_jobs(indir, outdir, recursive)
    total_found = len(jobs)
    if resume:
        jobs = [j for j in jobs if not state.done(j[0])]
    if limit:
        jobs = jobs[:limit]

    skipped = total_found - len(jobs)
    print(f"입력 {indir}")
    print(f"출력 {outdir}")
    print(f"대상 {total_found}개 · 이미완료 {skipped}개 · 처리 {len(jobs)}개 "
          f"· 워커 {workers}\n")
    if not jobs:
        print("처리할 파일이 없습니다.")
        report(state, outdir)
        return

    t0 = time.time()
    agg = {"ok": 0, "E2": 0, "fail": 0}
    fmts = {}
    chars_total = 0

    # 워커 하나가 죽어도 전체가 죽지 않게 격리한다.
    # 손상된 HWP 가 파서를 죽이는 일이 실제로 있다.
    with mp.Pool(processes=workers, maxtasksperchild=200) as pool:
        for i, r in enumerate(pool.imap_unordered(parse_one, jobs, chunksize=4), 1):
            state.mark(r)
            agg[r["status"]] = agg.get(r["status"], 0) + 1
            if r["fmt"]:
                fmts[r["fmt"]] = fmts.get(r["fmt"], 0) + 1
            chars_total += r["chars"]

            el = time.time() - t0
            rate = i / el if el > 0 else 0
            eta = (len(jobs) - i) / rate if rate > 0 else 0
            if i % 5 == 0 or i == len(jobs):
                print(f"\r  {bar(i, len(jobs))} {i}/{len(jobs)}  "
                      f"ok {agg.get('ok',0)} · E2 {agg.get('E2',0)} · "
                      f"실패 {agg.get('fail',0)}  "
                      f"{rate:.1f}건/초 · 남은 {fmt_eta(eta)}   ",
                      end="", flush=True)
            if r["status"] == "fail":
                print(f"\n    실패 {r['name'][:60]} — {r['note'][:80]}")

    print("\n")
    el = time.time() - t0
    print(f"완료 {len(jobs)}건 · {fmt_eta(el)} · 평균 {el/max(1,len(jobs)):.2f}초/건")
    print(f"포맷 {fmts}")
    print(f"총 글자수 {chars_total:,} · 평균 {chars_total//max(1,agg.get('ok',1)):,}자")
    report(state, outdir)


def report(state: ParseState, outdir: Path):
    c = state.counts()
    total = sum(c.values())
    print()
    print(f"누적 상태: ok {c.get('ok',0)} · E2 {c.get('E2',0)} · "
          f"fail {c.get('fail',0)} (총 {total})")
    if total:
        e2r = (c.get("E2", 0) + c.get("fail", 0)) / total * 100
        print(f"E2+실패 비율 {e2r:.2f}%")

    # E2 명단 — 조용히 넘기지 않는다
    rows = state.rows("E2") + state.rows("fail")
    if rows:
        p = outdir / "예외_E2_추출실패.csv"
        with io.open(p, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f)
            w.writerow(["번호", "등록일", "파일명", "포맷", "글자수",
                        "상태", "사유", "원본경로"])
            for src, dst, fmt, chars, status, note, flags, ts in rows:
                nm = Path(src).name
                h = parse_filename_header(nm)
                w.writerow([h[0] if h else "", h[1] if h else "", nm, fmt,
                            chars, status, flags or note, src])
        print(f"E2 명단: {p}")
        for src, dst, fmt, chars, status, note, flags, ts in rows[:15]:
            print(f"   {status:<5} {Path(src).name[:56]:<58} "
                  f"{chars:>6}자  {(flags or note)[:44]}")
        if len(rows) > 15:
            print(f"   … 외 {len(rows)-15}건 (CSV 참조)")


def status_only(outdir: Path):
    dbp = outdir / "parse_state.db"
    if not dbp.exists():
        print(f"상태 DB 없음: {dbp}")
        return
    report(ParseState(dbp), outdir)


def probe(indir: Path, recursive: bool, n: int = 10):
    """샘플 몇 건만 추출해 결과를 눈으로 확인. 저장하지 않는다."""
    it = indir.rglob("*") if recursive else indir.glob("*")
    files = [p for p in sorted(it)
             if p.is_file() and p.suffix.lstrip(".").lower() in PARSE_EXTS][:n]
    print(f"시험 추출 {len(files)}건\n")
    for p in files:
        with open(p, "rb") as f:
            head = f.read(8)
        kind = sniff(head)
        try:
            if kind == "ole":
                text, note = extract_hwp(p)
            elif kind == "zip":
                text, note = extract_hwpx(p)
            elif kind == "pdf":
                text, note = extract_pdf(p)
            else:
                print(f"  [{p.name[:50]}] 미지원 magic={head[:4]!r}")
                continue
            text = unicodedata.normalize("NFC", text).strip()
            fl = quality_flags(text)
            print(f"  [{kind}] {p.name[:58]}")
            print(f"      {len(text):,}자 · 한글 {hangul_ratio(text):.2f}"
                  + (f" · {note}" if note else "")
                  + (f"  ⚠ {' · '.join(fl)}" if fl else ""))
            print(f"      {text[:150].replace(chr(10), ' ')}")
        except Exception as e:
            print(f"  [{kind}] {p.name[:58]}\n      실패 {type(e).__name__}: {e}")
        print()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input")
    ap.add_argument("--output")
    ap.add_argument("--workers", type=int,
                    default=max(1, (os.cpu_count() or 4) - 1))
    ap.add_argument("--recursive", action="store_true", default=True)
    ap.add_argument("--no-recursive", dest="recursive", action="store_false")
    ap.add_argument("--no-resume", dest="resume", action="store_false",
                    default=True)
    ap.add_argument("--limit", type=int, default=0)
    ap.add_argument("--probe", action="store_true")
    ap.add_argument("--status", action="store_true")
    a = ap.parse_args()

    if a.probe:
        if not a.input:
            ap.error("--probe 에는 --input 이 필요합니다")
        probe(Path(a.input), a.recursive)
        return
    if a.status:
        if not a.output:
            ap.error("--status 에는 --output 이 필요합니다")
        status_only(Path(a.output))
        return
    if not a.input or not a.output:
        ap.error("--input 과 --output 이 필요합니다")
    run(Path(a.input), Path(a.output), a.workers, a.recursive,
        a.resume, a.limit)


if __name__ == "__main__":
    mp.freeze_support()
    main()
