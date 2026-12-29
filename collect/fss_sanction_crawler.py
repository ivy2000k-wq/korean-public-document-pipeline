# [공개판] 보안 마스킹: 검사 결과 가릴 비밀값이나 개인정보가 없었음.
# API 키와 비밀번호는 코드에 두지 않고, 수집한 자료와 분석 결과도 이 저장소에 넣지 않았다.
"""
금감원 검사제재현황 크롤러  (build 2026-07-11)
─────────────────────────────────────────────────────────
출처: https://www.fss.or.kr/fss/job/openInfo/list.do (menuNo=200476)
      "검사제재현황" 목록 — 2008-01-01 이후 전 건 단일 menuNo 아래 조회됨(별도 과거 메뉴 불필요, F12 실측 확인).

방식: 순수 GET + BeautifulSoup (AJAX 아님, 정규화 잘 되어있어 API/Gemini 불필요)
  1단계 목록 수집  : list.do  pageIndex 순회 → examMgmtNo/emOpenSeq/기관명/조치일/부서/조회수
  2단계 상세 수집  : view.do  examMgmtNo+emOpenSeq → 금융기관명/제재조치일 확인 + PDF 첨부링크
  3단계 PDF 다운로드: href 그대로 GET (path/file 파라미터 이미 인코딩되어 있어 재조합 불필요)
  4단계 PDF 텍스트 집계: pdfplumber로 "3. 제재조치내용" 표에서 기관/임원/직원 행 텍스트 + 인원수(N명 합)
                        + 임원 텍스트 내 중징계 키워드(해임권고/직무정지/문책경고) 매칭 여부만 표시.
                        → 최종 등급 분류·비율 계산은 연구자 판단 필요(연구 변수이므로 자동 확정하지 않음).

출력: {산출물명}_{yymmdd_HHMMSS}.xlsx  — "목록" / "PDF집계" 2개 시트
      pdfs/{examMgmtNo}_{emOpenSeq}_{원본파일명}.pdf 원본 보관 (검증·재파싱용)

설치: pip install customtkinter requests beautifulsoup4 pdfplumber openpyxl pillow
"""

import os
import re
import sys
import time
import threading
from datetime import datetime
from pathlib import Path
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
import customtkinter as ctk
import tkinter as tk
from tkinter import filedialog, messagebox

try:
    from PIL import Image, ImageFilter, ImageDraw, ImageTk as _ImageTk
    _PIL_OK = True
except ImportError:
    _PIL_OK = False

try:
    import pdfplumber
    _PDFPLUMBER_OK = True
except ImportError:
    _PDFPLUMBER_OK = False

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

BUILD_DATE = "2026-07-11"

# ── 색상 (기존 프로젝트 톤 재사용) ──────────────────────────────────────────────
BG      = "#07070f"
CARD    = "#0d0d1a"
SURFACE = "#141428"
BORDER  = "#252545"
TEXT    = "#ededff"
MUTED   = "#8888bb"
ACCENT  = "#a78bfa"
SUCCESS = "#34d399"
WARNING = "#fbbf24"
DANGER  = "#f87171"

_SPECTRUM = [
    "#e879f9", "#d946ef", "#c084fc", "#a78bfa",
    "#818cf8", "#6366f1", "#60a5fa", "#38bdf8",
    "#22d3ee", "#2dd4bf", "#34d399", "#4ade80",
    "#34d399", "#2dd4bf", "#22d3ee", "#38bdf8",
    "#60a5fa", "#818cf8", "#a78bfa", "#c084fc",
    "#d946ef", "#e879f9",
]
_BEATS = [38, 34, 30, 26, 24, 26, 30, 34, 38, 42, 38]


def _hex_rgb(h: str) -> tuple:
    return (int(h[1:3], 16), int(h[3:5], 16), int(h[5:7], 16))


if _PIL_OK:
    class GlowButton(tk.Canvas):
        _GLOW_PAD    = 22
        _BLUR_RADIUS = 14

        def __init__(self, parent, text: str, command, btn_height: int = 44, font_size: int = 14):
            total_h = btn_height + self._GLOW_PAD * 2
            super().__init__(parent, height=total_h, highlightthickness=0, bg=BG, cursor="hand2")
            self._text      = text
            self._command   = command
            self._btn_h     = btn_height
            self._font_size = font_size
            self._idx       = 0
            self._beat_idx  = 0
            self._job       = None
            self._hovering  = False
            self._intensity = 0.0
            self._disabled  = False
            self._photo     = None
            self.bind("<Configure>", lambda _: self._draw())
            self.bind("<Enter>",     self._on_enter)
            self.bind("<Leave>",     self._on_leave)
            self.bind("<Button-1>",  self._on_click)

        def _on_enter(self, _=None):
            if self._disabled:
                return
            self._hovering = True
            if self._job is None:
                self._animate()

        def _on_leave(self, _=None):
            self._hovering = False

        def _on_click(self, _=None):
            if not self._disabled:
                self._command()

        def _animate(self):
            if self._hovering:
                self._intensity = min(1.0, self._intensity + 0.18)
            else:
                self._intensity -= 0.11
                if self._intensity <= 0:
                    self._intensity = 0.0
                    self._job = None
                    self._draw()
                    return
            self._draw()
            interval = _BEATS[self._beat_idx % len(_BEATS)]
            self._idx      += 1
            self._beat_idx += 1
            self._job = self.after(interval, self._animate)

        def _draw(self):
            self.delete("all")
            w = self.winfo_width()
            h = self.winfo_height()
            if w <= 1:
                return
            pad = self._GLOW_PAD
            bx0, by0 = pad, pad
            bx1, by1 = w - pad, pad + self._btn_h
            color   = _SPECTRUM[self._idx % len(_SPECTRUM)]
            bg_rgb  = _hex_rgb(BG)
            col_rgb = _hex_rgb(color)
            img = Image.new("RGB", (w, h), bg_rgb)
            if self._intensity > 0:
                glow = Image.new("RGB", (w, h), bg_rgb)
                ImageDraw.Draw(glow).rectangle([bx0, by0, bx1, by1], fill=col_rgb)
                radius = max(1, int(self._BLUR_RADIUS * self._intensity))
                glow   = glow.filter(ImageFilter.GaussianBlur(radius=radius))
                alpha  = min(1.0, self._intensity * 0.92)
                img    = Image.blend(img, glow, alpha=alpha)
            ImageDraw.Draw(img).rectangle([bx0, by0, bx1, by1], fill=col_rgb)
            self._photo = _ImageTk.PhotoImage(img)
            self.create_image(0, 0, anchor="nw", image=self._photo)
            self.create_text(
                (bx0 + bx1) // 2, (by0 + by1) // 2,
                text=self._text, fill="#07070f",
                font=("", self._font_size, "bold"),
            )

        def configure(self, state=None, text=None, **_):
            if state == "disabled":
                self._disabled  = True
                self._hovering  = False
                self._intensity = 0.0
                self._draw()
            elif state == "normal":
                self._disabled = False
            if text is not None:
                self._text = text
                self._draw()

        def cget(self, key):
            if key == "state":
                return "disabled" if self._disabled else "normal"
            return ""

else:
    class GlowButton(ctk.CTkButton):
        def __init__(self, parent, text: str, command, btn_height: int = 44, font_size: int = 14):
            super().__init__(
                parent, text=text, command=command,
                font=ctk.CTkFont(size=font_size, weight="bold"),
                height=btn_height, corner_radius=8,
                fg_color=ACCENT, hover_color=ACCENT, text_color="#07070f",
            )
            self._idx = self._beat_idx = 0
            self._job = None
            self.bind("<Enter>", self._start)
            self.bind("<Leave>", self._stop)

        def _start(self, _=None):
            if self._job is None and str(self.cget("state")) == "normal":
                self._tick()

        def _stop(self, _=None):
            if self._job:
                self.after_cancel(self._job)
                self._job = None
            self._idx = 0
            super().configure(fg_color=ACCENT)

        def _tick(self):
            super().configure(fg_color=_SPECTRUM[self._idx % len(_SPECTRUM)])
            interval = _BEATS[self._beat_idx % len(_BEATS)]
            self._idx += 1; self._beat_idx += 1
            self._job = self.after(interval, self._tick)

        def configure(self, state=None, **kwargs):
            if state == "disabled":
                self._stop()
            if state is not None:
                kwargs["state"] = state
            if kwargs:
                super().configure(**kwargs)


def _sec(parent, text: str):
    ctk.CTkLabel(
        parent, text=text,
        font=ctk.CTkFont(size=11, weight="bold"),
        text_color=MUTED, anchor="w",
    ).pack(fill="x", padx=2, pady=(10, 3))


class StopSignal:
    def __init__(self):
        self._event = threading.Event()

    def request(self):
        self._event.set()

    def is_set(self) -> bool:
        return self._event.is_set()


# ── 크롤러 코어 ──────────────────────────────────────────────────────────────

BASE_URL  = "https://www.fss.or.kr"
LIST_URL  = f"{BASE_URL}/fss/job/openInfo/list.do"
MENU_NO   = "200476"
DELAY     = 0.4   # 목록 페이지 간 대기(초)
DETAIL_DELAY = 0.5  # 상세+PDF 요청 간 대기(초)

_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
}

# PDF "3. 제재조치내용" 표에서 기관/임원/직원 행 추출용
_SECTION_RE = re.compile(
    r"3\.\s*제재조치내용(.*?)(?:4\.\s*제재대상\s*사실|$)", re.S
)
_ROW_RE = re.compile(
    r"^(기\s*관|임\s*원|직\s*원)\b(.*)$"
)
_COUNT_RE = re.compile(r"(\d+)\s*명")
_HEAVY_RE = re.compile(r"해임권고|직무정지|문책경고")


def _parse_pdf_sections(text: str) -> dict:
    """PDF 텍스트에서 기관/임원/직원 제재내용 행을 분리.
    반환: {"기관": {"text":.., "count":n}, "임원": {...}, "직원": {...}, "임원_중징계여부": bool}
    """
    result = {
        "기관": {"text": "", "count": 0},
        "임원": {"text": "", "count": 0},
        "직원": {"text": "", "count": 0},
        "임원_중징계여부": False,
    }
    m = _SECTION_RE.search(text)
    if not m:
        return result
    block = m.group(1)
    lines = [ln.strip() for ln in block.splitlines() if ln.strip()]
    current_key = None
    for ln in lines:
        if ln.startswith("제재대상") and "제재내용" in ln:
            continue  # 표 헤더
        rm = _ROW_RE.match(ln)
        if rm:
            label = rm.group(1).replace(" ", "")
            current_key = label
            rest = rm.group(2).strip()
            if current_key in result:
                result[current_key]["text"] = (result[current_key]["text"] + " " + rest).strip()
        elif current_key and current_key in result:
            result[current_key]["text"] = (result[current_key]["text"] + " " + ln).strip()

    for key in ("기관", "임원", "직원"):
        counts = [int(n) for n in _COUNT_RE.findall(result[key]["text"])]
        result[key]["count"] = sum(counts)

    result["임원_중징계여부"] = bool(_HEAVY_RE.search(result["임원"]["text"]))
    return result


def crawl_list(
    sdate: str,
    edate: str,
    log_fn=None,
    stop: StopSignal = None,
    page_from: int = 1,
    page_to: int = None,
) -> list:
    """목록 페이지 순회 → 각 항목 dict 리스트."""
    if log_fn is None:
        log_fn = print
    if stop is None:
        stop = StopSignal()

    session = requests.Session()
    session.headers.update(_HEADERS)

    results = []
    page = page_from
    max_page = None

    while not stop.is_set():
        if page_to and page > page_to:
            log_fn(f"  → 지정 범위 끝({page_to}페이지) 도달, 종료")
            break
        params = {
            "menuNo": MENU_NO, "pageIndex": str(page),
            "sdate": sdate, "edate": edate,
            "searchCnd": "4", "searchWrd": "",
        }
        try:
            r = session.get(LIST_URL, params=params, timeout=15)
            if r.status_code != 200:
                log_fn(f"  → HTTP {r.status_code}, 중단")
                break
            r.encoding = "utf-8"
            html = r.text
        except Exception as e:
            log_fn(f"  → 목록 요청 오류(p.{page}): {e}")
            break

        s = BeautifulSoup(html, "html.parser")

        if max_page is None:
            m = re.search(r"전체\s*<em>(\d+)</em>건.*?<em>\d+</em>/(\d+)\s*페이지", html, re.S)
            if m:
                total_cnt, max_page = int(m.group(1)), int(m.group(2))
                log_fn(f"[목록] 전체 {total_cnt}건 / {max_page}페이지 (기간 {sdate}~{edate})")
            else:
                max_page = 1

        rows = s.select(".bd-list table tbody tr")
        page_items = 0
        for tr in rows:
            tds = tr.find_all("td")
            if len(tds) < 6:
                continue
            no       = tds[0].get_text(strip=True)
            org_name = tds[1].get_text(strip=True)
            req_date = tds[2].get_text(strip=True)
            a_tag    = tds[3].find("a", href=True)
            dept     = tds[4].get_text(strip=True)
            views    = tds[5].get_text(strip=True)
            if not a_tag:
                continue
            m_ids = re.search(r"examMgmtNo=(\d+)&emOpenSeq=(\d+)", a_tag["href"])
            if not m_ids:
                continue
            exam_no, open_seq = m_ids.group(1), m_ids.group(2)
            results.append({
                "no": no,
                "org_name_list": org_name,
                "req_date": req_date,
                "dept": dept,
                "views": views,
                "examMgmtNo": exam_no,
                "emOpenSeq": open_seq,
            })
            page_items += 1

        log_fn(f"  페이지 {page}/{max_page or '?'}  — {page_items}건")

        if max_page and page >= max_page:
            break
        page += 1
        time.sleep(DELAY)

    log_fn(f"[목록] 총 {len(results)}건 수집 완료")
    return results


def crawl_detail_and_pdf(
    item: dict,
    pdf_dir: Path,
    do_download: bool,
    do_parse: bool,
    session: requests.Session,
    log_fn=None,
) -> dict:
    """상세페이지 조회 → PDF 다운로드/파싱 → item에 필드 추가해서 반환."""
    if log_fn is None:
        log_fn = print

    out = dict(item)
    out.update({
        "org_name_detail": "", "sanction_date": "",
        "pdf_files": "", "pdf_status": "미수집",
        "기관_텍스트": "", "기관_인원수": "",
        "임원_텍스트": "", "임원_인원수": "",
        "직원_텍스트": "", "직원_인원수": "",
        "임원_중징계키워드": "",
    })

    view_url = f"{BASE_URL}/fss/job/openInfo/view.do"
    params = {
        "menuNo": MENU_NO, "sdate": "", "edate": "", "searchCnd": "4", "searchWrd": "",
        "pageIndex": "1", "examMgmtNo": item["examMgmtNo"], "emOpenSeq": item["emOpenSeq"],
    }
    try:
        r = session.get(view_url, params=params, timeout=15)
        r.encoding = "utf-8"
        html = r.text
    except Exception as e:
        out["pdf_status"] = f"상세페이지 오류: {e}"
        return out

    s = BeautifulSoup(html, "html.parser")
    view_box = s.select_one(".bd-view")
    if view_box:
        dls = view_box.find_all("dl")
        for dl in dls:
            dt = dl.find("dt")
            dd = dl.find("dd")
            if not dt or not dd:
                continue
            label = dt.get_text(strip=True)
            val = dd.get_text(strip=True)
            if "금융기관명" in label or "금융회사명" in label:
                out["org_name_detail"] = val
            elif "제재조치일" in label:
                out["sanction_date"] = val

    file_links = s.select(".file-list__set__item a[href]")
    if not file_links:
        out["pdf_status"] = "PDF 없음"
        return out

    if not do_download:
        out["pdf_status"] = "PDF 미다운로드(옵션 꺼짐)"
        out["pdf_files"] = "; ".join(a.get_text(strip=True) for a in file_links)
        return out

    pdf_dir.mkdir(parents=True, exist_ok=True)
    saved_names = []
    parsed_texts = []

    for idx, a in enumerate(file_links, 1):
        href = a["href"]
        full_url = urljoin(BASE_URL, href)
        m_name = re.search(r"[?&]file=([^&]+)", href)
        orig_name = requests.utils.unquote(m_name.group(1)) if m_name else f"{item['examMgmtNo']}_{idx}.pdf"
        safe_name = re.sub(r'[\\/:*?"<>|]', "_", orig_name)
        local_name = f"{item['examMgmtNo']}_{item['emOpenSeq']}_{safe_name}"
        local_path = pdf_dir / local_name

        if not local_path.exists():
            try:
                pr = session.get(full_url, timeout=30)
                if pr.status_code == 200:
                    local_path.write_bytes(pr.content)
                else:
                    log_fn(f"  ⚠ PDF 다운로드 실패 HTTP {pr.status_code}: {orig_name}")
                    continue
            except Exception as e:
                log_fn(f"  ⚠ PDF 다운로드 오류({item['examMgmtNo']}): {e}")
                continue

        saved_names.append(local_name)

        if do_parse and _PDFPLUMBER_OK:
            try:
                with pdfplumber.open(local_path) as pdf:
                    txt = "\n".join((p.extract_text() or "") for p in pdf.pages)
                parsed_texts.append(txt)
            except Exception as e:
                log_fn(f"  ⚠ PDF 파싱 실패({item['examMgmtNo']}): {e}")

    out["pdf_files"] = "; ".join(saved_names) if saved_names else ""
    out["pdf_status"] = "다운로드완료" if saved_names else "다운로드실패"

    if do_parse and parsed_texts:
        merged = "\n".join(parsed_texts)
        if len(merged.strip()) < 20:
            out["pdf_status"] += " / 텍스트추출0(스캔본 의심)"
        else:
            sec = _parse_pdf_sections(merged)
            out["기관_텍스트"]  = sec["기관"]["text"]
            out["기관_인원수"]  = sec["기관"]["count"]
            out["임원_텍스트"]  = sec["임원"]["text"]
            out["임원_인원수"]  = sec["임원"]["count"]
            out["직원_텍스트"]  = sec["직원"]["text"]
            out["직원_인원수"]  = sec["직원"]["count"]
            out["임원_중징계키워드"] = "Y" if sec["임원_중징계여부"] else ""
    elif do_parse and not _PDFPLUMBER_OK:
        out["pdf_status"] += " / pdfplumber 미설치"

    return out


# ── Excel 저장 ────────────────────────────────────────────────────────────────

_FILL_HDR = PatternFill(fill_type="solid", fgColor="252545")

LIST_HEADERS = ["번호", "제재대상기관(목록)", "제재조치요구일", "관련부서", "조회수",
                "examMgmtNo", "emOpenSeq"]

DETAIL_HEADERS = [
    "examMgmtNo", "emOpenSeq", "제재대상기관(목록)", "금융기관명(상세)",
    "제재조치일", "연도", "PDF파일", "PDF상태",
    "기관_텍스트", "기관_인원수",
    "임원_텍스트", "임원_인원수", "임원_중징계키워드(해임권고/직무정지/문책경고)",
    "직원_텍스트", "직원_인원수",
]


def _style_header(ws, headers):
    for col, h in enumerate(headers, 1):
        c = ws.cell(1, col, h)
        c.font = Font(bold=True, color="EDEDFF", size=11)
        c.fill = _FILL_HDR
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 30
    ws.freeze_panes = "A2"


def save_excel(list_items: list, detail_items: list, out_path: str):
    wb = openpyxl.Workbook()

    ws1 = wb.active
    ws1.title = "목록"
    _style_header(ws1, LIST_HEADERS)
    for r, item in enumerate(list_items, 2):
        ws1.cell(r, 1, item.get("no", ""))
        ws1.cell(r, 2, item.get("org_name_list", ""))
        ws1.cell(r, 3, item.get("req_date", ""))
        ws1.cell(r, 4, item.get("dept", ""))
        ws1.cell(r, 5, item.get("views", ""))
        ws1.cell(r, 6, item.get("examMgmtNo", ""))
        ws1.cell(r, 7, item.get("emOpenSeq", ""))
    for col, w in zip(range(1, 8), [8, 26, 14, 20, 10, 14, 12]):
        ws1.column_dimensions[ws1.cell(1, col).column_letter].width = w

    ws2 = wb.create_sheet("PDF집계")
    _style_header(ws2, DETAIL_HEADERS)
    for r, item in enumerate(detail_items, 2):
        year = ""
        sd = item.get("sanction_date", "") or item.get("req_date", "")
        m = re.match(r"(\d{4})", sd)
        if m:
            year = m.group(1)
        ws2.cell(r, 1, item.get("examMgmtNo", ""))
        ws2.cell(r, 2, item.get("emOpenSeq", ""))
        ws2.cell(r, 3, item.get("org_name_list", ""))
        ws2.cell(r, 4, item.get("org_name_detail", ""))
        ws2.cell(r, 5, item.get("sanction_date", ""))
        ws2.cell(r, 6, year)
        ws2.cell(r, 7, item.get("pdf_files", ""))
        ws2.cell(r, 8, item.get("pdf_status", ""))
        ws2.cell(r, 9, item.get("기관_텍스트", ""))
        ws2.cell(r, 10, item.get("기관_인원수", ""))
        ws2.cell(r, 11, item.get("임원_텍스트", ""))
        ws2.cell(r, 12, item.get("임원_인원수", ""))
        ws2.cell(r, 13, item.get("임원_중징계키워드", ""))
        ws2.cell(r, 14, item.get("직원_텍스트", ""))
        ws2.cell(r, 15, item.get("직원_인원수", ""))
        for col in range(1, 16):
            ws2.cell(r, col).alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    widths = [14, 10, 22, 22, 12, 8, 40, 22, 40, 10, 40, 10, 16, 40, 10]
    for col, w in zip(range(1, 16), widths):
        ws2.column_dimensions[ws2.cell(1, col).column_letter].width = w

    wb.save(out_path)


# ── 메인 앱 ───────────────────────────────────────────────────────────────────

class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title(f"금감원 제재공시 크롤러  (build {BUILD_DATE})")
        self.geometry("820x880")
        self.resizable(False, False)
        self.configure(fg_color=BG)
        self._running  = False
        self._stop_req = False
        self._save_dir = str(Path.home() / "Downloads")
        self._base_dir = Path(__file__).parent
        self._build_ui()

    def _build_ui(self):
        hdr = ctk.CTkFrame(self, fg_color=CARD, corner_radius=0, height=54)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)
        ctk.CTkLabel(
            hdr, text="금감원 검사제재현황 크롤러",
            font=ctk.CTkFont(size=17, weight="bold"), text_color=TEXT,
        ).pack(side="left", padx=20)
        ctk.CTkLabel(
            hdr, text=f"build {BUILD_DATE}  ·  fss.or.kr 검사제재현황 (menuNo=200476)  ·  API 호출 없음",
            font=ctk.CTkFont(size=11), text_color=MUTED,
        ).pack(side="right", padx=20)
        ctk.CTkFrame(self, height=1, fg_color=BORDER, corner_radius=0).pack(fill="x")

        body = ctk.CTkFrame(self, fg_color="transparent")
        body.pack(fill="both", expand=True, padx=24, pady=14)

        # ── 수집 기간 ────────────────────────────────────────────────────────
        _sec(body, "수집 기간 (YYYY-MM-DD)  — 2008-01-01부터 전 건 동일 메뉴에서 조회됨(실측 확인)")
        date_row = ctk.CTkFrame(body, fg_color=CARD, corner_radius=8)
        date_row.pack(fill="x", pady=(0, 4))

        def _dent(parent, default):
            e = ctk.CTkEntry(parent, width=110, height=28, corner_radius=6,
                              fg_color=SURFACE, border_color=BORDER, text_color=TEXT)
            e.insert(0, default)
            return e

        ctk.CTkLabel(date_row, text="시작일", text_color=MUTED,
                     font=ctk.CTkFont(size=11)).grid(row=0, column=0, padx=(12, 6), pady=10)
        self.sdate_entry = _dent(date_row, "2008-01-01")
        self.sdate_entry.grid(row=0, column=1, padx=(0, 12))
        ctk.CTkLabel(date_row, text="종료일", text_color=MUTED,
                     font=ctk.CTkFont(size=11)).grid(row=0, column=2, padx=(0, 6))
        self.edate_entry = _dent(date_row, datetime.now().strftime("%Y-%m-%d"))
        self.edate_entry.grid(row=0, column=3, padx=(0, 12))

        ctk.CTkLabel(date_row, text="목록 페이지 범위(테스트용, 빈칸=전체)", text_color=MUTED,
                     font=ctk.CTkFont(size=11)).grid(row=1, column=0, columnspan=2, padx=(12, 6), pady=(0, 10), sticky="w")
        self.pfrom_entry = ctk.CTkEntry(date_row, width=60, height=26, corner_radius=6,
                                        fg_color=SURFACE, border_color=BORDER, text_color=TEXT)
        self.pfrom_entry.grid(row=1, column=2, pady=(0, 10))
        ctk.CTkLabel(date_row, text="~", text_color=MUTED).grid(row=1, column=3, pady=(0, 10))
        self.pto_entry = ctk.CTkEntry(date_row, width=60, height=26, corner_radius=6,
                                      fg_color=SURFACE, border_color=BORDER, text_color=TEXT)
        self.pto_entry.grid(row=1, column=4, pady=(0, 10), padx=(0, 12))

        # ── 옵션 ─────────────────────────────────────────────────────────────
        _sec(body, "옵션")
        opt_row = ctk.CTkFrame(body, fg_color="transparent")
        opt_row.pack(fill="x")
        self._chk_download = ctk.CTkCheckBox(
            opt_row, text="상세페이지 + PDF 다운로드", text_color=TEXT,
            fg_color=ACCENT, checkmark_color=BG,
        )
        self._chk_download.select()
        self._chk_download.pack(side="left", padx=(0, 20))
        self._chk_parse = ctk.CTkCheckBox(
            opt_row, text="PDF 텍스트 집계(기관/임원/직원 인원수·중징계키워드)", text_color=TEXT,
            fg_color=ACCENT, checkmark_color=BG,
        )
        self._chk_parse.select()
        self._chk_parse.pack(side="left")
        if not _PDFPLUMBER_OK:
            ctk.CTkLabel(body, text="⚠ pdfplumber 미설치 — PDF 집계 불가 (pip install pdfplumber)",
                         text_color=WARNING, font=ctk.CTkFont(size=11)).pack(fill="x", pady=(4, 0))

        # ── 저장 위치 ────────────────────────────────────────────────────────
        _sec(body, "저장 위치  (PDF 원본은 이 폴더 아래 pdfs/ 에 보관)")
        save_row = ctk.CTkFrame(body, fg_color="transparent")
        save_row.pack(fill="x")
        self.save_entry = ctk.CTkEntry(
            save_row, height=34, corner_radius=8,
            fg_color=SURFACE, border_color=BORDER, text_color=TEXT,
        )
        self.save_entry.insert(0, self._save_dir)
        self.save_entry.pack(side="left", fill="x", expand=True, padx=(0, 8))
        ctk.CTkButton(
            save_row, text="폴더 선택", width=80, height=34, corner_radius=8,
            fg_color=SURFACE, hover_color=BORDER, text_color=TEXT,
            border_width=1, border_color=BORDER,
            command=self._pick_dir,
        ).pack(side="left")

        # ── 진행 상태 ────────────────────────────────────────────────────────
        prog_card = ctk.CTkFrame(body, fg_color=CARD, corner_radius=10)
        prog_card.pack(fill="x", pady=(14, 0))
        info = ctk.CTkFrame(prog_card, fg_color="transparent")
        info.pack(fill="x", padx=14, pady=(10, 6))
        self.status_lbl = ctk.CTkLabel(
            info, text="대기 중", font=ctk.CTkFont(size=12), text_color=MUTED, anchor="w",
        )
        self.status_lbl.pack(side="left")
        self.count_lbl = ctk.CTkLabel(
            info, text="", font=ctk.CTkFont(size=12, family="Consolas"), text_color=MUTED,
        )
        self.count_lbl.pack(side="right")
        self.prog_bar = ctk.CTkProgressBar(
            prog_card, height=6, corner_radius=3,
            progress_color=ACCENT, fg_color=SURFACE,
        )
        self.prog_bar.set(0)
        self.prog_bar.pack(fill="x", padx=14, pady=(0, 12))

        # ── 버튼 ─────────────────────────────────────────────────────────────
        btn_row = ctk.CTkFrame(body, fg_color="transparent")
        btn_row.pack(fill="x", pady=(12, 0))
        self.run_btn = GlowButton(
            btn_row, text="수집 시작",
            command=self._on_run, btn_height=44, font_size=14,
        )
        self.run_btn.pack(side="left", fill="x", expand=True, padx=(0, 8))
        self.stop_btn = ctk.CTkButton(
            btn_row, text="중단", width=80, height=44, corner_radius=8,
            fg_color=SURFACE, hover_color=BORDER, text_color=MUTED,
            border_width=1, border_color=BORDER,
            state="disabled", command=self._on_stop,
        )
        self.stop_btn.pack(side="left")

        # ── 로그 ─────────────────────────────────────────────────────────────
        log_hdr = ctk.CTkFrame(body, fg_color="transparent")
        log_hdr.pack(fill="x", pady=(14, 4))
        ctk.CTkLabel(
            log_hdr, text="로그",
            font=ctk.CTkFont(size=11, weight="bold"), text_color=MUTED,
        ).pack(side="left", padx=2)
        ctk.CTkButton(
            log_hdr, text="지우기", width=52, height=22, corner_radius=6,
            fg_color=SURFACE, hover_color=BORDER, text_color=MUTED,
            font=ctk.CTkFont(size=11), command=self._clear_log,
        ).pack(side="right")
        self.log_box = ctk.CTkTextbox(
            body,
            font=ctk.CTkFont(size=11, family="Consolas"),
            fg_color=CARD, text_color="#adbac7",
            corner_radius=8, border_width=1, border_color=BORDER,
            state="disabled",
        )
        self.log_box.pack(fill="both", expand=True)

    # ── 헬퍼 ─────────────────────────────────────────────────────────────────

    def _clear_log(self):
        self.log_box.configure(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.configure(state="disabled")

    def _log(self, msg: str):
        ts = datetime.now().strftime("%H:%M:%S")
        def _w():
            self.log_box.configure(state="normal")
            self.log_box.insert("end", f"[{ts}]  {msg}\n")
            self.log_box.see("end")
            self.log_box.configure(state="disabled")
        self.after(0, _w)

    def _set_status(self, text: str, color: str = MUTED):
        self.after(0, lambda: self.status_lbl.configure(text=text, text_color=color))

    def _set_count(self, done: int, total: int):
        self.after(0, lambda: self.count_lbl.configure(text=f"{done}/{total}건"))
        if total:
            self.after(0, lambda: self.prog_bar.set(min(1.0, done / total)))

    def _pick_dir(self):
        d = filedialog.askdirectory(initialdir=self._save_dir)
        if d:
            self._save_dir = d
            self.save_entry.delete(0, "end")
            self.save_entry.insert(0, d)

    def _on_stop(self):
        self._stop_req = True
        self._log("중단 요청 — 현재 항목 처리 후 정지하고 지금까지 결과를 저장합니다.")
        self.stop_btn.configure(state="disabled")

    @staticmethod
    def _parse_int(entry):
        v = entry.get().strip()
        if not v:
            return None
        try:
            n = int(v)
            return n if n > 0 else None
        except ValueError:
            return None

    def _on_run(self):
        sdate = self.sdate_entry.get().strip()
        edate = self.edate_entry.get().strip()
        if not re.match(r"^\d{4}-\d{2}-\d{2}$", sdate) or not re.match(r"^\d{4}-\d{2}-\d{2}$", edate):
            messagebox.showwarning("입력 오류", "시작일/종료일은 YYYY-MM-DD 형식으로 입력해주세요.")
            return

        save_dir = self.save_entry.get().strip()
        if not save_dir or not os.path.isdir(save_dir):
            messagebox.showwarning("입력 오류", "유효한 저장 폴더를 선택해주세요.")
            return

        do_download = bool(self._chk_download.get())
        do_parse    = bool(self._chk_parse.get()) and do_download
        if do_parse and not _PDFPLUMBER_OK:
            messagebox.showwarning("입력 오류", "PDF 집계를 사용하려면 pdfplumber를 설치해주세요.\n(pip install pdfplumber)")
            return

        page_from = self._parse_int(self.pfrom_entry) or 1
        page_to   = self._parse_int(self.pto_entry)

        self.run_btn.configure(state="disabled")
        self.stop_btn.configure(state="normal")
        self._running  = True
        self._stop_req = False
        self.prog_bar.set(0)

        threading.Thread(
            target=self._worker,
            args=(sdate, edate, page_from, page_to, do_download, do_parse, save_dir),
            daemon=True,
        ).start()

    def _worker(self, sdate, edate, page_from, page_to, do_download, do_parse, save_dir):
        try:
            stop = StopSignal()

            def checked_log(msg):
                if self._stop_req:
                    stop.request()
                self._log(msg)

            self._set_status("목록 수집 중...", ACCENT)
            list_items = crawl_list(
                sdate, edate, log_fn=checked_log, stop=stop,
                page_from=page_from, page_to=page_to,
            )

            detail_items = []
            if do_download and list_items and not stop.is_set():
                self._set_status("상세/PDF 수집 중...", ACCENT)
                pdf_dir = Path(save_dir) / "pdfs"
                session = requests.Session()
                session.headers.update(_HEADERS)
                total = len(list_items)
                for i, item in enumerate(list_items, 1):
                    if stop.is_set():
                        checked_log(f"중단됨 ({i-1}/{total}건까지 처리)")
                        break
                    d = crawl_detail_and_pdf(
                        item, pdf_dir, do_download, do_parse, session, log_fn=checked_log,
                    )
                    detail_items.append(d)
                    self._set_count(i, total)
                    if i % 20 == 0:
                        checked_log(f"  ...{i}/{total}건 처리")
                    time.sleep(DETAIL_DELAY)

            if not list_items:
                self._log("수집된 목록이 없습니다.")
                self._set_status("완료 (0건)", MUTED)
                return

            ts = datetime.now().strftime("%y%m%d_%H%M%S")
            out_path = str(Path(save_dir) / f"제재공시_{sdate}_{edate}_{ts}.xlsx")
            self._log(f"Excel 저장 중... (목록 {len(list_items)}건 / PDF집계 {len(detail_items)}건)")
            save_excel(list_items, detail_items, out_path)
            self._log(f"\n✅ 저장 완료 → {out_path}")
            self._set_status(f"완료  목록 {len(list_items)}건", SUCCESS)
            self.prog_bar.set(1)

            self.after(0, lambda: messagebox.showinfo(
                "완료",
                f"수집 완료\n\n"
                f"목록: {len(list_items)}건\n"
                f"PDF집계: {len(detail_items)}건\n\n"
                f"저장 위치:\n{out_path}\n\n"
                f"※ 임원/직원 등급 최종 분류(해임권고/직무정지/문책경고 등)는\n"
                f"   '임원_텍스트'/'직원_텍스트' 원문을 보고 최종 확인해주세요.\n"
                f"   '임원_중징계키워드' 컬럼은 1차 스크리닝용입니다.",
            ))

        except Exception as e:
            self._log(f"치명적 오류: {e}")
            self._set_status("오류 발생", DANGER)

        finally:
            self._running = False
            self.after(0, lambda: (
                self.run_btn.configure(state="normal"),
                self.stop_btn.configure(state="disabled"),
            ))


if __name__ == "__main__":
    app = App()
    app.mainloop()
