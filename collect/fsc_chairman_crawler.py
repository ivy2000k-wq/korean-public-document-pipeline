# [공개판] 보안 마스킹: 검사 결과 가릴 비밀값이나 개인정보가 없었음.
# API 키와 비밀번호는 코드에 두지 않고, 수집한 자료와 분석 결과도 이 저장소에 넣지 않았다.
"""
금융위/금감위 역대 위원장 크롤러
출처: https://www.fsc.go.kr/fsc020501 상세프로필 모달 (단일 정부 1차 출처)
"""

import os
import re
import time
import threading
import logging
from datetime import datetime
from pathlib import Path

from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
import customtkinter as ctk
import tkinter as tk

try:
    from PIL import Image, ImageFilter, ImageDraw, ImageTk as _ImageTk
    _PIL_OK = True
except ImportError:
    _PIL_OK = False

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

# ── 색상 ──────────────────────────────────────────────────────────────────────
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

TARGET_URL = "https://www.fsc.go.kr/fsc020501"
BASE_DIR   = Path(__file__).parent
LOG_DIR    = BASE_DIR / "logs"
RAW_DIR    = LOG_DIR / "raw"
SNAP_DIR   = BASE_DIR / "snapshots"
EXCEL_OUT  = BASE_DIR / "금융위원장_데이터셋.xlsx"

YELLOW_FILL = PatternFill("solid", fgColor="FFFF00")
_FILL_HDR   = PatternFill(fill_type="solid", fgColor="252545")


# ── GlowButton (기존 코드와 동일) ─────────────────────────────────────────────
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
            if self._disabled: return
            self._hovering = True
            if self._job is None: self._animate()

        def _on_leave(self, _=None):
            self._hovering = False

        def _on_click(self, _=None):
            if not self._disabled: self._command()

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
            if w <= 1: return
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
            if state == "disabled": self._stop()
            if state is not None: kwargs["state"] = state
            if kwargs: super().configure(**kwargs)


# ── 파싱 유틸 ─────────────────────────────────────────────────────────────────

def _parse_agency(dt_text: str) -> str:
    if "금융감독위원회" in dt_text or "금융감독위원장" in dt_text:
        return "금융감독위원회"
    if "금융위원회" in dt_text or "금융위원장" in dt_text:
        return "금융위원회"
    return "알 수 없음"


def _parse_order(dt_text: str):
    m = re.search(r"제(\d+)대", dt_text)
    return int(m.group(1)) if m else None


def _parse_name(dd_text: str):
    """'김병환(金秉煥)' → ('김병환', '金秉煥')"""
    m = re.match(r"(.+?)\(([^)]+)\)", dd_text.strip())
    if m:
        return m.group(1).strip(), m.group(2).strip()
    return dd_text.strip(), ""


def _parse_term(term_str: str):
    """'2024.07 ~ 현재' → ('2024-07', 'present')"""
    if not term_str:
        return "", ""
    parts = re.split(r"[~～]", term_str)
    if len(parts) < 2:
        return "", ""

    def _norm(s):
        s = s.strip()
        if "현재" in s:
            return "present"
        m = re.search(r"(\d{4})[.\-/](\d{1,2})", s)
        return f"{m.group(1)}-{m.group(2).zfill(2)}" if m else s

    return _norm(parts[0]), _norm(parts[1])


def _parse_year_month(text: str):
    m = re.search(r"(\d{4})년\s*(\d{1,2})월", text)
    if m:
        return int(m.group(1)), int(m.group(2))
    m = re.search(r"(\d{4})년", text)
    if m:
        return int(m.group(1)), None
    return None, None


def _parse_modal(modal_html: str) -> dict:
    """모달 outerHTML을 BS4로 파싱 → 대수/이름/학력/경력 반환"""
    soup = BeautifulSoup(modal_html, "html.parser")

    dt_el = soup.select_one(".chr-right dt")
    dd_el = soup.select_one(".chr-right dd strong") or soup.select_one(".chr-right dd")
    dt_text = dt_el.get_text(strip=True) if dt_el else ""
    dd_text = dd_el.get_text(strip=True) if dd_el else ""

    education, career = [], []
    for section in soup.select(".list-h5 > li"):
        # 섹션 제목: 첫 번째 텍스트 노드
        first_text = next(
            (c.strip() for c in section.strings if c.strip()), ""
        )
        items = [li.get_text(strip=True) for li in section.select(".list-circle li")]
        if "학력" in first_text:
            education = items
        elif "경력" in first_text:
            career = items

    return {
        "dt_text":   dt_text,
        "dd_text":   dd_text,
        "education": education,
        "career":    career,
    }


# ── Excel 빌더 ─────────────────────────────────────────────────────────────────

def build_excel(chairmen: list, today_str: str, out_path: Path = None):
    wb = openpyxl.Workbook()

    # ── 시트1: chairmen ────────────────────────────────────────────────────
    ws1 = wb.active
    ws1.title = "chairmen"
    cols1 = [
        "chair_id", "agency_type", "chair_order", "chair_order_raw",
        "chair_name_kr", "chair_name_hanja",
        "term_start", "term_end", "term_months",
        "term_completed", "is_bureaucrat", "source",
    ]
    ws1.append(cols1)
    for cell in ws1[1]:
        cell.font      = Font(bold=True, color="EDEDFF", size=11)
        cell.fill      = _FILL_HDR
        cell.alignment = Alignment(horizontal="center", vertical="center")

    cidx  = {h: i + 1 for i, h in enumerate(cols1)}
    g_col = openpyxl.utils.get_column_letter(cidx["term_start"])
    h_col = openpyxl.utils.get_column_letter(cidx["term_end"])

    for row_no, c in enumerate(chairmen, start=2):
        ws1.append([
            c["chair_id"], c["agency_type"], c["chair_order"], c["chair_order_raw"],
            c["chair_name_kr"], c["chair_name_hanja"],
            c["term_start"], c["term_end"],
            None,   # term_months: 수식
            None,   # term_completed: 연구자 코딩
            None,   # is_bureaucrat:  연구자 코딩
            c["source"],
        ])
        g, h = f"{g_col}{row_no}", f"{h_col}{row_no}"
        ws1.cell(row_no, cidx["term_months"]).value = (
            f'=IF({h}="present",'
            f'DATEDIF(DATE(LEFT({g},4)*1,MID({g},6,2)*1,1),TODAY(),"M")+1,'
            f'DATEDIF(DATE(LEFT({g},4)*1,MID({g},6,2)*1,1),'
            f'DATE(LEFT({h},4)*1,MID({h},6,2)*1,1),"M")+1)'
        )
        ws1.cell(row_no, cidx["term_completed"]).fill = YELLOW_FILL
        ws1.cell(row_no, cidx["is_bureaucrat"]).fill  = YELLOW_FILL

    col_widths1 = [8, 16, 12, 24, 14, 14, 12, 12, 12, 14, 14, 40]
    for i, w in enumerate(col_widths1, 1):
        ws1.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    # ── 시트2: education ───────────────────────────────────────────────────
    ws2 = wb.create_sheet("education")
    ws2.append(["chair_id", "chair_name_kr", "seq", "edu_raw"])
    for cell in ws2[1]:
        cell.font = Font(bold=True, color="EDEDFF", size=11)
        cell.fill = _FILL_HDR

    for c in chairmen:
        for seq, edu in enumerate(c.get("education", []), 1):
            ws2.append([c["chair_id"], c["chair_name_kr"], seq, edu])

    ws2.column_dimensions["A"].width = 8
    ws2.column_dimensions["B"].width = 14
    ws2.column_dimensions["C"].width = 6
    ws2.column_dimensions["D"].width = 70

    # ── 시트3: career ──────────────────────────────────────────────────────
    ws3 = wb.create_sheet("career")
    ws3.append(["chair_id", "chair_name_kr", "seq", "career_year", "career_month", "career_raw"])
    for cell in ws3[1]:
        cell.font = Font(bold=True, color="EDEDFF", size=11)
        cell.fill = _FILL_HDR

    for c in chairmen:
        for seq, car in enumerate(c.get("career", []), 1):
            yr, mo = _parse_year_month(car)
            ws3.append([c["chair_id"], c["chair_name_kr"], seq, yr, mo, car])

    ws3.column_dimensions["A"].width = 8
    ws3.column_dimensions["B"].width = 14
    ws3.column_dimensions["C"].width = 6
    ws3.column_dimensions["D"].width = 12
    ws3.column_dimensions["E"].width = 10
    ws3.column_dimensions["F"].width = 70

    wb.save(out_path or EXCEL_OUT)


# ── 크롤러 ─────────────────────────────────────────────────────────────────────

_UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/124.0.0.0 Safari/537.36"
)
_FSC_BASE = "https://www.fsc.go.kr"


def scrape(log_fn=None) -> list[dict]:
    """
    1단계: Playwright(headless)로 메인 페이지 로드 → 버튼 href + 카드 재임기간 추출
    2단계: 각 프로필 HTML을 Playwright으로 직접 방문 → BS4 파싱 + 스크린샷
    클릭·모달 닫기 없음.
    """
    import requests
    from playwright.sync_api import sync_playwright

    if log_fn is None:
        log_fn = print

    for d in [LOG_DIR, RAW_DIR, SNAP_DIR]:
        d.mkdir(parents=True, exist_ok=True)

    today_str = datetime.now().strftime("%Y-%m-%d")

    file_log = logging.getLogger("fsc_crawl")
    if not file_log.handlers:
        fh = logging.FileHandler(LOG_DIR / "crawl_log.txt", encoding="utf-8-sig")
        fh.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
        file_log.addHandler(fh)
    file_log.setLevel(logging.DEBUG)

    def log(msg: str, level: str = "info"):
        log_fn(msg)
        getattr(file_log, level, file_log.info)(msg)

    log(f"=== 크롤링 시작: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} ===")

    chairmen = []

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        page = browser.new_page(user_agent=_UA)

        # ── 1단계: 메인 페이지에서 href + 재임기간 수집 ─────────────────
        log(f"메인 페이지 로드: {TARGET_URL}")
        page.goto(TARGET_URL, timeout=30000)
        page.wait_for_load_state("networkidle", timeout=20000)
        page.wait_for_timeout(1500)

        (SNAP_DIR / "page_full.html").write_text(page.content(), encoding="utf-8")
        log("page_full.html 저장 완료")

        cards = page.evaluate("""
            () => Array.from(document.querySelectorAll('a.js-popuplayer.prof-view-btn'))
                .map(btn => {
                    let el = btn, term = '';
                    for (let d = 0; d < 6; d++) {
                        el = el.parentElement;
                        if (!el) break;
                        const m = (el.innerText || '').match(
                            /\\d{4}\\.\\d{2}\\s*[~～]\\s*(?:\\d{4}\\.\\d{2}|현재)/
                        );
                        if (m) { term = m[0]; break; }
                    }
                    return { href: btn.getAttribute('href') || '', term };
                })
        """)

        total = len(cards)
        log(f"카드 {total}개 확인 (16개 기대)")

        if total == 0:
            log("ERROR: 카드 버튼을 찾지 못했습니다.", "error")
            browser.close()
            return []

        # ── 2단계: 각 프로필 URL 방문 → 파싱 + 스크린샷 ─────────────────
        for i, card in enumerate(cards):
            label = f"[{i+1}/{total}]"
            href  = card.get("href", "")
            term_str_raw = card.get("term", "")

            if not href:
                log(f"{label} ERROR: href 없음 — 건너뜀", "error")
                continue

            profile_url = (_FSC_BASE + href) if href.startswith("/") else href

            try:
                page.goto(profile_url, timeout=20000)
                page.wait_for_load_state("domcontentloaded", timeout=10000)
                page.wait_for_timeout(300)

                profile_html = page.content()
                parsed = _parse_modal(profile_html)

                dt_text  = parsed["dt_text"]
                agency   = _parse_agency(dt_text)
                order    = _parse_order(dt_text)
                name_kr, name_hanja = _parse_name(parsed["dd_text"])
                term_start, term_end = _parse_term(term_str_raw)

                log(f"{label} {name_kr}({name_hanja})  {agency}  {term_start}~{term_end}")

                safe_name = re.sub(r'[\\/:*?"<>|]', "_", name_kr or f"card{i+1}")
                chair_id  = f"C{len(chairmen)+1:02d}"

                # 원문 텍스트 저장
                (RAW_DIR / f"{chair_id}_{safe_name}.txt").write_text(
                    page.evaluate("() => document.body.innerText"),
                    encoding="utf-8",
                )

                # 스크린샷
                page.screenshot(path=str(SNAP_DIR / f"{chair_id}_{safe_name}.png"), full_page=True)

                chairmen.append({
                    "chair_id":         chair_id,
                    "agency_type":      agency,
                    "chair_order":      order,
                    "chair_order_raw":  dt_text,
                    "chair_name_kr":    name_kr,
                    "chair_name_hanja": name_hanja,
                    "term_start":       term_start,
                    "term_end":         term_end,
                    "education":        parsed["education"],
                    "career":           parsed["career"],
                    "source":           f"fsc.go.kr/fsc020501 상세프로필 모달, {today_str} 수집",
                })

                log(f"  → 학력 {len(parsed['education'])}항목 / 경력 {len(parsed['career'])}항목  완료")
                time.sleep(0.5)

            except Exception as e:
                log(f"{label} ERROR: {e}", "error")

        browser.close()

    chairmen.sort(key=lambda x: x["term_start"] or "9999-99")
    for idx, c in enumerate(chairmen, 1):
        c["chair_id"] = f"C{idx:02d}"

    log(f"수집 완료: 총 {len(chairmen)}명")
    return chairmen


# ── GUI ────────────────────────────────────────────────────────────────────────

class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("금융위/금감위 역대 위원장 크롤러")
        self.geometry("720x620")
        self.resizable(False, False)
        self.configure(fg_color=BG)
        self._running = False
        self._build_ui()

    def _build_ui(self):
        # ── 헤더 ─────────────────────────────────────────────────────────
        hdr = ctk.CTkFrame(self, fg_color=CARD, corner_radius=0, height=54)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)
        ctk.CTkLabel(
            hdr, text="금융위/금감위 역대 위원장 크롤러",
            font=ctk.CTkFont(size=16, weight="bold"), text_color=TEXT,
        ).pack(side="left", padx=20)
        ctk.CTkLabel(
            hdr, text="출처: fsc.go.kr/fsc020501 상세프로필 모달",
            font=ctk.CTkFont(size=11), text_color=MUTED,
        ).pack(side="right", padx=20)
        ctk.CTkFrame(self, height=1, fg_color=BORDER, corner_radius=0).pack(fill="x")

        body = ctk.CTkFrame(self, fg_color="transparent")
        body.pack(fill="both", expand=True, padx=24, pady=14)

        # ── 버튼 + 상태 ──────────────────────────────────────────────────
        ctrl = ctk.CTkFrame(body, fg_color="transparent")
        ctrl.pack(fill="x", pady=(0, 10))

        self.run_btn = GlowButton(ctrl, text="크롤링 시작", command=self._on_run)
        self.run_btn.pack(side="left")

        self.status_lbl = ctk.CTkLabel(
            ctrl, text="대기 중",
            font=ctk.CTkFont(size=12), text_color=MUTED,
        )
        self.status_lbl.pack(side="left", padx=16)

        self.count_lbl = ctk.CTkLabel(
            ctrl, text="0 / 16",
            font=ctk.CTkFont(size=12, weight="bold"), text_color=ACCENT,
        )
        self.count_lbl.pack(side="right")

        # ── 프로그레스 바 ─────────────────────────────────────────────────
        self.prog_bar = ctk.CTkProgressBar(
            body, height=8, corner_radius=4,
            fg_color=SURFACE, progress_color=ACCENT,
        )
        self.prog_bar.set(0)
        self.prog_bar.pack(fill="x", pady=(0, 10))

        # ── 로그 ─────────────────────────────────────────────────────────
        log_hdr = ctk.CTkFrame(body, fg_color="transparent")
        log_hdr.pack(fill="x", pady=(0, 4))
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

        # ── 완료 경로 표시 ────────────────────────────────────────────────
        self.done_lbl = ctk.CTkLabel(
            body, text="",
            font=ctk.CTkFont(size=11), text_color=SUCCESS,
            wraplength=680, justify="left",
        )
        self.done_lbl.pack(anchor="w", pady=(6, 0))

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

    def _set_count(self, cur: int, total: int):
        self.after(0, lambda: self.count_lbl.configure(text=f"{cur} / {total}"))
        self.after(0, lambda: self.prog_bar.set(cur / max(total, 1)))

    # ── 실행 ─────────────────────────────────────────────────────────────────
    def _on_run(self):
        if self._running:
            return
        self._running = True
        self.run_btn.configure(state="disabled")
        self.done_lbl.configure(text="")
        self._set_status("크롤링 중…", ACCENT)
        threading.Thread(target=self._worker, daemon=True).start()

    def _worker(self):
        try:
            collected = []
            total_expected = 16

            # log_fn 래퍼: 카드 완료 줄에서 카운터 업데이트
            card_count = [0]

            def log_fn(msg: str):
                self._log(msg)
                if msg.startswith("[") and "완료" in msg and "항목" in msg:
                    card_count[0] += 1
                    self._set_count(card_count[0], total_expected)

            collected = scrape(log_fn=log_fn)

            if not collected:
                self._set_status("수집 실패 — 로그 확인", DANGER)
                return

            # total 확정 후 카운터 재설정
            self._set_count(len(collected), len(collected))

            # Excel 저장
            log_fn("Excel 저장 중...")
            out_path = EXCEL_OUT
            try:
                build_excel(collected, datetime.now().strftime("%Y-%m-%d"), out_path)
            except PermissionError:
                ts = datetime.now().strftime("%y%m%d_%H%M%S")
                out_path = BASE_DIR / f"금융위원장_데이터셋_{ts}.xlsx"
                build_excel(collected, datetime.now().strftime("%Y-%m-%d"), out_path)
            log_fn(f"Excel 저장 완료: {out_path}")

            # 완료 요약
            by_agency: dict = {}
            for c in collected:
                by_agency[c["agency_type"]] = by_agency.get(c["agency_type"], 0) + 1
            oldest = min(collected, key=lambda x: x["term_start"] or "9999", default=None)
            total_edu    = sum(len(c["education"]) for c in collected)
            total_career = sum(len(c["career"]) for c in collected)
            missing_term = [c["chair_name_kr"] for c in collected if not c["term_start"]]

            log_fn("─" * 50)
            log_fn("[완료 요약]")
            log_fn(f"  총 수집: {len(collected)}명 (16명 기대)")
            for ag, cnt in sorted(by_agency.items()):
                log_fn(f"  {ag}: {cnt}명")
            if oldest:
                log_fn(f"  최고참: {oldest['chair_name_kr']}  (term_start={oldest['term_start']})")
            log_fn(f"  education 행 수: {total_edu}")
            log_fn(f"  career 행 수:    {total_career}")
            if missing_term:
                log_fn(f"  [경고] term_start 미확인: {', '.join(missing_term)}")
            log_fn("─" * 50)

            self._set_status("완료", SUCCESS)
            self.after(0, lambda: self.done_lbl.configure(
                text=f"저장 완료: {EXCEL_OUT}"
            ))

        except Exception as e:
            self._log(f"오류: {e}")
            self._set_status("오류 발생", DANGER)

        finally:
            self._running = False
            self.after(0, lambda: self.run_btn.configure(state="normal"))


if __name__ == "__main__":
    app = App()
    app.mainloop()
