# [공개판] 보안 마스킹: 가리거나 대체한 항목은 개인 폴더 경로.
# API 키와 비밀번호는 코드에 두지 않고, 수집한 자료와 분석 결과도 이 저장소에 넣지 않았다.
"""보도자료 수집 관제 GUI — 재생/일시정지/진행률 + 현황판.

크롤러(press_crawler.py)를 자식 프로세스로 띄우고 state.db 를 읽어 진행을 그린다.
일시정지는 프로세스를 죽이지 않는다. 루트에 _PAUSE 파일을 놓으면 크롤러가
요청 직전에 스스로 멈춘다 — 받던 파일은 끝까지 받고 멈추므로 절단이 없다.

설계 원칙
  · 상태의 정본은 state.db 다. GUI 는 그리기만 하고 아무것도 판정하지 않는다.
  · 크롤러를 import 하지 않는다. GUI 가 죽어도 수집이 안 죽는다.
  · 모든 조회는 읽기 전용 연결. GUI 가 수집을 방해하면 안 된다.
"""
from __future__ import annotations

import collections
import io
import os
import queue
import re
import sqlite3
import subprocess
import sys
import threading
import time
from datetime import datetime
from pathlib import Path

import customtkinter as ctk
import tkinter as tk
from tkinter import messagebox

try:
    import psutil
except ImportError:          # 없으면 외부 프로세스 인수만 못 한다. GUI 는 돈다.
    psutil = None

HERE = Path(__file__).resolve().parent
ROOT = Path("data/press_raw")


def find_crawler() -> Path:
    """press_crawler.py 를 찾는다. GUI 사본이 어디에 있든 동작해야 한다.

    실측 사고: _archive 에 떠둔 스냅샷을 실행하니 그 폴더에서 크롤러를 찾아
    시작하자마자 죽었다. 옆 · 상위 · 현재 작업폴더 · 프로젝트 기본 경로 순으로 훑는다.
    """
    here = Path(__file__).resolve().parent
    default = Path("press_crawler.py")
    for c in (here / "press_crawler.py", here.parent / "press_crawler.py",
              Path.cwd() / "press_crawler.py", default):
        if c.exists():
            return c.resolve()
    return here / "press_crawler.py"


CRAWLER = find_crawler()
WORKDIR = CRAWLER.parent
PAUSE_FLAG = ROOT / "_PAUSE"

AGENCIES = {"fsc": "금융위", "fss": "금감원"}
ACCENT = {"fsc": "#4C8BF5", "fss": "#22C0A6"}

# 사이트 실측 총건수 (2026-08-24 조사). 진행률 분모 — 크롤러가 센 수가 아니라
# 사이트가 말하는 수라, 조용한 누락이 막대 길이로 드러난다.
SITE_COUNTS = {
    "fsc": {1998: 377, 1999: 748, 2000: 606, 2001: 714, 2002: 752, 2003: 554,
            2004: 698, 2005: 586, 2006: 577, 2007: 470, 2008: 407, 2009: 367,
            2010: 404, 2011: 349, 2012: 384, 2013: 400, 2014: 442, 2015: 488,
            2016: 623, 2017: 439, 2018: 510, 2019: 598, 2020: 626, 2021: 562,
            2022: 456, 2023: 526, 2024: 646, 2025: 537, 2026: 445},
    "fss": {1998: 403, 1999: 691, 2000: 781, 2001: 703, 2002: 750, 2003: 586,
            2004: 522, 2005: 602, 2006: 592, 2007: 513, 2008: 485, 2009: 596,
            2010: 668, 2011: 705, 2012: 760, 2013: 956, 2014: 747, 2015: 824,
            2016: 1069, 2017: 931, 2018: 944, 2019: 806, 2020: 623, 2021: 633,
            2022: 672, 2023: 850, 2024: 978, 2025: 842, 2026: 557},
}
YEARS = list(range(2026, 1997, -1))

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

FONT = "맑은 고딕"


def human_bytes(n: float) -> str:
    for u in ("B", "KB", "MB", "GB", "TB"):
        if n < 1024:
            return f"{n:.0f} {u}" if u == "B" else f"{n:.1f} {u}"
        n /= 1024
    return f"{n:.1f} PB"


def human_dur(sec: float) -> str:
    if sec <= 0 or sec != sec or sec == float("inf"):
        return "—"
    sec = int(sec)
    h, m = divmod(sec // 60, 60)
    return f"{h}시간 {m}분" if h else f"{m}분"


class Reader:
    """state.db 읽기 전용 조회. 크롤러의 쓰기를 막지 않도록 RO 로 연다."""

    def __init__(self, db: Path):
        self.db = db
        self.con = None

    def connect(self):
        if self.con is not None:
            return self.con
        if not self.db.exists():
            return None
        try:
            self.con = sqlite3.connect(f"file:{self.db}?mode=ro", uri=True,
                                       timeout=5, check_same_thread=False)
            self.con.execute("PRAGMA query_only=1")
        except Exception:
            self.con = None
        return self.con

    def snapshot(self) -> dict:
        con = self.connect()
        if con is None:
            return {}
        try:
            targets = collections.Counter()
            for ag, yr, n in con.execute(
                    "SELECT agency, year, COUNT(*) FROM target "
                    "GROUP BY agency, year"):
                targets[(ag, int(yr))] = n
            # post.status 'empty' 는 처리는 끝났으나 본문 텍스트가 비었다는 뜻.
            # 게시글 자체는 확보된 것이므로 진행률에는 포함하고, 별도로 센다.
            done = collections.Counter()
            for ag, yr, n in con.execute(
                    "SELECT t.agency, t.year, COUNT(*) FROM target t "
                    "JOIN post p ON p.agency=t.agency AND p.no=t.no "
                    "WHERE p.status IN ('ok','empty') "
                    "GROUP BY t.agency, t.year"):
                done[(ag, int(yr))] = n
            files, byts = con.execute(
                "SELECT COUNT(*), COALESCE(SUM(bytes),0) FROM item "
                "WHERE status='ok'").fetchone()
            fails = con.execute(
                "SELECT COUNT(*) FROM item WHERE status='fail'").fetchone()[0]
            url_only = con.execute(
                "SELECT COUNT(*) FROM item "
                "WHERE status='url_only'").fetchone()[0]
            empty = con.execute(
                "SELECT COUNT(*) FROM post WHERE status='empty'").fetchone()[0]
            return {"targets": targets, "done": done, "files": files or 0,
                    "bytes": byts or 0, "fails": fails or 0,
                    "url_only": url_only or 0, "empty": empty or 0}
        except Exception:
            return {}


class Job:
    """크롤러 자식 프로세스 하나 — 기관 단위."""

    def __init__(self, agency: str, on_line):
        self.agency = agency
        self.label = AGENCIES[agency]
        self.proc = None            # GUI 가 띄운 자식
        self.ext = None             # GUI 밖에서 띄운 것을 인수한 psutil.Process
        self.on_line = on_line
        self.cur_year = None

    @property
    def owned(self) -> bool:
        return self.proc is not None and self.proc.poll() is None

    @property
    def adopted(self) -> bool:
        try:
            return self.ext is not None and self.ext.is_running()
        except Exception:
            return False

    @property
    def alive(self) -> bool:
        return self.owned or self.adopted

    def adopt(self, proc):
        """GUI 밖에서 돌던 크롤러를 이 슬롯에 붙인다.

        stdout 은 이미 다른 곳(콘솔·리다이렉트 파일)으로 가 있어 되받을 수
        없다. 그래서 로그 탭에는 안 뜨지만 정지·일시정지는 그대로 먹는다.
        일시정지는 _PAUSE 파일을 보므로 누가 띄웠는지와 무관하다.
        """
        if self.adopted or self.owned:
            return False
        self.ext = proc
        return True

    def start(self, y_from: int, y_to: int, delay: float):
        if self.alive:
            return
        cmd = [sys.executable, "-X", "utf8", str(CRAWLER),
               "--year", str(y_from), "--to-year", str(y_to),
               "--hwp-only", "--delay", str(delay), "--agency", self.agency]
        self.proc = subprocess.Popen(
            cmd, cwd=str(WORKDIR), stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT, text=True, encoding="utf-8",
            errors="replace", bufsize=1,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        threading.Thread(target=self._pump, daemon=True).start()

    def _pump(self):
        for line in self.proc.stdout:
            line = line.rstrip()
            if not line:
                continue
            m = re.search(r"#\s*(\d{4})년", line)
            if m:
                self.cur_year = int(m.group(1))
            self.on_line(self.agency, line)
        self.on_line(self.agency, "프로세스 종료")

    def stop(self):
        if self.owned:
            try:
                self.proc.terminate()
            except Exception:
                pass
        if self.adopted:
            try:
                self.ext.terminate()
            except Exception:
                pass
            self.ext = None


def scan_external():
    """지금 돌고 있는 press_crawler 프로세스를 기관별로 찾는다.

    GUI 를 나중에 켜거나, 배치파일로 돌려둔 뒤 열어도 제어권을 잡기 위한 것.
    이게 없으면 GUI 는 자기가 띄운 것만 알아서, 밖에서 도는 크롤러를 앞에
    두고도 버튼이 전부 잠긴 계기판이 된다.
    """
    found = {}
    if psutil is None:
        return found
    me = os.getpid()
    for pr in psutil.process_iter(["pid", "name", "cmdline"]):
        try:
            if pr.info["pid"] == me:
                continue
            cmd = pr.info.get("cmdline") or []
            joined = " ".join(cmd)
            if "press_crawler.py" not in joined:
                continue
            for ag in AGENCIES:
                if f"--agency {ag}" in joined or f"--agency={ag}" in joined:
                    found.setdefault(ag, pr)
                    break
            else:
                # --agency 없이 both 로 돌린 경우 — 두 슬롯 모두에 걸어둔다
                for ag in AGENCIES:
                    found.setdefault(ag, pr)
        except (psutil.NoSuchProcess, psutil.AccessDenied):
            continue
    return found


class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("보도자료 수집 관제")
        self.geometry("1180x780")
        self.minsize(1000, 640)

        self.reader = Reader(ROOT / "state.db")
        self.q = queue.Queue()
        self.jobs = {a: Job(a, self._enqueue) for a in AGENCIES}
        self.paused = PAUSE_FLAG.exists()
        self.hist = collections.deque(maxlen=90)
        self.tail_pos = {}          # 인수한 프로세스의 로그파일 읽은 위치

        self._build()
        self.after(200, self._drain)
        self.after(300, self._tick)
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # ---------- 화면 ----------
    def _build(self):
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)

        bar = ctk.CTkFrame(self, corner_radius=12)
        bar.grid(row=0, column=0, sticky="ew", padx=14, pady=(14, 8))
        bar.grid_columnconfigure(9, weight=1)

        ctk.CTkLabel(bar, text="구간", font=(FONT, 13)).grid(
            row=0, column=0, padx=(16, 6), pady=14)
        self.v_from = ctk.CTkComboBox(bar, values=[str(y) for y in YEARS],
                                      width=90, font=(FONT, 13))
        self.v_from.set("2001")
        self.v_from.grid(row=0, column=1, padx=4)
        ctk.CTkLabel(bar, text="→", font=(FONT, 14)).grid(row=0, column=2)
        self.v_to = ctk.CTkComboBox(bar, values=[str(y) for y in YEARS],
                                    width=90, font=(FONT, 13))
        self.v_to.set("1998")
        self.v_to.grid(row=0, column=3, padx=4)

        ctk.CTkLabel(bar, text="간격", font=(FONT, 13)).grid(
            row=0, column=4, padx=(18, 6))
        self.v_delay = ctk.CTkComboBox(bar, values=["0.5", "0.8", "1.2", "2.0"],
                                       width=80, font=(FONT, 13))
        self.v_delay.set("0.5")
        self.v_delay.grid(row=0, column=5, padx=4)

        self.b_play = ctk.CTkButton(bar, text="▶  시작", width=120, height=40,
                                    font=(FONT, 14, "bold"), command=self.on_play)
        self.b_play.grid(row=0, column=6, padx=(20, 6))
        self.b_pause = ctk.CTkButton(bar, text="⏸  일시정지", width=124, height=40,
                                     font=(FONT, 14, "bold"),
                                     fg_color="#8A6D1F", hover_color="#A5842C",
                                     command=self.on_pause)
        self.b_pause.grid(row=0, column=7, padx=6)
        self.b_stop = ctk.CTkButton(bar, text="■  정지", width=104, height=40,
                                    font=(FONT, 14, "bold"),
                                    fg_color="#8E3B3B", hover_color="#A94A4A",
                                    command=self.on_stop)
        self.b_stop.grid(row=0, column=8, padx=(6, 16))

        head = ctk.CTkFrame(self, corner_radius=12)
        head.grid(row=1, column=0, sticky="ew", padx=14, pady=8)
        head.grid_columnconfigure(0, weight=1)

        self.l_head = ctk.CTkLabel(head, text="대기 중", font=(FONT, 21, "bold"))
        self.l_head.grid(row=0, column=0, sticky="w", padx=18, pady=(16, 2))
        self.l_sub = ctk.CTkLabel(head, text="", font=(FONT, 13),
                                  text_color="#9AA4B2")
        self.l_sub.grid(row=1, column=0, sticky="w", padx=18)
        ctk.CTkLabel(head, text="전체", font=(FONT, 11),
                     text_color="#8B95A5").grid(row=2, column=0, sticky="w",
                                                padx=18, pady=(12, 0))
        self.pb = ctk.CTkProgressBar(head, height=16, corner_radius=8)
        self.pb.set(0)
        self.pb.grid(row=3, column=0, sticky="ew", padx=18, pady=(2, 8))

        # 연도 막대 — 분모가 '지금 받는 그 연도'다. 전체 막대는 하루 종일
        # 거의 안 움직이므로, 지금 뭐가 얼마나 되고 있는지는 이쪽으로 본다.
        ybox = ctk.CTkFrame(head, fg_color="transparent")
        ybox.grid(row=4, column=0, sticky="ew", padx=18, pady=(0, 4))
        ybox.grid_columnconfigure(1, weight=1)
        self.ybars = {}
        for r, ag in enumerate(("fsc", "fss")):
            cap = ctk.CTkLabel(ybox, text=f"{AGENCIES[ag]} —", font=(FONT, 11),
                               text_color="#8B95A5", width=104, anchor="w")
            cap.grid(row=r, column=0, sticky="w", pady=3)
            bar = ctk.CTkProgressBar(ybox, height=11, corner_radius=6,
                                     progress_color=ACCENT[ag])
            bar.set(0)
            bar.grid(row=r, column=1, sticky="ew", padx=10)
            val = ctk.CTkLabel(ybox, text="—", font=(FONT, 11),
                               text_color="#8B95A5", width=150, anchor="e")
            val.grid(row=r, column=2, sticky="e")
            self.ybars[ag] = (cap, bar, val)

        stat = ctk.CTkFrame(head, fg_color="transparent")
        stat.grid(row=5, column=0, sticky="ew", padx=12, pady=(8, 16))
        self.tiles = {}
        for i, (k, cap) in enumerate([
                ("posts", "게시글"), ("files", "첨부 파일"), ("bytes", "용량"),
                ("rate", "속도"), ("eta", "예상 잔여"), ("fails", "실패")]):
            f = ctk.CTkFrame(stat, corner_radius=10)
            f.grid(row=0, column=i, padx=6, sticky="ew")
            stat.grid_columnconfigure(i, weight=1)
            ctk.CTkLabel(f, text=cap, font=(FONT, 12),
                         text_color="#8B95A5").pack(padx=16, pady=(10, 0))
            v = ctk.CTkLabel(f, text="—", font=(FONT, 19, "bold"))
            v.pack(padx=16, pady=(0, 10))
            self.tiles[k] = v

        tabs = ctk.CTkTabview(self, corner_radius=12)
        tabs.grid(row=2, column=0, sticky="nsew", padx=14, pady=(8, 14))
        self.t_year = tabs.add("연도별 현황")
        self.t_log = tabs.add("실시간 로그")
        self.t_help = tabs.add("도움말")
        self._build_years()
        self._build_log()
        self._build_help()

    def _build_years(self):
        self.t_year.grid_columnconfigure(0, weight=1)
        self.t_year.grid_rowconfigure(0, weight=1)
        wrap = ctk.CTkScrollableFrame(self.t_year, corner_radius=8)
        wrap.grid(row=0, column=0, sticky="nsew", padx=6, pady=6)
        wrap.grid_columnconfigure(1, weight=1)
        wrap.grid_columnconfigure(3, weight=1)

        for txt, c in (("연도", 0), ("금융위", 1), ("", 2), ("금감원", 3), ("", 4)):
            ctk.CTkLabel(wrap, text=txt, font=(FONT, 12, "bold"),
                         text_color="#8B95A5").grid(row=0, column=c,
                                                    padx=8, pady=(4, 8))
        self.rows = {}
        for i, y in enumerate(YEARS, start=1):
            ctk.CTkLabel(wrap, text=str(y), font=(FONT, 13)).grid(
                row=i, column=0, padx=(12, 8), pady=3, sticky="w")
            cells = {}
            for j, ag in enumerate(("fsc", "fss")):
                bar = ctk.CTkProgressBar(wrap, height=11, corner_radius=6,
                                         progress_color=ACCENT[ag])
                bar.set(0)
                bar.grid(row=i, column=1 + j * 2, sticky="ew", padx=8)
                lab = ctk.CTkLabel(wrap, text="—", font=(FONT, 12),
                                   text_color="#5A6472", width=116)
                lab.grid(row=i, column=2 + j * 2, padx=(4, 14))
                cells[ag] = (bar, lab)
            self.rows[y] = cells

    def _build_log(self):
        self.t_log.grid_columnconfigure(0, weight=1)
        self.t_log.grid_rowconfigure(0, weight=1)
        self.txt = tk.Text(self.t_log, bg="#12161C", fg="#C9D3E0",
                           insertbackground="#C9D3E0", font=("Consolas", 10),
                           relief="flat", wrap="none", padx=10, pady=8)
        self.txt.grid(row=0, column=0, sticky="nsew", padx=6, pady=6)
        sb = ctk.CTkScrollbar(self.t_log, command=self.txt.yview)
        sb.grid(row=0, column=1, sticky="ns", pady=6)
        self.txt.configure(yscrollcommand=sb.set, state="disabled")
        for tag, col in (("fsc", "#7FA8F7"), ("fss", "#5FD3BE"),
                         ("warn", "#F0B429"), ("ok", "#7BC96F"),
                         ("sys", "#C9D3E0"), ("ext", "#A6B0BF")):
            self.txt.tag_config(tag, foreground=col)

    def _build_help(self):
        t = ("일시정지는 프로세스를 죽이지 않는다.\n"
             "  루트에 _PAUSE 파일을 만들면 크롤러가 요청 직전에 스스로 멈춘다.\n"
             "  받던 파일은 끝까지 받고 멈추므로 절단 파일이 생기지 않는다.\n\n"
             "정지는 프로세스를 종료한다.\n"
             "  state.db 가 건당 완료를 즉시 커밋하므로 언제 끊어도 안전하다.\n"
             "  완료 판정은 상태=ok AND 바이트>0 — 0바이트·절단 파일은 다시 받는다.\n\n"
             "진행률 분모는 사이트 실측 총건수(2026-08-24 조사)다.\n"
             "  크롤러가 센 수가 아니라 사이트가 말하는 수라, 조용한 누락이 드러난다.\n"
             "  ⚠ 표시는 목록에 잡힌 수보다 완료가 적다는 뜻이다.\n\n"
             "간격은 0.5초가 하한이다. 거부 신호(429·403·503·빈 목록)를 받으면\n"
             "크롤러가 스스로 1.2초로 물러서고 그 실행 동안 되돌리지 않는다.")
        ctk.CTkLabel(self.t_help, text=t, font=(FONT, 13), justify="left",
                     anchor="w").pack(fill="both", expand=True, padx=20, pady=18)

    # ---------- 동작 ----------
    def on_play(self):
        if self.paused:
            self._set_pause(False)
            return
        if any(j.alive for j in self.jobs.values()):
            return
        try:
            y1, y2 = int(self.v_from.get()), int(self.v_to.get())
            delay = float(self.v_delay.get())
        except ValueError:
            messagebox.showerror("입력 오류", "연도와 간격을 확인하세요.")
            return
        self._adopt_external()
        busy = [AGENCIES[a] for a, j in self.jobs.items() if j.alive]
        if busy:
            messagebox.showwarning(
                "이미 실행 중",
                f"{' · '.join(busy)} 크롤러가 이미 돌고 있습니다.\n\n"
                "같은 기관을 두 번 띄우면 서버 부하가 두 배가 된다.\n"
                "정지 후 다시 시작하세요.")
            return
        PAUSE_FLAG.unlink(missing_ok=True)
        self.paused = False
        for ag in AGENCIES:
            self.jobs[ag].start(y1, y2, delay)
        self._log("sys", f"시작 — {y1} → {y2} · 간격 {delay}초 · 두 기관 병렬")

    def on_pause(self):
        if not any(j.alive for j in self.jobs.values()):
            return
        self._set_pause(not self.paused)

    def _set_pause(self, on: bool):
        if on:
            ROOT.mkdir(parents=True, exist_ok=True)
            PAUSE_FLAG.write_text(datetime.now().isoformat(), encoding="utf-8")
            self._log("sys", "일시정지 요청 — 받던 파일을 마치고 멈춘다")
        else:
            PAUSE_FLAG.unlink(missing_ok=True)
            self._log("sys", "재개")
        self.paused = on

    def on_stop(self):
        if not any(j.alive for j in self.jobs.values()):
            return
        if not messagebox.askyesno(
                "정지", "크롤러를 정지합니다.\n\n"
                        "받은 것은 state.db 에 기록돼 있어\n"
                        "다시 시작하면 이어받습니다."):
            return
        PAUSE_FLAG.unlink(missing_ok=True)
        self.paused = False
        for j in self.jobs.values():
            j.stop()
        self._log("sys", "정지 요청")

    # ---------- 갱신 ----------
    def _enqueue(self, agency: str, line: str):
        self.q.put((agency, line))

    def _drain(self):
        for _ in range(200):
            try:
                ag, line = self.q.get_nowait()
            except queue.Empty:
                break
            self._log(ag, line)
        self.after(150, self._drain)

    def _log(self, tag: str, line: str):
        t = tag if tag in AGENCIES else "sys"
        if "⚠" in line or "거부" in line or "빈 목록" in line:
            t = "warn"
        self.txt.configure(state="normal")
        if int(self.txt.index("end-1c").split(".")[0]) > 1500:
            self.txt.delete("1.0", "500.0")
        prefix = f"{AGENCIES[tag]} " if tag in AGENCIES else ""
        self.txt.insert("end", prefix + line + "\n", t)
        self.txt.see("end")
        self.txt.configure(state="disabled")

    def _adopt_external(self):
        if psutil is None:
            return
        found = scan_external()
        for ag, pr in found.items():
            job = self.jobs[ag]
            if job.owned or job.adopted:
                continue
            if job.adopt(pr):
                self._log("sys", f"외부 크롤러 인수 — {AGENCIES[ag]} PID "
                                 f"{pr.pid} (로그는 원래 창으로 나간다)")
        for ag, job in self.jobs.items():
            if job.ext is not None and not job.adopted:
                job.ext = None

    def _tail_adopted(self):
        """인수한 크롤러의 로그를 파일에서 따라 읽는다.

        GUI 밖에서 띄운 프로세스는 stdout 을 되받을 수 없다. 대신 크롤러가
        루트에 남기는 crawl_log_*.txt 를 꼬리부터 읽어 로그 탭에 흘린다.
        처음 붙을 때는 끝 위치만 기억하고 과거 로그는 쏟아내지 않는다.
        """
        if not any(j.adopted for j in self.jobs.values()):
            return
        try:
            logs = sorted(ROOT.glob("crawl_log_*.txt"),
                          key=lambda f: f.stat().st_mtime, reverse=True)[:2]
        except Exception:
            return
        for f in logs:
            try:
                size = f.stat().st_size
                pos = self.tail_pos.get(f.name)
                if pos is None or pos > size:        # 첫 접촉 or 파일 교체
                    self.tail_pos[f.name] = size
                    continue
                if size == pos:
                    continue
                with io.open(f, "r", encoding="utf-8", errors="replace") as fh:
                    fh.seek(pos)
                    chunk = fh.read(200_000)
                self.tail_pos[f.name] = pos + len(chunk.encode("utf-8"))
                for line in chunk.splitlines():
                    if line.strip():
                        self._log("ext", line)
            except Exception:
                continue

    def _tick(self):
        self._adopt_external()
        self._tail_adopted()
        s = self.reader.snapshot()
        if s:
            self._paint(s)
        self._paint_buttons()
        self.after(2000, self._tick)

    def _paint(self, s: dict):
        done, targets = s["done"], s["targets"]
        total_done = sum(done.values())
        total_site = sum(sum(v.values()) for v in SITE_COUNTS.values())

        self.pb.set(min(1.0, total_done / total_site))
        self.tiles["posts"].configure(text=f"{total_done:,} / {total_site:,}")
        self.tiles["files"].configure(text=f"{s['files']:,}")
        self.tiles["bytes"].configure(text=human_bytes(s["bytes"]))
        self.tiles["fails"].configure(text=f"{s['fails']:,}")

        self.hist.append((time.time(), total_done))
        rate = 0.0
        if len(self.hist) >= 2:
            (t0, d0), (t1, d1) = self.hist[0], self.hist[-1]
            if t1 > t0:
                rate = (d1 - d0) / (t1 - t0) * 60
        self.tiles["rate"].configure(
            text=f"{rate:.0f} 건/분" if rate > 0 else "—")
        left = total_site - total_done
        self.tiles["eta"].configure(
            text=human_dur(left / rate * 60) if rate > 0.2 else "—")

        for ag, (cap, bar, val) in self.ybars.items():
            y = self._focus_year(ag, done)
            if y is None:
                cap.configure(text=f"{AGENCIES[ag]} —", text_color="#5A6472")
                bar.set(0)
                val.configure(text="대기", text_color="#5A6472")
                continue
            site = SITE_COUNTS[ag][y]
            d = min(done.get((ag, y), 0), site)
            bar.set(d / site)
            live = self.jobs[ag].alive
            cap.configure(text=f"{AGENCIES[ag]} {y}년",
                          text_color="#C9D3E0" if live else "#8B95A5")
            val.configure(text=f"{d:,} / {site:,}   {d / site * 100:.0f}%",
                          text_color="#C9D3E0" if live else "#8B95A5")

        running = [j for j in self.jobs.values() if j.alive]
        if self.paused:
            self.l_head.configure(text="일시정지", text_color="#F0B429")
            self.l_sub.configure(text="재개를 누르면 이어서 받는다")
        elif running:
            ys = [f"{j.label} {j.cur_year or '—'}년" for j in running]
            self.l_head.configure(text="  ·  ".join(ys), text_color="#E6EDF6")
            self.l_sub.configure(
                text=f"{total_done / total_site * 100:.1f}% · 남은 {left:,}건 · "
                     f"PDF URL만 기록 {s['url_only']:,} · "
                     f"본문없음 {s['empty']:,}")
        else:
            self.l_head.configure(text="대기 중", text_color="#9AA4B2")
            self.l_sub.configure(
                text=f"수집 {total_done:,}건 · "
                     f"{total_done / total_site * 100:.1f}% · "
                     f"본문없음 {s['empty']:,}건")

        for y, cells in self.rows.items():
            for ag, (bar, lab) in cells.items():
                site = SITE_COUNTS[ag].get(y, 0)
                if not site:
                    continue
                d = done.get((ag, y), 0)
                t = targets.get((ag, y), 0)
                bar.set(min(1.0, d / site))
                if d == 0:
                    lab.configure(text="—", text_color="#5A6472")
                elif d >= site:
                    lab.configure(text=f"{d:,} 완료", text_color="#7BC96F")
                else:
                    miss = " ⚠" if t and d < t else ""
                    lab.configure(text=f"{d:,} / {site:,}{miss}",
                                  text_color="#C9D3E0")

    def _focus_year(self, agency: str, done) -> int | None:
        """연도 막대가 가리킬 연도.

        돌고 있으면 크롤러가 알려준 연도를 그대로 쓴다. 멈춰 있으면 '덜 받은
        연도 중 가장 많이 빈 해'를 보여준다 — 거기가 재개하면 이어붙을 지점이다.

        '가장 최근'으로 고르면 안 된다. 올해(2026)는 아직 진행 중이라 사이트
        건수가 계속 늘어 언제나 덜 받은 상태로 잡힌다. 몇 건 모자란 올해가
        수백 건 남은 실제 중단 지점을 가린다.
        """
        j = self.jobs[agency]
        if j.alive and j.cur_year in SITE_COUNTS[agency]:
            return j.cur_year
        gaps = [(SITE_COUNTS[agency][y] - done.get((agency, y), 0), -y, y)
                for y in YEARS
                if 0 < done.get((agency, y), 0) < SITE_COUNTS[agency][y]]
        if gaps:
            return max(gaps)[2]
        return j.cur_year if j.cur_year in SITE_COUNTS[agency] else None

    def _paint_buttons(self):
        alive = any(j.alive for j in self.jobs.values())
        if self.paused:
            self.b_play.configure(text="▶  재개", state="normal")
            self.b_pause.configure(state="disabled")
        else:
            self.b_play.configure(text="▶  시작",
                                  state="disabled" if alive else "normal")
            self.b_pause.configure(state="normal" if alive else "disabled")
        self.b_stop.configure(state="normal" if alive else "disabled")
        for w in (self.v_from, self.v_to, self.v_delay):
            w.configure(state="disabled" if alive else "normal")

    def _on_close(self):
        """창을 닫을 때, GUI 가 띄운 것만 정지시킨다.

        인수한 외부 프로세스는 남긴다. 배치파일이나 콘솔로 돌려둔 수집을
        창 닫는 김에 죽이면 그게 사고다. 죽이려면 ■ 정지를 누르면 된다.
        """
        owned = [j for j in self.jobs.values() if j.owned]
        ext = [j for j in self.jobs.values() if j.adopted]
        if owned:
            msg = ("이 창에서 띄운 크롤러 "
                   + " · ".join(j.label for j in owned) + " 를 정지합니다.\n\n")
            if ext:
                msg += ("밖에서 띄운 " + " · ".join(j.label for j in ext)
                        + " 는 계속 돕니다.\n")
            msg += "받은 것은 state.db 에 남아 이어받을 수 있습니다."
            if not messagebox.askyesno("종료", msg):
                return
            for j in owned:
                j.stop()
        # 밖에서 도는 게 남아 있으면 _PAUSE 를 지우지 않는다.
        # 창 닫는 행동이 멈춰둔 수집을 몰래 재개시키면 안 된다.
        if not any(j.adopted for j in self.jobs.values()):
            PAUSE_FLAG.unlink(missing_ok=True)
        self.destroy()


if __name__ == "__main__":
    App().mainloop()
