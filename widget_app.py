"""Small, edge-docked usage drawer for the existing OpenCodex quota feed."""
import ctypes
import datetime as dt
import json
import os
import queue
import shutil
import subprocess
import threading
import time
import tkinter as tk
import webbrowser
from pathlib import Path
from tkinter import messagebox

import win32api
import win32con
import win32gui
import win32process

from widget_support import (NAMES, LABELS, GREEN, AMBER, RED, GRAY, Tray, age_text,
                            clamp_position, fullscreen_window, monitor_at, quota_rows,
                            remember_reports, reset_text, severity, signal_color, headline, short_reset,
                            ACCOUNT_CACHE, fill_claude_windows, claude_history, tracker_snapshot, estimate_lines,
                            clamp_free_position, POLL_INTERVAL_S)

HERE = Path(__file__).resolve().parent
CACHE = HERE / "quota-cache.json"
PREFS = HERE / "widget-prefs.json"
BG, CARD, FG, MUTED, BORDER = "#161c25", "#202936", "#edf2f9", "#a5afbd", "#344052"
DASHBOARD = "http://127.0.0.1:10100"


def load_json(path, default):
    try:
        result = json.loads(path.read_text(encoding="utf-8"))
        return result if isinstance(result, dict) else default
    except (ValueError, OSError):
        return default


def save_json(path, value):
    temporary = path.with_suffix(".tmp")
    temporary.write_text(json.dumps(value, ensure_ascii=False), encoding="utf-8")
    temporary.replace(path)


def fetch(previous):
    exe = shutil.which("ocx.cmd") or shutil.which("ocx")
    if not exe:
        raise RuntimeError("OpenCodex 실행 파일 확인")
    result = subprocess.run([exe, "provider", "quota", "--json"], capture_output=True,
                            timeout=40, creationflags=subprocess.CREATE_NO_WINDOW)
    if result.returncode:
        error = result.stderr.decode("utf-8", "replace").lower()
        if "admin token" in error or "unauthorized" in error:
            raise RuntimeError("관리 인증 확인 필요")
        if any(word in error for word in ("econnrefused", "not running", "no running")):
            raise RuntimeError("OpenCodex 실행 확인")
        raise RuntimeError("사용량 조회 실패")
    data = json.loads(result.stdout.decode("utf-8", "replace"))
    if not isinstance(data, dict) or not isinstance(data.get("reports"), list):
        raise ValueError("응답 형식 오류")
    data["_claudeHistory"] = claude_history(data, (previous or {}).get("_claudeHistory"))
    data = fill_claude_windows(data, load_json(ACCOUNT_CACHE, {}))
    data["_fetchedAt"] = int(time.time() * 1000)
    data = remember_reports(data, previous)
    data["_tracker"] = tracker_snapshot((previous or {}).get("_tracker"), data["_fetchedAt"])
    save_json(CACHE, data)
    return data


class Widget:
    def __init__(self, *, start_services=True):
        self.root = tk.Tk()
        self.root.withdraw()
        self.root.title("AI 사용량")
        self.root.overrideredirect(True)
        self.root.configure(bg=BG)
        self.root.attributes("-topmost", True)
        self.scale = max(1.0, self.root.winfo_fpixels("1i") / 96)
        self.prefs = load_json(PREFS, {})
        self.prefs.setdefault("selected", ["anthropic", "openai"])
        self.prefs.setdefault("pinned", False)
        self.prefs.setdefault("auto_fullscreen", True)
        self.prefs.setdefault("alerts", False)
        self.prefs.setdefault("side", "right")
        self.prefs.setdefault("snooze_until", 0)
        self.prefs.setdefault("edge_handle", False)
        if self.prefs.get("version", 0) < 3:
            self.prefs["pinned"] = False
        self.expanded = bool(self.prefs["pinned"])
        self.details = False
        self.busy = False
        self.failed = False
        self.failure_reason = ""
        self.closed = False
        self.settings_window = None
        self.menu_open = False
        self.dragging = False
        self.last_attempt = 0
        self.last_draw = 0
        self.last_visibility_check = 0
        self.last_monitor_check = 0
        self.fullscreen = False
        self.left_down = False
        self.thresholds = {}
        self.results = queue.Queue()
        self.actions = queue.Queue()
        self.tray = None
        self.data = load_json(CACHE, {})
        remember_reports(self.data, self.data)
        primary = monitor_at(0, 0)["Work"]
        self.anchor_x = self.prefs.get("dock_x", primary[2] - 1)
        self.anchor_y = self.prefs.get("dock_y", primary[3] - self.k(180))
        self.area = monitor_at(self.anchor_x, self.anchor_y)["Work"]
        self.prefs.update(version=3, dock_x=self.anchor_x, dock_y=self.anchor_y)
        self.save()
        self.surface = tk.Frame(self.root, bg=BG, highlightbackground=BORDER, highlightthickness=1)
        self.surface.pack(fill="both", expand=True)
        self.root.bind("<Escape>", lambda e: self.collapse())
        self.root.bind("<F5>", lambda e: self.refresh())
        self.root.bind("<FocusOut>", lambda e: self.root.after(160, self.check_focus))
        self.root.protocol("WM_DELETE_WINDOW", self.collapse)
        self.build()
        self.root.update_idletasks()
        self.hwnd = win32gui.GetParent(self.root.winfo_id()) or self.root.winfo_id()
        style = win32gui.GetWindowLong(self.hwnd, win32con.GWL_EXSTYLE)
        win32gui.SetWindowLong(self.hwnd, win32con.GWL_EXSTYLE, style | win32con.WS_EX_TOOLWINDOW)
        if start_services:
            try:
                self.tray = Tray(HERE, self.actions.put)
            except Exception:
                # Keep the handle accessible if the notification area isn't available.
                self.prefs["snooze_until"] = 0
            self.refresh()
            self.pulse()
        self.sync_visibility()

    def k(self, value):
        return round(value * self.scale)

    def save(self):
        try:
            save_json(PREFS, self.prefs)
        except OSError:
            self.save_failed = True
        else:
            self.save_failed = False

    def rows(self):
        return quota_rows(self.data, self.prefs["selected"], self.failed)

    def button(self, parent, text, command, active=False):
        return tk.Button(parent, text=text, command=command, bg=BORDER if active else BG,
                         fg=FG, activebackground=BORDER, activeforeground=FG,
                         relief="flat", borderwidth=0, padx=5, pady=2, cursor="hand2",
                         font=("Malgun Gothic", 8), takefocus=True, highlightthickness=0)

    def build(self):
        if self.closed:
            return
        for child in self.surface.winfo_children():
            child.destroy()
        if not self.expanded:
            self.handle = tk.Canvas(self.surface, width=self.k(14), height=self.k(48),
                                    bg=BG, bd=0, highlightthickness=0, cursor="hand2")
            self.handle.pack()
            self.handle.create_rectangle(self.k(3), self.k(10), self.k(6), self.k(38),
                                         fill=signal_color(self.rows()), outline="", tags="signal")
            self.handle.create_text(self.k(10), self.k(24), text="‹" if self.prefs["side"] == "right" else "›",
                                    fill=FG, font=("Segoe UI", 9))
            self.bind_drag(self.handle)
            self.handle.bind("<Button-3>", self.context_menu)
        else:
            header = tk.Frame(self.surface, bg=BG, cursor="fleur")
            header.pack(fill="x", padx=7, pady=(4, 3))
            self.bind_drag(header)
            title = tk.Label(header, text="사용량", bg=BG, fg=FG, font=("Malgun Gothic", 9, "bold"), cursor="fleur")
            title.pack(side="left")
            self.bind_drag(title)
            self.button(header, "숨김", self.collapse).pack(side="right")
            self.more_button = self.button(header, "⋯", self.more_menu)
            self.more_button.pack(side="right", padx=3)
            self.button(header, "고정", self.toggle_pin, self.prefs["pinned"]).pack(side="right")
            self.refresh_button = self.button(header, "↻", self.refresh)
            self.refresh_button.pack(side="right", padx=2)
            viewport = tk.Frame(self.surface, bg=BG)
            viewport.pack(fill="both", expand=True, padx=7)
            self.body = tk.Canvas(viewport, bg=BG, bd=0, highlightthickness=0, width=self.k(232))
            if self.details:
                scrollbar = tk.Scrollbar(viewport, command=self.body.yview, width=self.k(7))
                scrollbar.pack(side="right", fill="y")
                self.body.configure(yscrollcommand=scrollbar.set)
            self.body.pack(side="left", fill="both", expand=True)
            self.body.bind("<MouseWheel>", lambda e: self.body.yview_scroll(-int(e.delta / 120), "units"))
            footer = tk.Frame(self.surface, bg=BG)
            footer.pack(fill="x", padx=7, pady=(2, 4))
            self.status = tk.Label(footer, bg=BG, fg=MUTED, anchor="w", font=("Malgun Gothic", 7))
            self.status.pack(side="left")
            self.button(footer, "요약 ‹" if self.details else "상세 ›", self.toggle_details).pack(side="right")
            self.render_body()
        self.position()

    def render_body(self):
        if not self.expanded:
            self.handle.itemconfigure("signal", fill=signal_color(self.rows()))
            return
        c = self.body
        scroll = c.yview()[0]
        c.delete("all")
        width = self.k(228)
        y = self.k(3)
        for row in self.rows():
            if not self.details:
                summary = headline(row["windows"])
                c.create_text(self.k(3), y + self.k(10), anchor="w", text=row["name"], fill=FG,
                              font=("Malgun Gothic", 8, "bold"))
                tone = GRAY
                if summary:
                    label, value, reset = summary
                    tone = GRAY if row["stale"] else RED if value >= 90 else AMBER if value >= 70 else GREEN
                    label = LABELS.get(label, label)[:7]
                    c.create_text(self.k(67), y + self.k(10), anchor="w", text=f"{label} {value:.0f}%",
                                  fill=tone, font=("Malgun Gothic", 8, "bold"))
                    right_text = row["issue"] or "↻ " + short_reset(reset)
                    c.create_text(width, y + self.k(10), anchor="e", text=right_text,
                                  fill=AMBER if row["issue"] else MUTED, font=("Malgun Gothic", 7))
                    c.create_rectangle(self.k(3), y + self.k(24), width, y + self.k(26), fill=CARD, outline="")
                    if value:
                        c.create_rectangle(self.k(3), y + self.k(24), self.k(3) + (width - self.k(3)) * value / 100,
                                           y + self.k(26), fill=tone, outline="")
                else:
                    c.create_text(width, y + self.k(10), anchor="e", text=row["issue"], fill=AMBER,
                                  font=("Malgun Gothic", 8))
                y += self.k(29)
                continue
            c.create_text(self.k(4), y, anchor="nw", text=row["name"], fill=FG, font=("Malgun Gothic", 9, "bold"))
            if row["issue"]:
                c.create_text(width, y, anchor="ne", text=row["issue"], fill=AMBER, font=("Malgun Gothic", 8))
            y += self.k(21)
            if not row["windows"]:
                c.create_text(self.k(4), y, anchor="nw", text="대시보드에서 연결 상태를 확인해 주세요.",
                              fill=MUTED, font=("Malgun Gothic", 8))
                y += self.k(24)
            for label, value, reset in row["windows"]:
                label = LABELS.get(label, label)
                c.create_text(self.k(4), y, anchor="nw", text=f"{label}  {value:.0f}%"[:45],
                              fill=GRAY if row["stale"] else FG, font=("Malgun Gothic", 9))
                c.create_text(width, y + self.k(21), anchor="ne", text=reset_text(reset),
                              fill=MUTED, font=("Malgun Gothic", 8))
                y += self.k(38)
                c.create_rectangle(self.k(4), y, width, y + self.k(4), fill=CARD, outline="")
                if value:
                    tone = GRAY if row["stale"] else RED if value >= 90 else AMBER if value >= 70 else GREEN
                    c.create_rectangle(self.k(4), y, self.k(4) + (width - self.k(4)) * value / 100,
                                       y + self.k(4), fill=tone, outline="")
                y += self.k(11)
            if row["windows"]:
                prefix = "마지막 확인값 · " if row["stale"] else "자료 확인 · "
                c.create_text(self.k(4), y, anchor="nw", text=prefix + age_text(row["at"]),
                              fill=AMBER if row["stale"] else MUTED, font=("Malgun Gothic", 8))
                y += self.k(24)
            for line in estimate_lines(row, self.data, time.time() * 1000):
                c.create_text(self.k(4), y, anchor="nw", text=line, fill=MUTED, font=("Malgun Gothic", 8))
                y += self.k(20)
            c.create_line(0, y, width, y, fill=BORDER)
            y += self.k(9)
        if not self.rows():
            c.create_text(self.k(4), y, anchor="nw", text="⋯ 설정에서 표시할 서비스 선택", fill=MUTED, font=("Malgun Gothic", 8))
            y += self.k(30)
        available = max(self.k(60), self.area[3] - self.area[1] - self.k(90))
        c.configure(height=min(y, self.k(340), available), scrollregion=(0, 0, width, y))
        c.yview_moveto(scroll)
        fetched = self.data.get("_fetchedAt")
        status = "갱신 중…" if self.busy else (
            age_text(fetched) + " 값 · 재시도 대기" if fetched else "조회 실패 · 재시도 대기"
        ) if self.failed else "조회 · " + age_text(fetched)
        self.refresh_button.configure(state="disabled" if self.busy else "normal")
        if self.failed and self.details:
            status += "\n" + (self.failure_reason or "갱신 실패")
        if getattr(self, "save_failed", False):
            status += " · 설정 저장 실패"
        self.status.configure(text=status, fg=AMBER if self.failed else MUTED)

    def toggle_details(self):
        self.details = not self.details
        self.build()

    def position(self):
        if self.dragging:
            return
        self.root.update_idletasks()
        width, height = self.root.winfo_reqwidth(), self.root.winfo_reqheight()
        x, y = clamp_position(self.area, width, height, self.prefs["side"], self.anchor_y)
        if self.expanded and not self.prefs["edge_handle"]:
            x = max(self.area[0], self.area[2] - width - self.k(12))
            y = max(self.area[1], self.area[3] - height - self.k(12))
        if self.expanded and all(isinstance(self.prefs.get(key), int) for key in ("panel_x", "panel_y")):
            self.area = monitor_at(self.prefs["panel_x"], self.prefs["panel_y"])["Work"]
            x, y = clamp_free_position(self.area, width, height, self.prefs["panel_x"], self.prefs["panel_y"])
        self.root.geometry(f"{width}x{height}")
        self.move_window(self.root, x, y)

    @staticmethod
    def move_window(window, x, y):
        # Win32 coordinates remain absolute on monitors left/above the primary.
        window.update_idletasks()
        hwnd = win32gui.GetParent(window.winfo_id()) or window.winfo_id()
        win32gui.SetWindowPos(hwnd, 0, int(x), int(y), 0, 0,
                             win32con.SWP_NOSIZE | win32con.SWP_NOZORDER | win32con.SWP_NOACTIVATE)

    def bind_drag(self, target):
        target.bind("<ButtonPress-1>", self.start_drag)
        target.bind("<B1-Motion>", self.drag)
        target.bind("<ButtonRelease-1>", self.end_drag)

    def start_drag(self, event):
        self.dragging = True
        self.moved = False
        self.drag_start = (event.x_root, event.y_root)
        self.drag_offset = (event.x_root - self.root.winfo_x(), event.y_root - self.root.winfo_y())

    def drag(self, event):
        if max(abs(event.x_root - self.drag_start[0]), abs(event.y_root - self.drag_start[1])) > self.k(4):
            self.moved = True
            x, y = event.x_root - self.drag_offset[0], event.y_root - self.drag_offset[1]
            self.move_window(self.root, x, y)

    def end_drag(self, event):
        self.dragging = False
        if self.moved:
            self.area = monitor_at(event.x_root, event.y_root)["Work"]
            if self.expanded:
                x, y = clamp_free_position(self.area, self.root.winfo_reqwidth(), self.root.winfo_reqheight(),
                                           event.x_root - self.drag_offset[0], event.y_root - self.drag_offset[1])
                self.prefs.update(panel_x=x, panel_y=y)
            self.prefs["side"] = "left" if event.x_root < (self.area[0] + self.area[2]) / 2 else "right"
            self.anchor_x = self.area[0] if self.prefs["side"] == "left" else self.area[2] - 1
            self.anchor_y = event.y_root - self.drag_offset[1]
            self.anchor_y = max(self.area[1], min(self.anchor_y, self.area[3] - self.k(52)))
            self.prefs.update(dock_x=self.anchor_x, dock_y=self.anchor_y)
            self.save()
            self.build()
        elif not self.expanded:
            self.expand()

    def expand(self):
        self.prefs["snooze_until"] = 0
        self.save()
        self.expanded = True
        self.build()
        self.sync_visibility()
        if not self.fullscreen:
            self.root.lift()
            self.root.focus_force()

    def collapse(self):
        if self.settings_window and self.settings_window.winfo_exists():
            return
        self.expanded = False
        self.details = False
        self.build()
        self.sync_visibility()

    def toggle_pin(self):
        self.prefs["pinned"] = not self.prefs["pinned"]
        self.save()
        self.build()

    def our_foreground(self):
        hwnd = win32gui.GetForegroundWindow()
        return bool(hwnd and win32process.GetWindowThreadProcessId(hwnd)[1] == os.getpid())

    def check_focus(self):
        if self.closed or not self.expanded or self.prefs["pinned"] or self.dragging or self.menu_open:
            return
        if self.tray and self.tray.menu_open:
            return
        if not self.our_foreground():
            self.collapse()

    def popup(self, menu, x, y):
        self.menu_open = True
        try:
            menu.tk_popup(x, y)
        finally:
            # tk_popup returns before the menu closes; track the actual mapped menu.
            self.active_menu = menu
            menu.bind("<Unmap>", lambda e: self.menu_closed())

    def menu_closed(self):
        self.menu_open = False
        self.root.after(150, self.check_focus)

    def context_menu(self, event):
        menu = tk.Menu(self.root, tearoff=0)
        menu.add_command(label="사용량 열기", command=self.expand)
        menu.add_command(label="새로고침", command=self.refresh)
        menu.add_command(label="설정", command=self.open_settings)
        menu.add_command(label="종료", command=self.close)
        self.popup(menu, event.x_root, event.y_root)

    def more_menu(self):
        menu = tk.Menu(self.root, tearoff=0)
        menu.add_command(label="지금 새로고침", command=self.refresh)
        menu.add_command(label="설정", command=self.open_settings)
        menu.add_command(label="대시보드 열기", command=self.open_dashboard)
        menu.add_command(label="창 고정 해제" if self.prefs["pinned"] else "창 고정", command=self.toggle_pin)
        menu.add_separator()
        for label, minutes in (("30분 숨기기", 30), ("1시간 숨기기", 60), ("오늘 숨기기", None)):
            menu.add_command(label=label, command=lambda m=minutes: self.snooze(m))
        self.popup(menu, self.more_button.winfo_rootx(), self.more_button.winfo_rooty() + self.more_button.winfo_height())

    def snooze(self, minutes):
        if not self.tray or not self.tray.ready:
            messagebox.showinfo("잠시 숨기기", "트레이 아이콘을 사용할 수 없어 숨길 수 없습니다.", parent=self.root)
            return
        end = time.time() + minutes * 60 if minutes is not None else dt.datetime.combine(dt.date.today() + dt.timedelta(days=1), dt.time()).timestamp()
        self.prefs["snooze_until"] = end
        self.save()
        self.expanded = False
        self.build()
        self.sync_visibility()

    def open_dashboard(self):
        webbrowser.open(DASHBOARD)

    def open_settings(self):
        self.prefs["snooze_until"] = 0
        self.save()
        if self.settings_window and self.settings_window.winfo_exists():
            self.settings_window.lift()
            return
        self.expand()
        dialog = self.settings_window = tk.Toplevel(self.root)
        dialog.title("AI 사용량 설정")
        dialog.configure(bg=BG)
        dialog.resizable(False, False)
        dialog.attributes("-topmost", True)
        frame = tk.Frame(dialog, bg=BG, padx=18, pady=14)
        frame.pack(fill="both", expand=True)
        tk.Label(frame, text="표시할 서비스", bg=BG, fg=FG, font=("Malgun Gothic", 10, "bold")).pack(anchor="w", pady=(0, 6))
        variables = {}

        def check(label, variable):
            tk.Checkbutton(frame, text=label, variable=variable, bg=BG, fg=FG, selectcolor=CARD,
                           activebackground=BG, activeforeground=FG, font=("Malgun Gothic", 9)).pack(anchor="w", pady=2)

        for pid, name in NAMES.items():
            variables[pid] = tk.BooleanVar(value=pid in self.prefs["selected"])
            check(name, variables[pid])
        full = tk.BooleanVar(value=self.prefs["auto_fullscreen"])
        alerts = tk.BooleanVar(value=self.prefs["alerts"])
        edge = tk.BooleanVar(value=self.prefs["edge_handle"])
        tk.Frame(frame, bg=BORDER, height=1).pack(fill="x", pady=10)
        check("전체화면 영상·발표 중 자동 숨김", full)
        check("화면 가장자리에 손잡이 표시", edge)
        check("70%·90%에 도달하면 알림", alerts)
        tk.Label(frame, text="알림은 단계가 높아질 때 한 번만 표시합니다.\n숨김·전체화면 중에는 알리지 않습니다.",
                 bg=BG, fg=MUTED, justify="left", font=("Malgun Gothic", 8)).pack(anchor="w", pady=7)

        def apply_settings():
            self.prefs.update(selected=[p for p, v in variables.items() if v.get()],
                              auto_fullscreen=full.get(), alerts=alerts.get(), edge_handle=edge.get())
            self.save()
            dialog.destroy()
            self.settings_window = None
            self.build()
            self.root.focus_force()

        self.button(frame, "저장", apply_settings).pack(fill="x", pady=(8, 0))
        dialog.protocol("WM_DELETE_WINDOW", lambda: (dialog.destroy(), setattr(self, "settings_window", None)))
        dialog.update_idletasks()
        x, y = clamp_position(self.area, dialog.winfo_reqwidth(), dialog.winfo_reqheight(), self.prefs["side"], self.anchor_y)
        self.move_window(dialog, x, y)
        dialog.focus_force()

    def refresh(self):
        if self.busy or self.closed:
            return
        self.busy = True
        self.last_attempt = time.monotonic()
        self.render_body()
        previous = self.data

        def worker():
            try:
                self.results.put((fetch(previous), False))
            except subprocess.TimeoutExpired:
                self.results.put((None, "응답 지연 · 자동 재시도"))
            except RuntimeError as error:
                self.results.put((None, str(error)))
            except Exception:
                self.results.put((None, "조회 실패 · 자동 재시도"))
        threading.Thread(target=worker, daemon=True).start()

    def accept_result(self, data, failed):
        self.busy, self.failed = False, bool(failed)
        self.failure_reason = failed if isinstance(failed, str) else ""
        if data is not None:
            self.data = data
        self.check_thresholds()
        self.render_body()
        self.position()

    def check_thresholds(self):
        events = []
        for row in self.rows():
            if row["stale"]:
                continue
            for label, value, reset in row["windows"]:
                key = row["id"] + ":" + label
                level = severity(value)
                old = self.thresholds.get(key)
                self.thresholds[key] = level
                if old is not None and level > old:
                    events.append(f"{row['name']} {LABELS.get(label, label)} {value:.0f}%")
        if events and self.prefs["alerts"] and self.tray and not self.fullscreen and self.prefs["snooze_until"] <= time.time():
            self.tray.notify("\n".join(events))

    def sync_visibility(self):
        tray_only = not self.expanded and not self.prefs["edge_handle"] and self.tray and self.tray.ready
        hidden = self.fullscreen or self.prefs["snooze_until"] > time.time() or tray_only
        if hidden:
            self.root.withdraw()
            if self.settings_window and self.settings_window.winfo_exists():
                self.settings_window.withdraw()
        elif self.root.state() == "withdrawn":
            self.position()
            self.root.deiconify()
            win32gui.ShowWindow(self.hwnd, win32con.SW_SHOWNOACTIVATE)
            if self.settings_window and self.settings_window.winfo_exists():
                self.settings_window.deiconify()

    def pulse(self):
        if self.closed:
            return
        try:
            while not self.actions.empty():
                action = self.actions.get_nowait()
                {"show": self.expand, "refresh": self.refresh, "settings": self.open_settings,
                 "hide30": lambda: self.snooze(30), "hide60": lambda: self.snooze(60),
                 "hideToday": lambda: self.snooze(None), "quit": self.close}[action]()
                if self.closed:
                    return
            now = time.monotonic()
            if now - self.last_visibility_check >= 0.5:
                try:
                    self.fullscreen = bool(self.prefs["auto_fullscreen"] and fullscreen_window())
                except win32gui.error:
                    self.fullscreen = False
                self.last_visibility_check = now
            while not self.results.empty():
                self.accept_result(*self.results.get_nowait())
            down = bool(win32api.GetAsyncKeyState(win32con.VK_LBUTTON) & 0x8000)
            if down and not self.left_down and self.expanded and not self.prefs["pinned"] and not self.menu_open:
                x, y = win32gui.GetCursorPos()
                inside = self.root.winfo_x() <= x < self.root.winfo_x() + self.root.winfo_width() and self.root.winfo_y() <= y < self.root.winfo_y() + self.root.winfo_height()
                if not inside and not self.dragging and not (self.tray and self.tray.menu_open):
                    self.collapse()
            self.left_down = down
            if now - self.last_monitor_check > 2 and not self.dragging:
                area = monitor_at(self.anchor_x, self.anchor_y)["Work"]
                if area != self.area:
                    self.area = area
                    self.build()
                self.last_monitor_check = now
            if now - self.last_attempt >= POLL_INTERVAL_S:
                self.refresh()
            if now - self.last_draw >= 15 and not self.dragging:
                self.render_body()
                self.position()
                self.last_draw = now
            if self.tray:
                tip = self.tray_text()
                self.tray.update(signal_color(self.rows()), tip)
                if not self.tray.ready and self.prefs["snooze_until"]:
                    self.prefs["snooze_until"] = 0
                    self.save()
            self.sync_visibility()
        finally:
            if not self.closed:
                self.root.after(100, self.pulse)

    def tray_text(self):
        lines = ["AI 사용량 · 클릭해서 열기"]
        for row in self.rows():
            item = headline(row["windows"])
            value = f"{LABELS.get(item[0], item[0])} {item[1]:.0f}%" if item else "사용량 없음"
            if row["issue"]:
                value += " · " + row["issue"]
            lines.append(row["name"] + "  " + value)
        if self.failed:
            lines.append(self.failure_reason or "갱신 실패")
        if self.prefs["snooze_until"] > time.time():
            lines.append("잠시 숨김 중")
        return "\n".join(lines)[:127]

    def close(self):
        self.closed = True
        self.save()
        if self.tray:
            self.tray.close()
        self.root.destroy()


def main():
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except (AttributeError, OSError):
        pass
    kernel = ctypes.windll.kernel32
    kernel.CreateMutexW.restype = ctypes.c_void_p
    kernel.CreateMutexW.argtypes = (ctypes.c_void_p, ctypes.c_bool, ctypes.c_wchar_p)
    mutex = kernel.CreateMutexW(None, False, "Local\\OpenCodexQuotaWidget")
    if kernel.GetLastError() == 183:
        hwnd = win32gui.FindWindow("OpenCodexQuotaTrayV2", None)
        if hwnd:
            win32gui.PostMessage(hwnd, Tray.SHOW, 0, 0)
        kernel.CloseHandle.argtypes = (ctypes.c_void_p,)
        kernel.CloseHandle(mutex)
        return
    try:
        Widget().root.mainloop()
    finally:
        kernel.CloseHandle.argtypes = (ctypes.c_void_p,)
        kernel.CloseHandle(mutex)


if __name__ == "__main__":
    main()
