"""Quota formatting and Windows integration. No credentials are read here."""
import datetime as dt
import math
import json
import re
import http.client
import urllib.request
import os
import time
from pathlib import Path

import win32api
import win32con
import win32gui
import win32process

NAMES = {"anthropic": "Claude", "openai": "GPT", "xai": "Grok", "google-antigravity": "Google"}
LABELS = {"5h": "5시간", "wk": "주간", "mo": "월간"}
GREEN, AMBER, RED, GRAY = "#40b89a", "#e9b95b", "#ef7979", "#8993a5"
# OpenCodex quota-wire.ts: display cache 5 min, account cache 10 min.
# Allow two minutes for polling/request completion; keep local polling separate.
DATA_STALE_MS = 12 * 60_000
# The widget polls every POLL_INTERVAL_S. Two polls plus the 40 s command timeout
# fit inside POLL_STALE_MS, so one failed poll does not raise a delay warning.
POLL_INTERVAL_S = 120
POLL_STALE_MS = 5 * 60_000
# OpenCodex sometimes returns only one of Claude's 5h/weekly windows in a read.
# Keep a window that a read omitted until it resets or this limit passes.
WINDOW_KEEP_MS = 3 * 60 * 60_000
WINDOW_ORDER = {"5h": 0, "wk": 1, "mo": 2}
# OpenCodex keeps each Claude account's latest windows here (percent and reset only).
ACCOUNT_CACHE = Path.home() / ".opencodex" / "provider-account-quota-cache.json"


def percent(value):
    return isinstance(value, (int, float)) and not isinstance(value, bool) and math.isfinite(value)


def timestamp(value):
    if percent(value) and value > 0:
        return value * 1000 if value < 1e11 else value
    if isinstance(value, str):
        try:
            return dt.datetime.fromisoformat(value.replace("Z", "+00:00")).timestamp() * 1000
        except ValueError:
            pass
    return None


def windows(report):
    q = report.get("quota") or {}
    agg = report.get("aggregation") or {}
    cur = (agg.get("currentAccount") or {}).get("quota") or {}
    out = []
    for label, field in (("5h", "fiveHour"), ("wk", "weekly"), ("mo", "monthly")):
        value = q.get(field + "Percent")
        if percent(value):
            reset = q.get(field + "ResetAt") or cur.get(field + "ResetAt")
            if label == "wk":
                reset = reset or (agg.get("weekly") or {}).get("nextRecoveryAt")
            out.append((label, max(0, min(100, value)), timestamp(reset)))
    for w in q.get("customWindows") or []:
        if isinstance(w, dict) and percent(w.get("percent")):
            out.append((str(w.get("label") or "기타").replace(" (Weekly)", ""),
                        max(0, min(100, w["percent"])), timestamp(w.get("resetAt"))))
    return out


def claude_history(data, previous):
    history = dict(previous or {})
    report = next((r for r in data["reports"] if r.get("provider") == "anthropic"), {})
    q = report.get("quota") or {}
    five, week = q.get("fiveHourPercent"), q.get("weeklyPercent")
    end, week_end = timestamp(q.get("fiveHourResetAt")), timestamp(q.get("weeklyResetAt"))
    observed = timestamp(q.get("updatedAt") or report.get("updatedAt"))
    if not all(percent(x) and 0 <= x <= 100 for x in (five, week)):
        return history
    if not observed or not end or not week_end or min(end, week_end) <= observed:
        return history
    if observed <= history.get("at", 0):
        return history
    if abs(week_end - history.get("weekEnd", 0)) > 60_000 or week < history.get("week", 0):
        history = {}
    # Anchor within each 5h window so integer rounding and duplicate polls do not
    # bias the conversion. Never count the unobserved gap across a reset.
    if abs(end - history.get("end", 0)) > 60_000 or five < history.get("five", 0):
        history["pastFive"] = history.get("pastFive", 0) + history.get("deltaFive", 0)
        history["pastWeek"] = history.get("pastWeek", 0) + history.get("deltaWeek", 0)
        history.update(baseFive=five, baseWeek=week)
    history.update(at=observed, weekEnd=week_end, end=end, five=five, week=week,
                   deltaFive=five - history["baseFive"], deltaWeek=week - history["baseWeek"])
    return history


def tracker_snapshot(previous, now):
    state = dict(previous or {})
    wait = 3_600_000 if state.get("checked") else 300_000
    if 0 <= now - state.get("attempt", 0) < wait:
        return state
    state["attempt"] = now
    try:
        request = urllib.request.Request("https://codex-resets-tracker.com/ko/",
                                         headers={"User-Agent": "OpenCodex-Quota-Widget/1.0", "Accept": "text/html"})
        with urllib.request.urlopen(request, timeout=5) as response:
            html = response.read(1_000_000).decode("utf-8")
        script = re.search(r'<script id="reset-data" type="application/json">(.*?)</script>', html, re.S)
        if script is None:
            return state
        feed = json.loads(script[1])
        checked = timestamp(feed["checkedAt"])
        latest = max(timestamp(e["at"]) for e in feed["events"] if e.get("type") == "regular"
                     and e.get("status") == "confirmed" and e.get("basis") == "confirmedTime")
        pairs = re.findall(r"<span>(24|48|72)시간 이내</span>\s*<strong>(\d{1,3})%</strong>", html)
        odds = {h: int(p) for h, p in pairs if int(p) <= 100}
        if checked and latest:
            state.update(checked=checked, latest=latest, odds=odds)
    except (OSError, ValueError, KeyError, TypeError, AttributeError, http.client.HTTPException):
        pass
    return state


def estimate_lines(row, data, now):
    if row["id"] == "anthropic":
        h = data.get("_claudeHistory") or {}
        if row["stale"] or h.get("at") != row["at"] or now >= h.get("weekEnd", 0):
            return ["5시간 환산 · 최신 사용량 대기"]
        five = h.get("pastFive", 0) + h["deltaFive"]
        week = h.get("pastWeek", 0) + h["deltaWeek"]
        if h["week"] == 100:
            return ["주간 잔여 · 5시간 한도 0회분"]
        if five < 20 or week < 3:
            return ["5시간 한도 환산 · 표본 수집 중"]
        return [f"주간 잔여 ≈ 5시간 한도 {(100-h['week'])*five/week/100:.1f}회분"]
    if row["id"] == "openai":
        s = data.get("_tracker") or {}
        if not s.get("latest"):
            return ["전체 초기화 · 트래커 자료 대기"]
        date = dt.datetime.fromtimestamp(s["latest"] / 1000).strftime("%m/%d")
        lines = [f"전체 초기화 · 최근 {date} (트래커)"]
        odds = s.get("odds") or {}
        if now - s["checked"] < 2 * 86400_000 and all(h in odds for h in ("24", "48", "72")):
            lines.append("추정 " + " · ".join(f"{h}h {odds[h]}%" for h in ("24", "48", "72")))
        return lines
    return []


def age_text(stamp, now=None):
    if not stamp:
        return "갱신 시각 미확인"
    minutes = max(0, int(((now or time.time() * 1000) - stamp) / 60000))
    if minutes < 1:
        return "방금"
    if minutes < 60:
        return f"{minutes}분 전"
    if minutes < 1440:
        return f"{minutes // 60}시간 {minutes % 60}분 전"
    return f"{minutes // 1440}일 전"


def reset_text(stamp, now=None):
    if not stamp:
        return "초기화 시각 미제공"
    seconds = (stamp - (now or time.time() * 1000)) / 1000
    if seconds <= 0:
        return "초기화 시각 경과 · 갱신 대기"
    minutes = math.ceil(seconds / 60)
    days, hours = divmod(minutes // 60, 24)
    duration = f"{days}일 {hours}시간" if days else f"{hours}시간 {minutes % 60}분" if hours else f"{minutes}분"
    return duration + " 후 초기화"


def short_reset(stamp, now=None):
    if not stamp:
        return "시간 미제공"
    seconds = (stamp - (now or time.time() * 1000)) / 1000
    if seconds <= 0:
        return "갱신 대기"
    minutes = math.ceil(seconds / 60)
    days, hours = divmod(minutes // 60, 24)
    return f"{days}일 {hours}시간" if days else f"{hours}시간 {minutes % 60}분" if hours else f"{minutes}분"


def headline(ws):
    """Show the highest warning tier; prefer long-term quotas within a tier."""
    return min(ws, key=lambda w: (-severity(w[1]),
               {"wk": 0, "mo": 1, "5h": 2}.get(w[0], 3), -w[1])) if ws else None


def report_issue(report):
    if report is None:
        return "연결 확인 필요"
    # Classify errors, never show raw provider errors (they may contain identifiers).
    error = str(report.get("error") or report.get("status") or "").lower()
    if any(word in error for word in ("401", "unauthorized", "not logged", "expired", "unauthenticated")):
        return "재연결 필요"
    return "사용량 확인 불가"


def fill_claude_windows(data, cache, now=None):
    """Fill a Claude window the provider row omitted from OpenCodex's fresh account cache.

    The provider row drops a window that Anthropic marks inactive in one read, while the
    account cache still holds both the 5h and weekly values from the same probes.
    """
    now = now or time.time() * 1000
    rows = [r for k, r in ((cache or {}).get("rows") or {}).items()
            if isinstance(k, str) and k.startswith("anthropic\0") and isinstance(r, dict)]
    rows = [r for r in rows if now - (timestamp(r.get("updatedAt")) or 0) <= DATA_STALE_MS]
    if not rows:
        return data
    row = max(rows, key=lambda r: timestamp(r.get("updatedAt")))
    for report in data.get("reports", []):
        if not isinstance(report, dict) or report.get("provider") != "anthropic":
            continue
        quota = report.get("quota")
        if not isinstance(quota, dict):
            quota = report["quota"] = {}
        for field in ("fiveHour", "weekly"):
            value, reset = row.get(field + "Percent"), row.get(field + "ResetAt")
            if percent(quota.get(field + "Percent")) or not percent(value):
                continue
            if timestamp(reset) and timestamp(reset) <= now:
                continue
            quota[field + "Percent"] = value
            if reset is not None:
                quota[field + "ResetAt"] = reset
    return data


def remember_reports(data, previous=None):
    remembered = dict((previous or {}).get("_lastGood") or {})
    now = time.time() * 1000
    for report in data.get("reports", []):
        if not isinstance(report, dict):
            continue
        pid = report.get("provider")
        ws = windows(report)
        if pid in NAMES and ws:
            observed = timestamp((report.get("quota") or {}).get("updatedAt") or report.get("updatedAt"))
            observed = observed or data.get("_fetchedAt") or now
            prev = remembered.get(pid) or {}
            merged, seen = merge_windows(ws, prev.get("windows"), window_seen(prev), observed, now)
            remembered[pid] = {"windows": merged, "at": observed, "seen": seen}
    data["_lastGood"] = remembered
    return data


def window_seen(last):
    seen = last.get("seen")
    if isinstance(seen, dict):
        return seen
    # Caches written before per-window times share one provider time.
    return {w[0]: last.get("at") for w in last.get("windows") or []}


def merge_windows(current, previous, seen, observed, now):
    merged = {w[0]: tuple(w) for w in current}
    times = {label: observed for label in merged}
    for w in previous or []:
        if not isinstance(w, (list, tuple)) or len(w) != 3 or w[0] in merged:
            continue
        at, reset = (seen or {}).get(w[0]), w[2]
        if not at or now - at > WINDOW_KEEP_MS or (reset and reset <= now):
            continue
        merged[w[0]], times[w[0]] = tuple(w), at
    labels = sorted(merged, key=lambda label: WINDOW_ORDER.get(label, 3))
    return [merged[label] for label in labels], {label: times[label] for label in labels}


def quota_rows(data, selected, failed=False, now=None):
    now = now or time.time() * 1000
    reports = {r.get("provider"): r for r in (data or {}).get("reports", []) if isinstance(r, dict)}
    result = []
    for pid in NAMES:
        if pid not in selected:
            continue
        report = reports.get(pid)
        ws = windows(report) if report else []
        last = ((data or {}).get("_lastGood") or {}).get(pid, {})
        if ws and last.get("windows"):
            ws, _ = merge_windows(ws, last["windows"], window_seen(last), now, now)
        stamp = timestamp((report or {}).get("updatedAt")) or (data or {}).get("_fetchedAt")
        stamp = last.get("at") or stamp
        # Transport failures belong to the footer. Keep recent values usable,
        # but retain provider-specific errors and both freshness limits below.
        # OpenCodex drops a provider row when one upstream usage read fails
        # (Anthropic's usage endpoint refuses often). A row that is simply
        # missing keeps its recent last-good values until DATA_STALE_MS passes;
        # an explicit provider error is still reported at once.
        last_at = last.get("at")
        missing_recent = (report is None and bool(last.get("windows")) and bool(last_at)
                          and now - last_at <= DATA_STALE_MS)
        issue = "" if ws or missing_recent else report_issue(report)
        fetched = (data or {}).get("_fetchedAt")
        stale = (bool(issue) or not stamp or now - stamp > DATA_STALE_MS
                 or not fetched or now - fetched > POLL_STALE_MS)
        if not issue and stale:
            issue = "갱신 지연"
        result.append({"id": pid, "name": NAMES[pid], "windows": ws or last.get("windows", []),
                       "at": stamp if ws or last else None, "issue": issue, "stale": stale})
    return result


def severity(value):
    return 2 if value >= 90 else 1 if value >= 70 else 0


def signal_color(rows):
    focus = [r for r in rows if r["id"] in ("anthropic", "openai")]
    values = [w[1] for r in focus if not r["stale"] for w in r["windows"]]
    if values and max(values) >= 70:
        return RED if max(values) >= 90 else AMBER
    if not focus or any(r["stale"] for r in focus):
        return GRAY
    return GREEN


def clamp_position(area, width, height, side, y):
    l, t, r, b = area
    width, height = min(width, r - l), min(height, b - t)
    return (l if side == "left" else r - width, max(t, min(int(y), b - height)))


def clamp_free_position(area, width, height, x, y):
    l, t, r, b = area
    return (max(l, min(int(x), max(l, r - width))),
            max(t, min(int(y), max(t, b - height))))


def monitor_at(x, y):
    handle = win32api.MonitorFromPoint((int(x), int(y)), win32con.MONITOR_DEFAULTTONEAREST)
    return win32api.GetMonitorInfo(handle)


def fullscreen_window():
    hwnd = win32gui.GetForegroundWindow()
    if not hwnd or win32process.GetWindowThreadProcessId(hwnd)[1] == os.getpid():
        return False
    if win32gui.GetClassName(hwnd) in ("Progman", "WorkerW", "Shell_TrayWnd", "Shell_SecondaryTrayWnd"):
        return False
    # A maximized ordinary window is not a borderless full-screen presentation.
    style = win32gui.GetWindowLong(hwnd, win32con.GWL_STYLE)
    if style & win32con.WS_CAPTION:
        return False
    rect = win32gui.GetWindowRect(hwnd)
    monitor = win32api.GetMonitorInfo(win32api.MonitorFromWindow(hwnd, win32con.MONITOR_DEFAULTTONEAREST))["Monitor"]
    return rect[0] <= monitor[0] and rect[1] <= monitor[1] and rect[2] >= monitor[2] and rect[3] >= monitor[3]


class Tray:
    """Native notification icon; all callbacks run on the widget's GUI thread."""
    CALLBACK = win32con.WM_USER + 21
    SHOW = win32con.WM_APP + 22

    def __init__(self, folder, dispatch):
        self.dispatch = dispatch
        self.folder = Path(folder)
        self.ready = False
        self.menu_open = False
        self.current = None
        self.tip = "AI 사용량 · 클릭해서 열기"
        self.restart_message = win32gui.RegisterWindowMessage("TaskbarCreated")
        cls = win32gui.WNDCLASS()
        cls.hInstance = win32api.GetModuleHandle(None)
        cls.lpszClassName = "OpenCodexQuotaTrayV2"
        cls.lpfnWndProc = self.wndproc
        self.class_atom = win32gui.RegisterClass(cls)
        self.hwnd = win32gui.CreateWindow(cls.lpszClassName, "AI 사용량 트레이", 0, 0, 0, 0, 0,
                                         0, 0, cls.hInstance, None)
        self.icons = {color: win32gui.LoadImage(0, str(self.folder / name), win32con.IMAGE_ICON,
                                              0, 0, win32con.LR_LOADFROMFILE | win32con.LR_DEFAULTSIZE)
                      for color, name in ((GREEN, "tray-green.ico"), (AMBER, "tray-amber.ico"),
                                          (RED, "tray-red.ico"), (GRAY, "tray-gray.ico"))}
        self.update(GRAY)

    def update(self, color, tip=None):
        tip = (tip or self.tip)[:120]
        if self.ready and (self.current, self.tip) == (color, tip):
            return
        self.current, self.tip = color, tip
        flags = win32gui.NIF_ICON | win32gui.NIF_MESSAGE | win32gui.NIF_TIP
        try:
            win32gui.Shell_NotifyIcon(win32gui.NIM_MODIFY if self.ready else win32gui.NIM_ADD,
                                     (self.hwnd, 1, flags, self.CALLBACK, self.icons[color], tip))
            self.ready = True
        except win32gui.error:
            self.ready = False

    def notify(self, message):
        if self.ready:
            win32gui.Shell_NotifyIcon(win32gui.NIM_MODIFY,
                (self.hwnd, 1, win32gui.NIF_INFO, self.CALLBACK, self.icons[self.current], self.tip,
                 message[:240], 5000, "AI 사용량 알림", win32gui.NIIF_INFO))

    def popup(self):
        menu = win32gui.CreatePopupMenu()
        actions = {1: "show", 2: "refresh", 3: "settings", 4: "hide30", 5: "hide60", 6: "hideToday", 7: "quit"}
        for item, label in ((1, "사용량 열기 / 숨김 해제"), (2, "지금 새로고침"), (3, "설정"),
                            (4, "30분 숨기기"), (5, "1시간 숨기기"), (6, "오늘 숨기기"), (7, "종료")):
            win32gui.AppendMenu(menu, win32con.MF_STRING, item, label)
        self.menu_open = True
        try:
            win32gui.SetForegroundWindow(self.hwnd)
            x, y = win32gui.GetCursorPos()
            command = win32gui.TrackPopupMenu(menu, win32con.TPM_RETURNCMD | win32con.TPM_RIGHTBUTTON,
                                             x, y, 0, self.hwnd, None)
            win32gui.PostMessage(self.hwnd, win32con.WM_NULL, 0, 0)
            if command in actions:
                self.dispatch(actions[command])
        finally:
            win32gui.DestroyMenu(menu)
            self.menu_open = False

    def wndproc(self, hwnd, msg, wp, lp):
        if msg == self.SHOW:
            self.dispatch("show")
            return 0
        if msg == self.CALLBACK:
            if lp in (win32con.WM_LBUTTONUP, win32con.WM_LBUTTONDBLCLK, 0x405):
                self.dispatch("show")
            elif lp == win32con.WM_RBUTTONUP:
                self.popup()
            return 0
        if msg == self.restart_message:
            self.ready = False
            self.update(self.current or GRAY)
            return 0
        return win32gui.DefWindowProc(hwnd, msg, wp, lp)

    def close(self):
        if self.ready:
            win32gui.Shell_NotifyIcon(win32gui.NIM_DELETE, (self.hwnd, 1))
        win32gui.DestroyWindow(self.hwnd)
        for icon in self.icons.values():
            win32gui.DestroyIcon(icon)
