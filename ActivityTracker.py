#!/usr/bin/env python3
"""
ActivityTracker.py — Activity Tracker, portable single-file edition.

A private, automatic time tracker — like Clockify, but 100% free and 100%
local. Watches which app/window you're using, builds a searchable calendar
of your day, lets you attach notes to any activity, and exports to PDF by
day, week, or month. Nothing is ever uploaded anywhere: everything lives in
activity.db, created right next to this file.

FIRST RUN
  This file installs its own dependencies automatically — pywin32, psutil,
  pystray, Pillow (all free, open-source, from the official Python package
  index; nothing else). You just need Python itself installed first: it's
  free — search "Python 3.13" in the Microsoft Store, or get it from
  python.org. Then just run this file again (or the first time — it
  installs what it needs before starting).

RUN
  Double-click this file. If Windows opens it in a text editor instead of
  running it, open a Command Prompt in this folder and run:
      python ActivityTracker.py
  A small icon appears in your system tray (bottom-right of the taskbar,
  possibly under the hidden-icons arrow). Right-click it for the menu:
  Pause/Resume tracking, Open Dashboard (calendar, search, notes, PDF
  export), Open Data Folder, Quit. The dashboard also opens in your browser
  by itself every time the tracker starts (untick "Open dashboard when the
  tracker starts" in that menu to turn this off).

PRIVACY
  Everything — window titles, your notes, the search index — stays in
  activity.db next to this file. Nothing from it is ever sent to the
  internet. The only network request this tool makes is to GitHub, to see
  whether a newer version of this file exists (tray menu: "Check for
  updates…", plus a quiet check every few hours). Delete activity.db any
  time to wipe all data.

UPDATES
  Tray menu -> "Check for updates…". If a newer version is on GitHub, you
  are asked whether to install it; the old file is kept in
  backups\\app-versions\\ and the tracker restarts itself 30 seconds later.
  If the GitHub repository is private, put a read-only access token in a
  file called github_token.txt next to this file.

  For whoever publishes updates: raise APP_VERSION below (e.g. 1.1.0 ->
  1.1.1) before every push — computers only update when the version on
  GitHub is higher than their own.

Every line of this file is plain, readable Python — nothing hidden or
compiled. Open it in Notepad if you want to see exactly what it does.
"""

import importlib.util
import os
import subprocess
import sys

# Raise this before every push to GitHub: other computers install an update
# only when the APP_VERSION in the file on GitHub is higher than their own.
APP_VERSION = "1.2.0"

_REQUIRED = {
    "win32gui": "pywin32", "psutil": "psutil", "pystray": "pystray", "PIL": "Pillow",
    "pynput": "pynput", "openpyxl": "openpyxl",
}


# Nice-to-have: lets escalation auto-capture read the subject of mail composed
# inside the new Outlook's main window. A failed install must never stop the
# tracker from starting, so these are installed best-effort.
_OPTIONAL = {"comtypes": "comtypes"}


def _ensure_dependencies():
    missing = [pip_name for mod_name, pip_name in _REQUIRED.items()
               if importlib.util.find_spec(mod_name) is None]
    if missing:
        print("First run - installing required packages:", ", ".join(missing))
        print("(all free and open-source, from the official Python package index)")
        subprocess.check_call([sys.executable, "-m", "pip", "install", "--quiet", *missing])
        print("Done.")
    missing_optional = [pip_name for mod_name, pip_name in _OPTIONAL.items()
                        if importlib.util.find_spec(mod_name) is None]
    if missing_optional:
        try:
            subprocess.check_call([sys.executable, "-m", "pip", "install", "--quiet", *missing_optional])
        except Exception as e:
            print("Optional package(s) not installed (the tracker works without them):", e)


def _relaunch_silently():
    """Re-run this file under pythonw.exe (no console window) if not already."""
    exe_dir = os.path.dirname(sys.executable)
    exe_name = os.path.basename(sys.executable).lower()
    if exe_name == "pythonw.exe":
        return False
    pythonw_path = os.path.join(exe_dir, "pythonw.exe")
    if not os.path.exists(pythonw_path):
        return False
    subprocess.Popen([pythonw_path, os.path.abspath(__file__), *sys.argv[1:]], close_fds=True)
    return True


if __name__ == "__main__":
    _ensure_dependencies()
    if _relaunch_silently():
        sys.exit(0)

# ── Standard library ─────────────────────────────────────────────────────────
import base64
import calendar
import ctypes
import hashlib
import io
import json
import re
import shutil
import sqlite3
import threading
import time
import tkinter as tk
import webbrowser
from collections import Counter, defaultdict
from datetime import date, datetime, time as dtime, timedelta
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlsplit, parse_qs
import urllib.error
import urllib.request

# ── Third-party (installed automatically above on first run) ────────────────
import openpyxl
import psutil
import win32api
import win32clipboard
import win32gui
import win32process
from pynput import keyboard as pynput_keyboard
from pynput import mouse as pynput_mouse
from PIL import Image, ImageDraw
import pystray

_OPENPYXL_AVAILABLE = True


# ══════════════════════════════════════════════════════════════════════════
# Config + database
# ══════════════════════════════════════════════════════════════════════════

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "activity.db")
BACKUP_DIR = os.path.join(BASE_DIR, "backups")
EVENT_LOG_PATH = os.path.join(BASE_DIR, "tracker_events.log")
BACKUP_KEEP_COUNT = 20   # keep the most recent N timestamped backups, prune older ones
LIVE_MIRROR_PATH = os.path.join(BACKUP_DIR, "live-mirror.db")   # single rolling near-current copy

POLL_INTERVAL_SEC = 5        # how often the tracker samples the active window
IDLE_THRESHOLD_SEC = 180     # no keyboard/mouse input for this long = idle
GAP_CAP_SEC = POLL_INTERVAL_SEC * 3   # caps a single sample's duration (handles sleep/tracker-off gaps)

# Friendly display names for common processes. Anything not listed falls
# back to a title-cased version of the exe name.
APP_NAMES = {
    "chrome.exe": "Chrome", "msedge.exe": "Edge", "firefox.exe": "Firefox",
    "EXCEL.EXE": "Excel", "WINWORD.EXE": "Word", "POWERPNT.EXE": "PowerPoint",
    "OUTLOOK.EXE": "Outlook", "olk.exe": "Outlook",
    "Code.exe": "VS Code", "devenv.exe": "Visual Studio",
    "notepad.exe": "Notepad", "notepad++.exe": "Notepad++",
    "explorer.exe": "File Explorer", "cmd.exe": "Command Prompt",
    "powershell.exe": "PowerShell", "pwsh.exe": "PowerShell",
    "WindowsTerminal.exe": "Terminal", "Slack.exe": "Slack",
    "Teams.exe": "Teams", "ms-teams.exe": "Teams", "Zoom.exe": "Zoom",
    "SAPgui.exe": "SAP", "saplogon.exe": "SAP", "Acrobat.exe": "Acrobat",
    "AcroRd32.exe": "Adobe Reader", "python.exe": "Python", "pythonw.exe": "Python",
}

# A curated palette that fits a dark-theme dashboard.
PALETTE = [
    "#58a6ff", "#3fb950", "#e3b341", "#f85149", "#ffa657", "#bc8cff",
    "#39c5cf", "#7ee787", "#d29922", "#db61a2", "#79c0ff", "#56d4dd",
]


def friendly_app_name(process: str) -> str:
    if process in APP_NAMES:
        return APP_NAMES[process]
    name = process[:-4] if process.lower().endswith(".exe") else process
    return name.replace("_", " ").replace("-", " ").title() or "Unknown"


def color_for(key: str) -> str:
    h = int(hashlib.md5(key.encode("utf-8")).hexdigest(), 16)
    return PALETTE[h % len(PALETTE)]


def get_conn() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH)
    try:
        # WAL is far more resilient to abrupt termination (crash, forced kill,
        # power loss) than the default rollback-journal mode — a half-finished
        # write can't corrupt the main database file. synchronous=NORMAL is the
        # recommended pairing for WAL (still durable, less fsync overhead).
        conn.execute("PRAGMA journal_mode=WAL")
        conn.execute("PRAGMA synchronous=NORMAL")
        conn.execute("""
            CREATE TABLE IF NOT EXISTS samples (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                ts INTEGER NOT NULL,
                process TEXT NOT NULL,
                title TEXT NOT NULL,
                idle INTEGER NOT NULL
            )
        """)
        conn.execute("CREATE INDEX IF NOT EXISTS idx_samples_ts ON samples(ts)")

        # Full-text search index over window titles, kept in sync automatically via
        # the trigger below. External-content FTS5 table: the row data itself lives
        # in `samples`, this just indexes it — so it stays small and fast.
        fts_existed = conn.execute(
            "SELECT name FROM sqlite_master WHERE type='table' AND name='samples_fts'"
        ).fetchone()
        conn.execute("""
            CREATE VIRTUAL TABLE IF NOT EXISTS samples_fts USING fts5(
                title, content='samples', content_rowid='id'
            )
        """)
        if not fts_existed:
            # First time this table is created: backfill the index from any
            # samples that were already logged before search existed.
            conn.execute("INSERT INTO samples_fts(samples_fts) VALUES('rebuild')")
        conn.execute("""
            CREATE TRIGGER IF NOT EXISTS samples_ai AFTER INSERT ON samples BEGIN
                INSERT INTO samples_fts(rowid, title) VALUES (new.id, new.title);
            END
        """)

        # Notes attached to a specific (day, app, window title) activity row —
        # the same grouping shown in the dashboard's Activity Detail table.
        conn.execute("""
            CREATE TABLE IF NOT EXISTS notes (
                date TEXT NOT NULL,
                app TEXT NOT NULL,
                title TEXT NOT NULL,
                note TEXT NOT NULL,
                updated_at INTEGER NOT NULL,
                PRIMARY KEY (date, app, title)
            )
        """)

        # Reminders: freeform notes, optionally attached to one day (shown at the
        # top of that day's Activity Detail) or general (shown under the
        # calendar). Optionally carry a reminder date/scope so the dashboard can
        # flag them as due. `subject` is the short searchable headline (e.g. text
        # captured via the quick-note hotkey); `text` is the longer note body.
        conn.execute("""
            CREATE TABLE IF NOT EXISTS reminders (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                subject TEXT NOT NULL DEFAULT '',
                text TEXT NOT NULL,
                day TEXT,
                importance TEXT NOT NULL DEFAULT 'medium',
                remind_date TEXT,
                remind_scope TEXT,
                dismissed INTEGER NOT NULL DEFAULT 0,
                created_at INTEGER NOT NULL,
                updated_at INTEGER NOT NULL
            )
        """)
        # Migration for reminders tables created before `subject` existed.
        reminder_cols = [r[1] for r in conn.execute("PRAGMA table_info(reminders)").fetchall()]
        if "subject" not in reminder_cols:
            conn.execute("ALTER TABLE reminders ADD COLUMN subject TEXT NOT NULL DEFAULT ''")

        # Critical statements: a curated, severity-tagged pointer list to
        # invoices/statements elsewhere (network drive, SharePoint, etc.) so
        # they don't need to be re-found every time they're needed. `link` is
        # a path or URL, kept as text only — this app never copies the
        # underlying file.
        conn.execute("""
            CREATE TABLE IF NOT EXISTS critical_items (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                title TEXT NOT NULL,
                note TEXT NOT NULL DEFAULT '',
                severity TEXT NOT NULL DEFAULT 'medium',
                link TEXT NOT NULL DEFAULT '',
                resolved INTEGER NOT NULL DEFAULT 0,
                created_at INTEGER NOT NULL,
                updated_at INTEGER NOT NULL
            )
        """)

        # Escalations: same shape as critical_items (curated, severity-tagged
        # list) but a separate bucket for items that have been escalated to
        # someone else, so the two lists don't get mixed together.
        conn.execute("""
            CREATE TABLE IF NOT EXISTS escalations (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                title TEXT NOT NULL,
                note TEXT NOT NULL DEFAULT '',
                severity TEXT NOT NULL DEFAULT 'medium',
                link TEXT NOT NULL DEFAULT '',
                resolved INTEGER NOT NULL DEFAULT 0,
                created_at INTEGER NOT NULL,
                updated_at INTEGER NOT NULL
            )
        """)
        # Sticky notes: a separate, lighter-weight note type from reminders —
        # freeform text on a colored card, optionally pinned to one day. No
        # importance/reminder mechanics; just text, an optional day, and color.
        conn.execute("""
            CREATE TABLE IF NOT EXISTS sticky_notes (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                text TEXT NOT NULL,
                day TEXT,
                color TEXT NOT NULL DEFAULT '#e3b341',
                sort_order INTEGER NOT NULL DEFAULT 0,
                created_at INTEGER NOT NULL,
                updated_at INTEGER NOT NULL
            )
        """)
        # Migration for sticky_notes tables created before manual drag-reorder
        # existed — backfill sort_order from creation order (newest first,
        # matching the previous fixed ordering) so existing notes don't jump.
        sticky_cols = [r[1] for r in conn.execute("PRAGMA table_info(sticky_notes)").fetchall()]
        if "sort_order" not in sticky_cols:
            conn.execute("ALTER TABLE sticky_notes ADD COLUMN sort_order INTEGER NOT NULL DEFAULT 0")
            conn.execute("""
                UPDATE sticky_notes SET sort_order = (
                    SELECT COUNT(*) FROM sticky_notes s2
                    WHERE s2.created_at > sticky_notes.created_at
                       OR (s2.created_at = sticky_notes.created_at AND s2.id > sticky_notes.id)
                )
            """)

        # Note boxes: titled containers on the home page that notes can be moved
        # into. A sticky note with box_id NULL sits on the Sticky Notes wall; one
        # with a box_id lives in that box. Sticky notes also gain a title.
        conn.execute("""
            CREATE TABLE IF NOT EXISTS note_boxes (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                title TEXT NOT NULL,
                sort_order INTEGER NOT NULL DEFAULT 0,
                created_at INTEGER NOT NULL,
                updated_at INTEGER NOT NULL
            )
        """)
        if "title" not in sticky_cols:
            conn.execute("ALTER TABLE sticky_notes ADD COLUMN title TEXT NOT NULL DEFAULT ''")
        if "box_id" not in sticky_cols:
            conn.execute("ALTER TABLE sticky_notes ADD COLUMN box_id INTEGER")
        # Optional color per box (NULL = the default dashboard look).
        box_cols = [r[1] for r in conn.execute("PRAGMA table_info(note_boxes)").fetchall()]
        if "color" not in box_cols:
            conn.execute("ALTER TABLE note_boxes ADD COLUMN color TEXT")

        # Work log: freeform-category output tracking (e.g. "Invoice", "Statement")
        # so time-by-day/week/month volume can be charted. `category` is stored
        # exactly as typed; matching across entries is done case-insensitively
        # at query time so "Invoice" and "invoice" count as the same series.
        conn.execute("""
            CREATE TABLE IF NOT EXISTS work_log (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                date TEXT NOT NULL,
                category TEXT NOT NULL,
                count INTEGER NOT NULL DEFAULT 1,
                note TEXT NOT NULL DEFAULT '',
                created_at INTEGER NOT NULL,
                updated_at INTEGER NOT NULL
            )
        """)
        conn.execute("CREATE INDEX IF NOT EXISTS idx_work_log_date ON work_log(date)")

        # Keywords that, when found in an Outlook message subject, make the
        # tracker auto-add an Escalation note. Editable from the Escalations
        # tab; the defaults are only seeded when the table is first created,
        # so a default the user deletes never comes back.
        kw_existed = conn.execute(
            "SELECT name FROM sqlite_master WHERE type='table' AND name='escalation_keywords'"
        ).fetchone()
        conn.execute("""
            CREATE TABLE IF NOT EXISTS escalation_keywords (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                keyword TEXT NOT NULL UNIQUE COLLATE NOCASE,
                created_at INTEGER NOT NULL
            )
        """)
        if not kw_existed:
            seeded_at = int(time.time())
            conn.executemany(
                "INSERT OR IGNORE INTO escalation_keywords (keyword, created_at) VALUES (?,?)",
                [(k, seeded_at) for k in DEFAULT_ESCALATION_KEYWORDS],
            )
        conn.execute("""
            CREATE TABLE IF NOT EXISTS app_settings (
                key TEXT PRIMARY KEY,
                value TEXT NOT NULL
            )
        """)

        conn.commit()
        return conn
    except Exception:
        # Never leak a half-opened connection — on Windows a lingering file
        # handle here would make every subsequent restore attempt fail with
        # "file in use", compounding the original problem.
        conn.close()
        raise


DEFAULT_ESCALATION_KEYWORDS = [
    "Credit hold", "Shipment hold", "Delivery suspension", "Order hold",
    "Account block", "Credit limit restriction", "Collection agency involvement",
    "Legal action", "Material breach", "Court", "Lawyer to collection",
    "Lawyer to collaction",
]


def get_app_setting(conn, key: str, default: str = "") -> str:
    row = conn.execute("SELECT value FROM app_settings WHERE key=?", (key,)).fetchone()
    return row[0] if row else default


def set_app_setting(conn, key: str, value: str):
    conn.execute(
        "INSERT INTO app_settings (key, value) VALUES (?,?) "
        "ON CONFLICT(key) DO UPDATE SET value=excluded.value",
        (key, value),
    )
    conn.commit()


# ── Escalation auto-capture: an Outlook message window whose subject ──────
# contains a keyword becomes an Escalation note, so it needn't be retyped. ──

_OUTLOOK_SUBJECT_RE = re.compile(r"^(.*?)\s+-\s+Message \((?:HTML|Plain Text|Rich Text)\)\s*$", re.IGNORECASE)
_SUBJECT_PREFIX_RE = re.compile(r"^\s*(?:re|fw|fwd)\s*:\s*", re.IGNORECASE)


_NEW_OUTLOOK_NON_SUBJECT_TITLES = {"new mail", "outlook", "untitled", "(no title)", "opening"}


def outlook_message_subject(process, title):
    """Subject of an open Outlook message window (compose or read), else None.

    Classic Outlook (OUTLOOK.EXE) titles a message window "<subject> - Message
    (HTML)". The new Outlook (olk.exe) titles it with just the subject, while
    its main window is "<Folder> - <account> - Outlook" — so anything else
    that isn't a known placeholder is treated as a subject."""
    proc = (process or "").lower()
    if proc == "outlook.exe":
        m = _OUTLOOK_SUBJECT_RE.match(title or "")
        if not m:
            return None
        subject = " ".join(m.group(1).split())
        return None if not subject or subject.lower() == "untitled" else subject
    if proc == "olk.exe":
        subject = " ".join((title or "").split())
        low = subject.lower()
        if (not subject or low in _NEW_OUTLOOK_NON_SUBJECT_TITLES or low.startswith("about:")
                or low.endswith(" - outlook") or low.endswith("reminder(s)")):
            return None
        return subject
    return None


def normalize_subject(subject: str) -> str:
    """Case/space-insensitive subject with RE:/FW: prefixes removed, so a
    whole reply chain counts as one escalation."""
    s = subject
    while True:
        stripped = _SUBJECT_PREFIX_RE.sub("", s)
        if stripped == s:
            break
        s = stripped
    return " ".join(s.split()).casefold()


def match_escalation_keyword(subject: str, keywords):
    # Whole-word match so "Court" doesn't fire on "Courtesy".
    for kw in keywords:
        if re.search(r"(?<!\w)" + re.escape(kw) + r"(?!\w)", subject, re.IGNORECASE):
            return kw
    return None


_UIA = {"core": None, "iua": None}


def _uia():
    if _UIA["iua"] is None:
        import comtypes
        import comtypes.client
        comtypes.CoInitialize()
        core = comtypes.client.GetModule("UIAutomationCore.dll")
        _UIA["iua"] = comtypes.client.CreateObject(
            "{ff48dba4-60ef-4201-aa87-54103eef594e}", interface=core.IUIAutomation)
        _UIA["core"] = core
    return _UIA["core"], _UIA["iua"]


def read_inline_compose_subject(hwnd=None):
    """(subject or None, status) for the Subject box inside a window — used
    for the new Outlook, which composes inside its main window and so never
    puts the subject in the title. Needs the optional comtypes package; status
    is "ok", "no-field", "no-window" or "error: ..."."""
    try:
        import ctypes
        core, iua = _uia()
        if hwnd is None:
            hwnd = ctypes.windll.user32.GetForegroundWindow()
        if not hwnd:
            return None, "no-window"
        condition = iua.CreateAndCondition(
            iua.CreatePropertyCondition(core.UIA_ControlTypePropertyId, core.UIA_EditControlTypeId),
            iua.CreatePropertyConditionEx(
                core.UIA_NamePropertyId, "subject",
                core.PropertyConditionFlags_MatchSubstring | core.PropertyConditionFlags_IgnoreCase),
        )
        field = iua.ElementFromHandle(hwnd).FindFirst(core.TreeScope_Descendants, condition)
        if not field:
            return None, "no-field"
        value = field.GetCurrentPattern(core.UIA_ValuePatternId).QueryInterface(
            core.IUIAutomationValuePattern).CurrentValue
        return (" ".join((value or "").split()) or None), "ok"
    except Exception as e:
        return None, f"error: {type(e).__name__}: {e}"


class EscalationCapture:
    STABLE_SAMPLES = 2        # subject must hold for this many consecutive samples (~10s) — skips mid-typing states
    EXTEND_WINDOW_SEC = 600   # a longer subject that starts from the one just captured updates it instead of adding another
    INLINE_PROBE_INTERVAL_SEC = 8   # looking inside the new Outlook's window is slow, so not every sample

    def __init__(self):
        self._candidate = None
        self._count = 0
        self._handled = set()
        self._last = None     # (row id, normalized subject, ts)
        self._last_probe = 0.0
        self._inline_status = None

    def _inline_subject(self, conn, process, title):
        """The new Outlook can compose inside its main window (title "<Folder>
        - <account> - Outlook"), so the subject has to be read from the window."""
        low = (title or "").lower()
        if (process or "").lower() != "olk.exe" or not (low == "outlook" or low.endswith(" - outlook")):
            return None
        if get_app_setting(conn, "escalation_autocapture", "1") != "1":
            return None
        now = time.time()
        if now - self._last_probe < self.INLINE_PROBE_INTERVAL_SEC:
            return None
        self._last_probe = now
        subject, status = read_inline_compose_subject()
        if status != self._inline_status and (status == "ok" or status.startswith("error")):
            log_event(f"Escalation capture, new Outlook inline compose: {status}")
        self._inline_status = status
        return subject

    def observe(self, conn, process, title):
        subject = outlook_message_subject(process, title)
        if subject is None:
            subject = self._inline_subject(conn, process, title)
        if subject is None:
            return
        if get_app_setting(conn, "escalation_autocapture", "1") != "1":
            return
        norm = normalize_subject(subject)
        if norm in self._handled:
            return
        keywords = [r[0] for r in conn.execute("SELECT keyword FROM escalation_keywords")]
        kw = match_escalation_keyword(subject, keywords)
        if kw is None:
            self._candidate, self._count = None, 0
            return
        if norm == self._candidate:
            self._count += 1
        else:
            self._candidate, self._count = norm, 1
        if self._count < self.STABLE_SAMPLES:
            return

        for (existing,) in conn.execute("SELECT title FROM escalations"):
            if normalize_subject(existing) == norm:
                self._handled.add(norm)
                return

        now = int(time.time())
        note = f"Auto-captured from an Outlook email (matched keyword: {kw})."
        row_id = None
        if self._last and now - self._last[2] <= self.EXTEND_WINDOW_SEC and self._last[1] in norm:
            cur = conn.execute(
                "UPDATE escalations SET title=?, note=?, updated_at=? WHERE id=?",
                (subject, note, now, self._last[0]),
            )
            if cur.rowcount:
                row_id = self._last[0]
        if row_id is None:
            cur = conn.execute(
                "INSERT INTO escalations (title, note, severity, link, resolved, created_at, updated_at) "
                "VALUES (?,?,?,?,0,?,?)",
                (subject, note, "high", "", now, now),
            )
            row_id = cur.lastrowid
        conn.commit()
        self._handled.add(norm)
        self._last = (row_id, norm, now)


def day_bounds(day: date):
    start = datetime.combine(day, dtime.min)
    end = start + timedelta(days=1)
    return int(start.timestamp()), int(end.timestamp())


# ── Reliability: event log, integrity checks, backups ──────────────────────
#
# These exist so a "why is there a gap / where did my data go" question can
# actually be answered later, and so a corrupted or deleted database doesn't
# mean losing everything — at most since the last backup.

def log_event(msg: str):
    """Appends to a plain text log that survives even if the database itself
    is corrupted or deleted — the one thing this app writes that isn't SQLite."""
    try:
        with open(EVENT_LOG_PATH, "a", encoding="utf-8") as f:
            f.write(f"{datetime.now().isoformat(timespec='seconds')}  {msg}\n")
    except Exception:
        pass


def check_integrity(conn: sqlite3.Connection) -> bool:
    try:
        row = conn.execute("PRAGMA integrity_check").fetchone()
        return bool(row) and row[0] == "ok"
    except Exception:
        return False


def backup_now(conn: sqlite3.Connection = None) -> str:
    """Online, crash-safe backup of the live database via SQLite's own
    backup API (never just copies the file, which could catch it mid-write)."""
    os.makedirs(BACKUP_DIR, exist_ok=True)
    dest_path = os.path.join(BACKUP_DIR, f"activity-{datetime.now().strftime('%Y%m%d-%H%M%S')}.db")
    own_conn = conn is None
    src_conn = conn or get_conn()
    try:
        dest_conn = sqlite3.connect(dest_path)
        try:
            src_conn.backup(dest_conn)
        finally:
            dest_conn.close()
    finally:
        if own_conn:
            src_conn.close()
    _prune_old_backups()
    return dest_path


def _prune_old_backups():
    if not os.path.isdir(BACKUP_DIR):
        return
    files = sorted(
        (f for f in os.listdir(BACKUP_DIR) if f.startswith("activity-") and f.endswith(".db")),
        reverse=True,
    )
    for stale in files[BACKUP_KEEP_COUNT:]:
        try:
            os.remove(os.path.join(BACKUP_DIR, stale))
        except Exception:
            pass


def list_backups() -> list:
    if not os.path.isdir(BACKUP_DIR):
        return []
    files = sorted(
        (f for f in os.listdir(BACKUP_DIR) if f.startswith("activity-") and f.endswith(".db")),
        reverse=True,
    )
    return [os.path.join(BACKUP_DIR, f) for f in files]


def restore_from_backup(backup_path: str):
    """Sets aside whatever is currently at DB_PATH (for forensics — never
    silently discarded) and restores the given backup in its place."""
    if os.path.exists(DB_PATH):
        quarantine = DB_PATH + f".before-restore-{datetime.now().strftime('%Y%m%d-%H%M%S')}"
        shutil.move(DB_PATH, quarantine)
        for suffix in ("-wal", "-shm"):
            side = DB_PATH + suffix
            if os.path.exists(side):
                os.remove(side)
    shutil.copy2(backup_path, DB_PATH)


def quarantine_unusable_database():
    """Last resort when the live database can't even be opened and every
    restore candidate also failed: set the broken file aside (never delete)
    so the app can start fresh instead of crashing, while preserving it for
    forensics."""
    if os.path.exists(DB_PATH):
        dest = DB_PATH + f".unusable-{datetime.now().strftime('%Y%m%d-%H%M%S')}"
        try:
            shutil.move(DB_PATH, dest)
        except Exception:
            pass
    for suffix in ("-wal", "-shm"):
        side = DB_PATH + suffix
        if os.path.exists(side):
            try:
                os.remove(side)
            except Exception:
                pass


def restore_candidates() -> list:
    """Best-first list of things to restore from: the live mirror (freshest —
    updated roughly every minute) ahead of the periodic timestamped snapshots
    (up to several hours older)."""
    candidates = []
    if os.path.exists(LIVE_MIRROR_PATH):
        candidates.append(LIVE_MIRROR_PATH)
    candidates.extend(list_backups())
    return candidates


def backup_live_mirror(conn: sqlite3.Connection = None):
    """Refreshes the single rolling near-current mirror — cheap enough to run
    roughly every minute without meaningfully wearing the disk, unlike the
    timestamped snapshots which are spaced hours apart."""
    os.makedirs(BACKUP_DIR, exist_ok=True)
    # Always start the mirror fresh rather than backing up into whatever's
    # already there — it's fully derived from the live DB every time, so
    # there's nothing worth preserving, and a mirror left corrupt by a prior
    # crash would otherwise make every future backup() call fail too.
    for path in (LIVE_MIRROR_PATH, LIVE_MIRROR_PATH + "-wal", LIVE_MIRROR_PATH + "-shm"):
        if os.path.exists(path):
            os.remove(path)
    own_conn = conn is None
    src_conn = conn or get_conn()
    try:
        dest_conn = sqlite3.connect(LIVE_MIRROR_PATH)
        try:
            src_conn.backup(dest_conn)
        finally:
            dest_conn.close()
    finally:
        if own_conn:
            src_conn.close()


def mirror_matches(conn: sqlite3.Connection = None) -> bool:
    """Fast consistency check: do the live database and the live mirror agree
    on how many rows each data table has? Used right before the app closes,
    to decide whether the mirror needs one last sync first."""
    if not os.path.exists(LIVE_MIRROR_PATH):
        return False
    own_conn = conn is None
    live_conn = conn or get_conn()
    try:
        mirror_conn = sqlite3.connect(LIVE_MIRROR_PATH)
        try:
            for table in ("samples", "notes", "reminders"):
                live_count = live_conn.execute(f"SELECT count(*) FROM {table}").fetchone()[0]
                mirror_count = mirror_conn.execute(f"SELECT count(*) FROM {table}").fetchone()[0]
                if live_count != mirror_count:
                    return False
            return True
        finally:
            mirror_conn.close()
    except Exception:
        return False
    finally:
        if own_conn:
            live_conn.close()


# ══════════════════════════════════════════════════════════════════════════
# Activity aggregation — load raw samples, merge into blocks, compute stats
# ══════════════════════════════════════════════════════════════════════════

def load_samples(conn, day: date):
    start_ts, end_ts = day_bounds(day)
    rows = conn.execute(
        "SELECT ts, process, title, idle FROM samples WHERE ts >= ? AND ts < ? ORDER BY ts",
        (start_ts, end_ts),
    ).fetchall()
    return rows


def build_blocks(rows):
    """Merge consecutive same (process, title, idle) samples into blocks."""
    if not rows:
        return []
    blocks = []
    cur = None
    n = len(rows)
    for i in range(n):
        ts, process, title, idle = rows[i]
        dt = (rows[i + 1][0] - ts) if i + 1 < n else POLL_INTERVAL_SEC
        dt = min(dt, GAP_CAP_SEC)
        key = (process, title, bool(idle))
        if cur and cur["key"] == key:
            cur["end"] += dt
            cur["duration"] += dt
        else:
            if cur:
                blocks.append(cur)
            cur = {"key": key, "process": process, "title": title,
                   "idle": bool(idle), "start": ts, "end": ts + dt, "duration": dt}
    if cur:
        blocks.append(cur)
    return blocks


def compute_stats(blocks):
    active_blocks = [b for b in blocks if not b["idle"]]
    total_active = sum(b["duration"] for b in active_blocks)
    total_idle = sum(b["duration"] for b in blocks if b["idle"])

    by_app = defaultdict(int)
    for b in active_blocks:
        by_app[friendly_app_name(b["process"])] += b["duration"]
    top_apps = sorted(by_app.items(), key=lambda kv: -kv[1])

    by_title = defaultdict(int)
    for b in active_blocks:
        by_title[(friendly_app_name(b["process"]), b["title"])] += b["duration"]
    top_titles = sorted(by_title.items(), key=lambda kv: -kv[1])[:40]

    longest = max(active_blocks, key=lambda b: b["duration"], default=None)

    return {
        "total_active": total_active,
        "total_idle": total_idle,
        "top_apps": top_apps,
        "top_titles": top_titles,
        "longest": longest,
        "active_blocks": active_blocks,
    }


def fmt_dur(seconds: int) -> str:
    seconds = int(seconds)
    h, rem = divmod(seconds, 3600)
    m, s = divmod(rem, 60)
    if h:
        return f"{h}h {m:02d}m"
    if m:
        return f"{m}m {s:02d}s"
    return f"{s}s"


# ══════════════════════════════════════════════════════════════════════════
# Dashboard — calendar, search, notes, PDF export, served locally
# ══════════════════════════════════════════════════════════════════════════

DEFAULT_PORT = 8787


def month_activity(conn, year: int, month: int) -> dict:
    """Approximate active seconds per day in a given month (for the calendar heat)."""
    first = date(year, month, 1)
    last_day = calendar.monthrange(year, month)[1]
    last = date(year, month, last_day)
    rows = conn.execute(
        """
        SELECT date(ts, 'unixepoch', 'localtime') AS d,
               SUM(CASE WHEN idle = 0 THEN 1 ELSE 0 END) AS active_samples
        FROM samples
        WHERE date(ts, 'unixepoch', 'localtime') BETWEEN ? AND ?
        GROUP BY d
        """,
        (first.isoformat(), last.isoformat()),
    ).fetchall()
    return {d: active_samples * POLL_INTERVAL_SEC for d, active_samples in rows}


def _build_fts_query(text: str):
    """A single quoted phrase (trailing `*` makes the last word a prefix
    match) so multi-word queries require the words consecutive and in
    order — plain space-separated FTS5 terms are an implicit AND that
    matches the words anywhere in any order, which floods results with
    loose, unrelated hits."""
    q = text.strip()
    if not q:
        return None
    return f'"{q.replace(chr(34), chr(34)*2)}"*'


def search_activity(conn, query_text: str, limit: int = 5000):
    """Every day's matching window titles, one row per (day, app, title), so
    the dashboard can list them grouped by date and application. Aggregated
    in SQL — a raw-sample LIMIT would silently drop older days."""
    fts_q = _build_fts_query(query_text.strip())
    if not fts_q:
        return []
    rows = conn.execute(
        """
        SELECT date(s.ts, 'unixepoch', 'localtime') AS d, s.process, s.title,
               SUM(CASE WHEN s.idle = 0 THEN 1 ELSE 0 END), GROUP_CONCAT(s.ts)
        FROM samples_fts f JOIN samples s ON s.id = f.rowid
        WHERE samples_fts MATCH ?
        GROUP BY d, s.process, s.title
        ORDER BY d DESC
        LIMIT ?
        """,
        (fts_q, limit),
    ).fetchall()
    out = []
    for d, process, title, active_samples, ts_list in rows:
        app = friendly_app_name(process)
        out.append({"date": d, "app": app, "title": title, "color": color_for(app),
                    "duration": active_samples * POLL_INTERVAL_SEC,
                    "visits": _visit_windows([int(t) for t in ts_list.split(",")])})
    return out


SEARCH_SESSION_GAP_SEC = 300   # samples further apart than this are separate visits


def _visit_windows(timestamps):
    """[start, end] epoch pairs — one per separate visit (a gap of more than
    SEARCH_SESSION_GAP_SEC starts a new one), so the dashboard can show when
    each happened."""
    timestamps = sorted(timestamps)
    windows = []
    start = prev = timestamps[0]
    for t in timestamps[1:]:
        if t - prev > SEARCH_SESSION_GAP_SEC:
            windows.append([start, prev])
            start = t
        prev = t
    windows.append([start, prev])
    return windows


def get_notes_for_day(conn, day: date) -> dict:
    rows = conn.execute(
        "SELECT app, title, note FROM notes WHERE date=?", (day.isoformat(),)
    ).fetchall()
    return {(app, title): note for app, title, note in rows}


def save_note(conn, day: date, app: str, title: str, note: str):
    note = note.strip()
    if note:
        conn.execute(
            "INSERT INTO notes (date, app, title, note, updated_at) VALUES (?,?,?,?,?) "
            "ON CONFLICT(date, app, title) DO UPDATE SET note=excluded.note, updated_at=excluded.updated_at",
            (day.isoformat(), app, title, note, int(time.time())),
        )
    else:
        # Empty note = remove the row rather than keep clutter around.
        conn.execute("DELETE FROM notes WHERE date=? AND app=? AND title=?", (day.isoformat(), app, title))
    conn.commit()


def search_activity_notes(conn, query_text: str, limit: int = 50) -> list:
    q = query_text.strip()
    if not q:
        return []
    like = f"%{q}%"
    rows = conn.execute(
        "SELECT date, app, title, note FROM notes WHERE note LIKE ? ORDER BY date DESC LIMIT ?",
        (like, limit),
    ).fetchall()
    return [{"date": d, "app": a, "title": t, "note": n} for d, a, t, n in rows]


# ── Reminders (day-attached or general notes, with an optional due alert) ──

REMINDER_IMPORTANCE = ("low", "medium", "high")
REMINDER_SCOPES = ("day", "week", "month")


def _reminder_window_start(remind_date: date, scope: str) -> date:
    if scope == "week":
        return remind_date - timedelta(days=remind_date.weekday())
    if scope == "month":
        return remind_date.replace(day=1)
    return remind_date


def _reminder_is_due(remind_date_str, remind_scope, dismissed: bool, today: date = None) -> bool:
    """Due from the start of its window onward, until dismissed — so a missed
    reminder keeps flagging as due rather than silently disappearing."""
    if dismissed or not remind_date_str or remind_scope not in REMINDER_SCOPES:
        return False
    today = today or date.today()
    window_start = _reminder_window_start(date.fromisoformat(remind_date_str), remind_scope)
    return today >= window_start


def list_reminders(conn) -> list:
    rows = conn.execute(
        "SELECT id, subject, text, day, importance, remind_date, remind_scope, dismissed, created_at "
        "FROM reminders ORDER BY created_at DESC"
    ).fetchall()
    out = []
    for id_, subject, text, day, importance, remind_date, remind_scope, dismissed, created_at in rows:
        out.append({
            "id": id_, "subject": subject, "text": text, "day": day, "importance": importance,
            "remind_date": remind_date, "remind_scope": remind_scope,
            "dismissed": bool(dismissed),
            "due": _reminder_is_due(remind_date, remind_scope, bool(dismissed)),
            "created_at": created_at,
        })
    return out


def _normalize_reminder_fields(text, day, importance, remind_date, remind_scope, subject):
    text = (text or "").strip()
    subject = (subject or "").strip()
    if not text and not subject:
        raise ValueError("note text is required")

    day = day or None
    if day:
        date.fromisoformat(day)  # validate format

    if importance not in REMINDER_IMPORTANCE:
        importance = "medium"

    remind_date = remind_date or None
    if remind_scope not in REMINDER_SCOPES:
        remind_scope = None
    if remind_date:
        date.fromisoformat(remind_date)  # validate format
    if not remind_date or not remind_scope:
        remind_date, remind_scope = None, None

    return subject, text, day, importance, remind_date, remind_scope


def create_reminder(conn, text: str, day, importance: str, remind_date, remind_scope, subject: str = "") -> int:
    subject, text, day, importance, remind_date, remind_scope = _normalize_reminder_fields(
        text, day, importance, remind_date, remind_scope, subject)

    now = int(time.time())
    cur = conn.execute(
        "INSERT INTO reminders (subject, text, day, importance, remind_date, remind_scope, dismissed, created_at, updated_at) "
        "VALUES (?,?,?,?,?,?,0,?,?)",
        (subject, text, day, importance, remind_date, remind_scope, now, now),
    )
    conn.commit()
    return cur.lastrowid


def update_reminder(conn, reminder_id: int, text: str, day, importance: str, remind_date, remind_scope, subject: str = ""):
    subject, text, day, importance, remind_date, remind_scope = _normalize_reminder_fields(
        text, day, importance, remind_date, remind_scope, subject)

    conn.execute(
        "UPDATE reminders SET subject=?, text=?, day=?, importance=?, remind_date=?, remind_scope=?, updated_at=? "
        "WHERE id=?",
        (subject, text, day, importance, remind_date, remind_scope, int(time.time()), reminder_id),
    )
    conn.commit()


def set_reminder_dismissed(conn, reminder_id: int, dismissed: bool):
    conn.execute(
        "UPDATE reminders SET dismissed=?, updated_at=? WHERE id=?",
        (int(dismissed), int(time.time()), reminder_id),
    )
    conn.commit()


def delete_reminder(conn, reminder_id: int):
    conn.execute("DELETE FROM reminders WHERE id=?", (reminder_id,))
    conn.commit()


def search_reminders(conn, query_text: str, limit: int = 50) -> list:
    q = query_text.strip()
    if not q:
        return []
    like = f"%{q}%"
    rows = conn.execute(
        "SELECT id, subject, text, day, importance, remind_date, remind_scope, dismissed "
        "FROM reminders WHERE subject LIKE ? OR text LIKE ? ORDER BY created_at DESC LIMIT ?",
        (like, like, limit),
    ).fetchall()
    out = []
    for id_, subject, text, day, importance, remind_date, remind_scope, dismissed in rows:
        out.append({
            "id": id_, "subject": subject, "text": text, "day": day, "importance": importance,
            "dismissed": bool(dismissed),
            "due": _reminder_is_due(remind_date, remind_scope, bool(dismissed)),
        })
    return out


# ── Critical statements (curated pointer list to invoices/statements, so ──
# they don't need to be re-found elsewhere every time). `link` is stored as
# plain text — a path or URL — never a copy of the underlying file.

CRITICAL_SEVERITIES = ("low", "medium", "high")
_SEVERITY_RANK = {"high": 0, "medium": 1, "low": 2}


def list_critical_items(conn, include_resolved: bool = False) -> list:
    where = "" if include_resolved else "WHERE resolved = 0"
    rows = conn.execute(
        f"SELECT id, title, note, severity, link, resolved, created_at, updated_at "
        f"FROM critical_items {where} ORDER BY created_at DESC"
    ).fetchall()
    out = [{
        "id": id_, "title": title, "note": note, "severity": severity, "link": link,
        "resolved": bool(resolved), "created_at": created_at, "updated_at": updated_at,
    } for id_, title, note, severity, link, resolved, created_at, updated_at in rows]
    out.sort(key=lambda r: (_SEVERITY_RANK.get(r["severity"], 1), -r["created_at"]))
    return out


def _normalize_critical_fields(title, note, severity, link):
    title = (title or "").strip()
    if not title:
        raise ValueError("title is required")
    note = (note or "").strip()
    link = (link or "").strip()
    if severity not in CRITICAL_SEVERITIES:
        severity = "medium"
    return title, note, severity, link


def create_critical_item(conn, title: str, note: str, severity: str, link: str) -> int:
    title, note, severity, link = _normalize_critical_fields(title, note, severity, link)
    now = int(time.time())
    cur = conn.execute(
        "INSERT INTO critical_items (title, note, severity, link, resolved, created_at, updated_at) "
        "VALUES (?,?,?,?,0,?,?)",
        (title, note, severity, link, now, now),
    )
    conn.commit()
    return cur.lastrowid


def update_critical_item(conn, item_id: int, title: str, note: str, severity: str, link: str):
    title, note, severity, link = _normalize_critical_fields(title, note, severity, link)
    conn.execute(
        "UPDATE critical_items SET title=?, note=?, severity=?, link=?, updated_at=? WHERE id=?",
        (title, note, severity, link, int(time.time()), item_id),
    )
    conn.commit()


def set_critical_item_resolved(conn, item_id: int, resolved: bool):
    conn.execute(
        "UPDATE critical_items SET resolved=?, updated_at=? WHERE id=?",
        (int(resolved), int(time.time()), item_id),
    )
    conn.commit()


def delete_critical_item(conn, item_id: int):
    conn.execute("DELETE FROM critical_items WHERE id=?", (item_id,))
    conn.commit()


def search_critical_items(conn, query_text: str, limit: int = 50) -> list:
    q = query_text.strip()
    if not q:
        return []
    like = f"%{q}%"
    rows = conn.execute(
        "SELECT id, title, note, severity, link, resolved FROM critical_items "
        "WHERE title LIKE ? OR note LIKE ? OR link LIKE ? ORDER BY created_at DESC LIMIT ?",
        (like, like, like, limit),
    ).fetchall()
    return [{"id": i, "title": t, "note": n, "severity": s, "link": l, "resolved": bool(r)}
            for i, t, n, s, l, r in rows]


# ── Escalations (same shape as critical statements, separate bucket for ──
# items escalated to someone else) ──────────────────────────────────────

def list_escalations(conn, include_resolved: bool = False) -> list:
    where = "" if include_resolved else "WHERE resolved = 0"
    rows = conn.execute(
        f"SELECT id, title, note, severity, link, resolved, created_at, updated_at "
        f"FROM escalations {where} ORDER BY created_at DESC"
    ).fetchall()
    out = [{
        "id": id_, "title": title, "note": note, "severity": severity, "link": link,
        "resolved": bool(resolved), "created_at": created_at, "updated_at": updated_at,
    } for id_, title, note, severity, link, resolved, created_at, updated_at in rows]
    out.sort(key=lambda r: (_SEVERITY_RANK.get(r["severity"], 1), -r["created_at"]))
    return out


def create_escalation(conn, title: str, note: str, severity: str, link: str) -> int:
    title, note, severity, link = _normalize_critical_fields(title, note, severity, link)
    now = int(time.time())
    cur = conn.execute(
        "INSERT INTO escalations (title, note, severity, link, resolved, created_at, updated_at) "
        "VALUES (?,?,?,?,0,?,?)",
        (title, note, severity, link, now, now),
    )
    conn.commit()
    return cur.lastrowid


def update_escalation(conn, item_id: int, title: str, note: str, severity: str, link: str):
    title, note, severity, link = _normalize_critical_fields(title, note, severity, link)
    conn.execute(
        "UPDATE escalations SET title=?, note=?, severity=?, link=?, updated_at=? WHERE id=?",
        (title, note, severity, link, int(time.time()), item_id),
    )
    conn.commit()


def set_escalation_resolved(conn, item_id: int, resolved: bool):
    conn.execute(
        "UPDATE escalations SET resolved=?, updated_at=? WHERE id=?",
        (int(resolved), int(time.time()), item_id),
    )
    conn.commit()


def delete_escalation(conn, item_id: int):
    conn.execute("DELETE FROM escalations WHERE id=?", (item_id,))
    conn.commit()


def list_escalation_keywords(conn) -> list:
    rows = conn.execute(
        "SELECT id, keyword FROM escalation_keywords ORDER BY keyword COLLATE NOCASE"
    ).fetchall()
    return [{"id": id_, "keyword": kw} for id_, kw in rows]


def add_escalation_keyword(conn, keyword: str):
    kw = " ".join((keyword or "").split()).strip(" .,;:")
    if not kw:
        raise ValueError("keyword is required")
    conn.execute(
        "INSERT OR IGNORE INTO escalation_keywords (keyword, created_at) VALUES (?,?)",
        (kw, int(time.time())),
    )
    conn.commit()


def delete_escalation_keyword(conn, keyword_id: int):
    conn.execute("DELETE FROM escalation_keywords WHERE id=?", (keyword_id,))
    conn.commit()


def search_escalations(conn, query_text: str, limit: int = 50) -> list:
    q = query_text.strip()
    if not q:
        return []
    like = f"%{q}%"
    rows = conn.execute(
        "SELECT id, title, note, severity, link, resolved FROM escalations "
        "WHERE title LIKE ? OR note LIKE ? OR link LIKE ? ORDER BY created_at DESC LIMIT ?",
        (like, like, like, limit),
    ).fetchall()
    return [{"id": i, "title": t, "note": n, "severity": s, "link": l, "resolved": bool(r)}
            for i, t, n, s, l, r in rows]


# ── Sticky notes (separate from reminders — freeform text on a colored ──
# card, optionally pinned to one day) ───────────────────────────────────

_KEEP = object()   # "leave this column as it is" for partial updates


def list_sticky_notes(conn) -> list:
    rows = conn.execute(
        "SELECT id, title, text, day, color, box_id, created_at, updated_at FROM sticky_notes "
        "ORDER BY sort_order ASC, created_at DESC"
    ).fetchall()
    return [{
        "id": id_, "title": title, "text": text, "day": day, "color": color, "box_id": box_id,
        "created_at": created_at, "updated_at": updated_at,
    } for id_, title, text, day, color, box_id, created_at, updated_at in rows]


def _normalize_sticky_fields(text, day, color):
    text = (text or "").strip()
    if not text:
        raise ValueError("note text is required")
    day = day or None
    if day:
        date.fromisoformat(day)  # validate format
    color = (color or "").strip()
    if not re.fullmatch(r"#[0-9a-fA-F]{6}", color or ""):
        color = "#e3b341"
    return text, day, color


def _clean_note_title(title) -> str:
    return (title or "").strip()[:200]


def _check_box_id(conn, box_id):
    """None/'' = not in a box; otherwise the id of a box that exists."""
    if box_id in (None, ""):
        return None
    box_id = int(box_id)
    if not conn.execute("SELECT 1 FROM note_boxes WHERE id=?", (box_id,)).fetchone():
        raise ValueError("box not found")
    return box_id


def create_sticky_note(conn, text: str, day, color: str, title: str = "", box_id=None) -> int:
    text, day, color = _normalize_sticky_fields(text, day, color)
    title = _clean_note_title(title)
    box_id = _check_box_id(conn, box_id)
    now = int(time.time())
    # New notes go to the front of the wall (lowest sort_order sorts first).
    min_order = conn.execute("SELECT MIN(sort_order) FROM sticky_notes").fetchone()[0]
    next_order = (min_order - 1) if min_order is not None else 0
    cur = conn.execute(
        "INSERT INTO sticky_notes (title, text, day, color, box_id, sort_order, created_at, updated_at) "
        "VALUES (?,?,?,?,?,?,?,?)",
        (title, text, day, color, box_id, next_order, now, now),
    )
    conn.commit()
    return cur.lastrowid


def update_sticky_note(conn, note_id: int, text: str, day, color: str, title=_KEEP, box_id=_KEEP):
    text, day, color = _normalize_sticky_fields(text, day, color)
    sets, params = "text=?, day=?, color=?, updated_at=?", [text, day, color, int(time.time())]
    if title is not _KEEP:
        sets += ", title=?"
        params.append(_clean_note_title(title))
    if box_id is not _KEEP:
        sets += ", box_id=?"
        params.append(_check_box_id(conn, box_id))
    params.append(note_id)
    conn.execute(f"UPDATE sticky_notes SET {sets} WHERE id=?", params)
    conn.commit()


def move_sticky_note(conn, note_id: int, box_id):
    box_id = _check_box_id(conn, box_id)
    conn.execute(
        "UPDATE sticky_notes SET box_id=?, updated_at=? WHERE id=?",
        (box_id, int(time.time()), note_id),
    )
    conn.commit()


def delete_sticky_note(conn, note_id: int):
    conn.execute("DELETE FROM sticky_notes WHERE id=?", (note_id,))
    conn.commit()


def reorder_sticky_notes(conn, id_order: list):
    """Persists a manual drag-and-drop order — sort_order becomes each note's
    position (0-based) in the given id list."""
    conn.executemany(
        "UPDATE sticky_notes SET sort_order=? WHERE id=?",
        [(i, note_id) for i, note_id in enumerate(id_order)],
    )
    conn.commit()


def search_sticky_notes(conn, query_text: str, limit: int = 50) -> list:
    q = query_text.strip()
    if not q:
        return []
    like = f"%{q}%"
    rows = conn.execute(
        "SELECT s.id, s.title, s.text, s.day, s.color, s.box_id, b.title "
        "FROM sticky_notes s LEFT JOIN note_boxes b ON b.id = s.box_id "
        "WHERE s.title LIKE ? OR s.text LIKE ? ORDER BY s.created_at DESC LIMIT ?",
        (like, like, limit),
    ).fetchall()
    return [{"id": i, "title": t, "text": x, "day": d, "color": c, "box_id": b, "box_title": bt}
            for i, t, x, d, c, b, bt in rows]


# ── Note boxes (titled containers for notes, shown on the home page) ───────

def list_note_boxes(conn) -> list:
    rows = conn.execute(
        "SELECT b.id, b.title, b.color, COUNT(s.id) FROM note_boxes b "
        "LEFT JOIN sticky_notes s ON s.box_id = b.id "
        "GROUP BY b.id ORDER BY b.sort_order ASC, b.id ASC"
    ).fetchall()
    return [{"id": id_, "title": title, "color": color, "count": count}
            for id_, title, color, count in rows]


def set_note_box_color(conn, box_id: int, color):
    """color is '#rrggbb', or empty/None to go back to the default look."""
    color = (color or "").strip() or None
    if color is not None and not re.fullmatch(r"#[0-9a-fA-F]{6}", color):
        raise ValueError("color must look like #rrggbb")
    conn.execute(
        "UPDATE note_boxes SET color=?, updated_at=? WHERE id=?",
        (color, int(time.time()), box_id),
    )
    conn.commit()


def _clean_box_title(title) -> str:
    title = " ".join((title or "").split())[:80]
    if not title:
        raise ValueError("box title is required")
    return title


def create_note_box(conn, title: str) -> int:
    title = _clean_box_title(title)
    now = int(time.time())
    top = conn.execute("SELECT MAX(sort_order) FROM note_boxes").fetchone()[0]
    cur = conn.execute(
        "INSERT INTO note_boxes (title, sort_order, created_at, updated_at) VALUES (?,?,?,?)",
        (title, (top + 1) if top is not None else 0, now, now),
    )
    conn.commit()
    return cur.lastrowid


def rename_note_box(conn, box_id: int, title: str):
    conn.execute(
        "UPDATE note_boxes SET title=?, updated_at=? WHERE id=?",
        (_clean_box_title(title), int(time.time()), box_id),
    )
    conn.commit()


def delete_note_box(conn, box_id: int):
    """Deleting a box never deletes its notes — they go back to the Sticky Notes wall."""
    conn.execute("UPDATE sticky_notes SET box_id=NULL WHERE box_id=?", (box_id,))
    conn.execute("DELETE FROM note_boxes WHERE id=?", (box_id,))
    conn.commit()


# ── Work log (freeform-category output tracking, charted by day/week/month) ─

def list_work_log_categories(conn) -> list:
    """Distinct category labels, most-used first — used both for the
    autocomplete list and to assign each category a stable chart color."""
    rows = conn.execute(
        "SELECT category, SUM(count) AS total FROM work_log "
        "GROUP BY category COLLATE NOCASE ORDER BY total DESC"
    ).fetchall()
    return [{"category": category, "total": total} for category, total in rows]


def list_work_log_entries(conn, start: str, end: str) -> list:
    rows = conn.execute(
        "SELECT id, date, category, count, note, created_at FROM work_log "
        "WHERE date BETWEEN ? AND ? ORDER BY date DESC, created_at DESC",
        (start, end),
    ).fetchall()
    return [{
        "id": id_, "date": date_, "category": category, "count": count,
        "note": note, "created_at": created_at,
    } for id_, date_, category, count, note, created_at in rows]


def _normalize_work_log_fields(date_str, category, count, note):
    date.fromisoformat(date_str)  # validate format
    category = (category or "").strip()
    if not category:
        raise ValueError("category is required")
    try:
        count = int(count)
    except (TypeError, ValueError):
        count = 1
    count = max(1, count)
    note = (note or "").strip()
    return date_str, category, count, note


def create_work_log_entry(conn, date_str: str, category: str, count, note: str) -> int:
    date_str, category, count, note = _normalize_work_log_fields(date_str, category, count, note)
    now = int(time.time())
    cur = conn.execute(
        "INSERT INTO work_log (date, category, count, note, created_at, updated_at) VALUES (?,?,?,?,?,?)",
        (date_str, category, count, note, now, now),
    )
    conn.commit()
    return cur.lastrowid


def update_work_log_entry(conn, entry_id: int, date_str: str, category: str, count, note: str):
    date_str, category, count, note = _normalize_work_log_fields(date_str, category, count, note)
    conn.execute(
        "UPDATE work_log SET date=?, category=?, count=?, note=?, updated_at=? WHERE id=?",
        (date_str, category, count, note, int(time.time()), entry_id),
    )
    conn.commit()


def delete_work_log_entry(conn, entry_id: int):
    conn.execute("DELETE FROM work_log WHERE id=?", (entry_id,))
    conn.commit()


def search_work_log(conn, query_text: str, limit: int = 50) -> list:
    q = query_text.strip()
    if not q:
        return []
    like = f"%{q}%"
    rows = conn.execute(
        "SELECT id, date, category, count, note FROM work_log "
        "WHERE category LIKE ? OR note LIKE ? ORDER BY date DESC LIMIT ?",
        (like, like, limit),
    ).fetchall()
    return [{"id": i, "date": d, "category": c, "count": n, "note": note} for i, d, c, n, note in rows]


# ── Check Statements: reconcile a vendor Statement against Basware and SAP ──
#
# Expects an uploaded .xlsx with three sheets — Statement, Basware, SAP — and
# matches rows across all three by invoice number, flagging amount/date
# mismatches, duplicates, and invoices missing from one or more sheets.
# Nothing here is persisted to disk; the last result just lives in memory
# for the running server (re-upload after a restart).

AMOUNT_TOLERANCE = 0.01
_LAST_RECONCILIATION = None


def _read_sheet_as_dicts(ws) -> list:
    rows_iter = ws.iter_rows(values_only=True)
    try:
        headers = next(rows_iter)
    except StopIteration:
        return []
    headers = [str(h).strip() if h is not None else f"col{i}" for i, h in enumerate(headers)]
    out = []
    for row in rows_iter:
        if all(v is None or v == "" for v in row):
            continue
        out.append({headers[i]: row[i] for i in range(min(len(headers), len(row)))})
    return out


def _parse_flexible_date(val):
    if val is None or val == "":
        return None
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    s = str(val).strip()
    for fmt in ("%m/%d/%Y", "%Y-%m-%d", "%d/%m/%Y", "%m-%d-%Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def _num(val):
    if val is None or val == "":
        return None
    if isinstance(val, (int, float)):
        return float(val)
    try:
        return float(str(val).replace(",", "").strip())
    except ValueError:
        return None


def _aging_bucket(days_overdue):
    """Threshold-style overdue label: which 30-day milestone has been
    passed, not a range — e.g. 35 days overdue reads as 'Over 30 Days',
    68 days as 'Over 60 Days', 20 days as 'Less 30 Days'."""
    if days_overdue is None or days_overdue < 1:
        return None
    if days_overdue < 30:
        return "Less 30 Days"
    if days_overdue < 60:
        return "Over 30 Days"
    if days_overdue < 90:
        return "Over 60 Days"
    if days_overdue < 120:
        return "Over 90 Days"
    return "Over 120 Days"


_RED_SYMBOL_HINTS = ("red", "🔴", "overdue", "late")
_ORANGE_SYMBOL_HINTS = ("orange", "yellow", "🟡", "🟠", "amber", "due soon")


def _symbol_signal(symbol):
    """Maps SAP's 'Net due date symbol' text to red/orange/None. SAP GUI's
    traffic-light icons frequently export as blank cells (no text, no fill,
    no font color) — when that happens this returns None and the caller
    falls back to a date-computed overdue bucket instead."""
    s = (symbol or "").strip().lower()
    if not s:
        return None
    if any(h in s for h in _RED_SYMBOL_HINTS):
        return "red"
    if any(h in s for h in _ORANGE_SYMBOL_HINTS):
        return "orange"
    return None


def _clean_invoice(val):
    """Invoice numbers are plain alphanumeric — strips stray leading/trailing
    punctuation (e.g. a trailing '-' typo'd into a vendor statement) so a
    typo doesn't masquerade as a missing invoice."""
    if val is None:
        return None
    s = re.sub(r"^[^A-Za-z0-9]+|[^A-Za-z0-9]+$", "", str(val).strip())
    return s or None


def _norm_key(val):
    s = _clean_invoice(val)
    return s.upper() if s else None


def _find_sheet(wb, *candidates):
    sheet_map = {name.strip().lower(): name for name in wb.sheetnames}
    for c in candidates:
        actual = sheet_map.get(c.lower())
        if actual:
            return _read_sheet_as_dicts(wb[actual])
    return []


def reconcile_statements_workbook(file_bytes: bytes) -> dict:
    if not _OPENPYXL_AVAILABLE:
        raise RuntimeError("openpyxl is not installed — run: pip install openpyxl")

    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=True)
    stmt_raw = _find_sheet(wb, "Statement")
    bw_raw = _find_sheet(wb, "Basware")
    sap_raw = _find_sheet(wb, "SAP")
    if not stmt_raw and not bw_raw and not sap_raw:
        raise ValueError('Workbook needs "Statement", "Basware", and "SAP" sheets')

    stmt_by_key, bw_by_key, sap_by_key = defaultdict(list), defaultdict(list), defaultdict(list)

    for r in stmt_raw:
        key = _norm_key(r.get("Invoice Number"))
        if not key:
            continue
        stmt_by_key[key].append({
            "raw_inv": _clean_invoice(r.get("Invoice Number")),
            "date": _parse_flexible_date(r.get("Invoice Date")),
            "outstanding": _num(r.get("Outstanding")),
        })

    for r in bw_raw:
        key = _norm_key(r.get("Invoice Number"))
        if not key:
            continue
        bw_by_key[key].append({
            "raw_inv": _clean_invoice(r.get("Invoice Number")),
            "date": _parse_flexible_date(r.get("Invoice Date")),
            "sub_status": (r.get("Sub-status") or "").strip(),
            "gross_total": _num(r.get("Header Gross Total")),
            "currency": (r.get("Currency code") or "").strip(),
            "supplier_raw": r.get("Supplier Code"),
            "org_raw": r.get("Organization Element Code"),
        })

    for r in sap_raw:
        key = _norm_key(r.get("Reference"))
        if not key:
            continue
        amt = _num(r.get("Amount in doc. curr."))
        sap_by_key[key].append({
            "raw_inv": _clean_invoice(r.get("Reference")),
            "date": _parse_flexible_date(r.get("Document Date")),
            # SAP stores payables as negative; negate to align with Statement/Basware's sign convention.
            "amount": (-amt) if amt is not None else None,
            "amount_raw": amt,
            "cleared_symbol": r.get("Cleared/open items symbol"),
            "doc_type": r.get("Document type"),
            "vendor_name": r.get("Name 1"),
            "company_code": r.get("Company Code"),
            "currency": r.get("Document currency"),
            "net_due_date": _parse_flexible_date(r.get("Net due date")),
            "net_due_symbol": (str(r.get("Net due date symbol")).strip() if r.get("Net due date symbol") else ""),
        })

    all_keys = set(stmt_by_key) | set(bw_by_key) | set(sap_by_key)
    rows = []

    for key in all_keys:
        s_list, b_list, p_list = stmt_by_key.get(key, []), bw_by_key.get(key, []), sap_by_key.get(key, [])
        in_s, in_b, in_p = bool(s_list), bool(b_list), bool(p_list)
        s = s_list[0] if s_list else None
        b = b_list[0] if b_list else None
        p = p_list[0] if p_list else None

        raw_inv = (s["raw_inv"] if s else None) or (b["raw_inv"] if b else None) or (p["raw_inv"] if p else key)

        vendor = "Unknown"
        if p and p.get("vendor_name"):
            vendor = p["vendor_name"]
        elif b and b.get("supplier_raw"):
            sup = str(b["supplier_raw"])
            vendor = sup.split(",", 1)[1].strip() if "," in sup else sup

        company_code = ""
        if p and p.get("company_code"):
            company_code = p["company_code"]
        elif b and b.get("org_raw"):
            org = str(b["org_raw"])
            company_code = org.split(",", 1)[0].strip() if "," in org else org

        currency = ""
        if b and b.get("currency"):
            currency = b["currency"]
        elif p and p.get("currency"):
            currency = p["currency"]

        stmt_amt = s["outstanding"] if s else None
        bw_amt = b["gross_total"] if b else None
        sap_amt = p["amount"] if p else None
        amounts = [a for a in (stmt_amt, bw_amt, sap_amt) if a is not None]
        spread = round(max(amounts) - min(amounts), 2) if len(amounts) >= 2 else 0
        amount_mismatch = spread > AMOUNT_TOLERANCE

        stmt_date = s["date"] if s else None
        bw_date = b["date"] if b else None
        sap_date = p["date"] if p else None
        dates = [d for d in (stmt_date, bw_date, sap_date) if d is not None]
        date_mismatch = len(set(dates)) > 1

        # Overdue check, driven by SAP's Net due date / Net due date symbol.
        # A "red" symbol gets a precise days-overdue figure bucketed into the
        # standard aging bands; "orange" just gets flagged as overdue. When
        # the symbol itself didn't export (common — SAP's traffic-light
        # icons often come through as blank cells), fall back to computing
        # the same bucket directly from the date so the check still means
        # something on files where the symbol is missing.
        overdue_days = overdue_bucket = overdue_note = None
        if p and p.get("net_due_date"):
            delta_days = (date.today() - p["net_due_date"]).days
            if delta_days > 0:
                overdue_days = delta_days
                overdue_bucket = _aging_bucket(delta_days)
            signal = _symbol_signal(p.get("net_due_symbol"))
            if signal == "red":
                overdue_note = f"Overdue {overdue_days} days ({overdue_bucket})" if overdue_days else "Overdue (red)"
            elif signal == "orange":
                overdue_note = "Overdue"
            elif overdue_days:
                overdue_note = f"Overdue {overdue_days} days ({overdue_bucket}) — computed from Net due date; SAP symbol not available in this export"

        is_dup = len(s_list) > 1 or len(b_list) > 1 or len(p_list) > 1

        issues = []
        if is_dup:
            parts = []
            if len(s_list) > 1: parts.append(f"Statement x{len(s_list)}")
            if len(b_list) > 1: parts.append(f"Basware x{len(b_list)}")
            if len(p_list) > 1: parts.append(f"SAP x{len(p_list)}")
            issues.append("Duplicate: " + ", ".join(parts))
        if not in_s: issues.append("Missing in Statement")
        if not in_b: issues.append("Missing in Basware")
        if not in_p: issues.append("Missing in SAP")
        if amount_mismatch: issues.append(f"Amount differs (spread {spread:.2f})")
        if date_mismatch: issues.append("Invoice date differs")
        if b and b.get("sub_status") and b["sub_status"].lower() not in ("processed", "valid"):
            issues.append(f"Basware status: {b['sub_status']}")
        # Overdue is shown in its own column, not folded into Issue — being
        # overdue isn't a reconciliation problem by itself (an invoice can be
        # a perfect match across all three sheets and still be 120 days late).

        if is_dup:
            status = "duplicate"
        elif not in_s:
            status = "missing_statement"
        elif not in_b:
            status = "missing_basware"
        elif not in_p:
            status = "missing_sap"
        elif amount_mismatch:
            status = "amount_diff"
        elif date_mismatch:
            status = "date_diff"
        else:
            status = "match"

        month = None
        primary_date = stmt_date or bw_date or sap_date
        if primary_date:
            month = f"{primary_date.year:04d}-{primary_date.month:02d}"

        rows.append({
            "invoice": raw_inv,
            "vendor": vendor,
            "company_code": company_code,
            "currency": currency,
            "month": month,
            "statement_amount": stmt_amt,
            "basware_amount": bw_amt,
            "sap_amount": sap_amt,
            "statement_date": stmt_date.isoformat() if stmt_date else None,
            "basware_date": bw_date.isoformat() if bw_date else None,
            "sap_date": sap_date.isoformat() if sap_date else None,
            "sap_document_type": (p.get("doc_type") or "") if p else "",
            "sap_amount_raw": (p.get("amount_raw") if p else None),
            "net_due_date": (p["net_due_date"].isoformat() if p and p.get("net_due_date") else None),
            "net_due_symbol": (p.get("net_due_symbol") or "") if p else "",
            "overdue_days": overdue_days,
            "overdue_bucket": overdue_bucket,
            "overdue_note": overdue_note,
            "difference": spread,
            "status": status,
            "issue": "; ".join(issues) if issues else "—",
            "in_statement": in_s, "in_basware": in_b, "in_sap": in_p,
        })

    rows.sort(key=lambda r: (r["status"] == "match", r["invoice"] or ""))

    # The Statement sheet is the reference list to validate — Match Rate and
    # the exception counts are scored against it. Invoices found only in
    # Basware/SAP (old, already-settled items the current statement no
    # longer lists) are real data worth surfacing, but they'd swamp the rate
    # if counted as failures, so they're a separate informational bucket.
    primary_rows = [r for r in rows if r["in_statement"]]
    extra_rows = [r for r in rows if not r["in_statement"]]
    total = len(primary_rows)
    counts = Counter(r["status"] for r in primary_rows)
    matched = counts.get("match", 0)
    overdue_count = sum(1 for r in primary_rows if r["overdue_bucket"])
    not_overdue_count = total - overdue_count

    vendors = sorted({r["vendor"] for r in rows if r["vendor"]})
    months = sorted({r["month"] for r in rows if r["month"]})
    currencies = sorted({r["currency"] for r in rows if r["currency"]})
    company_codes = sorted({r["company_code"] for r in rows if r["company_code"]})
    _bucket_order = ["Less 30 Days", "Over 30 Days", "Over 60 Days", "Over 90 Days", "Over 120 Days"]
    present_buckets = {r["overdue_bucket"] for r in rows if r["overdue_bucket"]}
    aging_buckets = [b for b in _bucket_order if b in present_buckets]

    return {
        "rows": rows,
        "summary": {
            "total": total,
            "match": matched,
            "amount_diff": counts.get("amount_diff", 0),
            "date_diff": counts.get("date_diff", 0),
            "missing_sap": counts.get("missing_sap", 0),
            "missing_basware": counts.get("missing_basware", 0),
            "duplicate": counts.get("duplicate", 0),
            "missing_statement": len(extra_rows),
            "exceptions": total - matched,
            "match_rate": round(matched / total * 100, 1) if total else 0.0,
            "overdue": overdue_count,
            "not_overdue": not_overdue_count,
        },
        "facets": {
            "vendors": vendors, "months": months, "currencies": currencies, "company_codes": company_codes,
            "aging_buckets": aging_buckets,
        },
        "uploaded_at": int(time.time()),
    }


# ── JSON payload builders ────────────────────────────────────────────────────

def day_payload(conn, day: date) -> dict:
    rows = load_samples(conn, day)
    blocks = build_blocks(rows)
    stats = compute_stats(blocks)
    notes = get_notes_for_day(conn, day)

    blocks_json = [{
        "app": friendly_app_name(b["process"]), "process": b["process"],
        "title": b["title"], "idle": b["idle"],
        "start": b["start"], "end": b["end"], "duration": b["duration"],
        "color": "#30363d" if b["idle"] else color_for(b["process"]),
    } for b in blocks]

    top_apps = [{"app": app, "duration": dur, "color": color_for(app)}
                for app, dur in stats["top_apps"][:12]]
    # Raw sample times, not blocks: build_blocks joins same-title samples across
    # gaps, which would hide a later visit and shift end times.
    sample_times = {}
    for ts, process, title, idle in rows:
        if not idle:
            sample_times.setdefault((friendly_app_name(process), title), []).append(ts)
    top_titles = [{"app": app, "title": title, "duration": dur, "color": color_for(app),
                    "note": notes.get((app, title), ""),
                    "visits": _visit_windows(sample_times[(app, title)]) if (app, title) in sample_times else []}
                  for (app, title), dur in stats["top_titles"]]

    longest = stats["longest"]
    return {
        "date": day.isoformat(),
        "date_str": day.strftime("%A, %B %d, %Y"),
        "total_active": stats["total_active"],
        "total_active_str": fmt_dur(stats["total_active"]),
        "total_idle": stats["total_idle"],
        "total_idle_str": fmt_dur(stats["total_idle"]),
        "app_count": len(stats["top_apps"]),
        "longest_str": fmt_dur(longest["duration"]) if longest else "—",
        "blocks": blocks_json,
        "top_apps": top_apps,
        "top_titles": top_titles,
    }


def range_payload(conn, start: date, end: date) -> list:
    """Day payloads for every day in [start, end] that actually has activity."""
    out = []
    d = start
    while d <= end:
        payload = day_payload(conn, d)
        if payload["total_active"] > 0:
            out.append(payload)
        d += timedelta(days=1)
    return out


class Handler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        pass  # keep the tray/console quiet

    def _send_json(self, obj, status=200):
        body = json.dumps(obj).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _send_html(self, html_text):
        body = html_text.encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        parsed = urlsplit(self.path)
        qs = parse_qs(parsed.query)

        try:
            if parsed.path == "/":
                self._send_html(INDEX_HTML)
                return

            conn = get_conn()

            if parsed.path == "/api/calendar":
                year = int(qs.get("year", [date.today().year])[0])
                month = int(qs.get("month", [date.today().month])[0])
                self._send_json({"year": year, "month": month, "days": month_activity(conn, year, month)})
                return

            if parsed.path == "/api/day":
                day_str = qs.get("date", [date.today().isoformat()])[0]
                day = date.fromisoformat(day_str)
                self._send_json(day_payload(conn, day))
                return

            if parsed.path == "/api/range":
                start = date.fromisoformat(qs["start"][0])
                end = date.fromisoformat(qs["end"][0])
                if (end - start).days > 366:
                    raise ValueError("range too large")
                self._send_json({"days": range_payload(conn, start, end)})
                return

            if parsed.path == "/api/search":
                q = qs.get("q", [""])[0]
                self._send_json({
                    "query": q,
                    "results": search_activity(conn, q),
                    "notes": search_reminders(conn, q),
                    "activity_notes": search_activity_notes(conn, q),
                    "critical": search_critical_items(conn, q),
                    "escalations": search_escalations(conn, q),
                    "sticky": search_sticky_notes(conn, q),
                    "worklog": search_work_log(conn, q),
                })
                return

            if parsed.path == "/api/reminders":
                self._send_json({"reminders": list_reminders(conn)})
                return

            if parsed.path == "/api/critical":
                include_resolved = qs.get("all", ["0"])[0] == "1"
                self._send_json({"items": list_critical_items(conn, include_resolved)})
                return

            if parsed.path == "/api/escalations":
                include_resolved = qs.get("all", ["0"])[0] == "1"
                self._send_json({"items": list_escalations(conn, include_resolved)})
                return

            if parsed.path == "/api/escalation_keywords":
                self._send_json({
                    "keywords": list_escalation_keywords(conn),
                    "autocapture": get_app_setting(conn, "escalation_autocapture", "1") == "1",
                })
                return

            if parsed.path == "/api/sticky":
                self._send_json({"notes": list_sticky_notes(conn)})
                return

            if parsed.path == "/api/boxes":
                self._send_json({"boxes": list_note_boxes(conn)})
                return

            if parsed.path == "/api/worklog":
                start = qs.get("start", [date.today().isoformat()])[0]
                end = qs.get("end", [date.today().isoformat()])[0]
                self._send_json({
                    "entries": list_work_log_entries(conn, start, end),
                    "categories": list_work_log_categories(conn),
                })
                return

            if parsed.path == "/api/statements_result":
                self._send_json(_LAST_RECONCILIATION or {"rows": [], "summary": None, "facets": None})
                return

            self.send_response(404)
            self.end_headers()
        except Exception as e:
            self._send_json({"error": str(e)}, status=500)

    def do_POST(self):
        parsed = urlsplit(self.path)
        try:
            if parsed.path == "/api/note":
                length = int(self.headers.get("Content-Length", 0))
                body = json.loads(self.rfile.read(length) or b"{}")
                day = date.fromisoformat(body["date"])
                conn = get_conn()
                save_note(conn, day, body["app"], body["title"], body.get("note", ""))
                self._send_json({"ok": True})
                return

            if parsed.path == "/api/reminder":
                length = int(self.headers.get("Content-Length", 0))
                body = json.loads(self.rfile.read(length) or b"{}")
                conn = get_conn()
                rid = create_reminder(
                    conn, body.get("text", ""), body.get("day"),
                    body.get("importance", "medium"),
                    body.get("remind_date"), body.get("remind_scope"),
                    subject=body.get("subject", ""),
                )
                self._send_json({"ok": True, "id": rid})
                return

            if parsed.path == "/api/reminder_update":
                length = int(self.headers.get("Content-Length", 0))
                body = json.loads(self.rfile.read(length) or b"{}")
                conn = get_conn()
                update_reminder(
                    conn, int(body["id"]), body.get("text", ""), body.get("day"),
                    body.get("importance", "medium"),
                    body.get("remind_date"), body.get("remind_scope"),
                    subject=body.get("subject", ""),
                )
                self._send_json({"ok": True})
                return

            if parsed.path == "/api/reminder_dismiss":
                length = int(self.headers.get("Content-Length", 0))
                body = json.loads(self.rfile.read(length) or b"{}")
                conn = get_conn()
                set_reminder_dismissed(conn, int(body["id"]), bool(body.get("dismissed", True)))
                self._send_json({"ok": True})
                return

            if parsed.path == "/api/reminder_delete":
                length = int(self.headers.get("Content-Length", 0))
                body = json.loads(self.rfile.read(length) or b"{}")
                conn = get_conn()
                delete_reminder(conn, int(body["id"]))
                self._send_json({"ok": True})
                return

            if parsed.path == "/api/critical_create":
                length = int(self.headers.get("Content-Length", 0))
                body = json.loads(self.rfile.read(length) or b"{}")
                conn = get_conn()
                cid = create_critical_item(
                    conn, body.get("title", ""), body.get("note", ""),
                    body.get("severity", "medium"), body.get("link", ""),
                )
                self._send_json({"ok": True, "id": cid})
                return

            if parsed.path == "/api/critical_update":
                length = int(self.headers.get("Content-Length", 0))
                body = json.loads(self.rfile.read(length) or b"{}")
                conn = get_conn()
                update_critical_item(
                    conn, int(body["id"]), body.get("title", ""), body.get("note", ""),
                    body.get("severity", "medium"), body.get("link", ""),
                )
                self._send_json({"ok": True})
                return

            if parsed.path == "/api/critical_resolve":
                length = int(self.headers.get("Content-Length", 0))
                body = json.loads(self.rfile.read(length) or b"{}")
                conn = get_conn()
                set_critical_item_resolved(conn, int(body["id"]), bool(body.get("resolved", True)))
                self._send_json({"ok": True})
                return

            if parsed.path == "/api/critical_delete":
                length = int(self.headers.get("Content-Length", 0))
                body = json.loads(self.rfile.read(length) or b"{}")
                conn = get_conn()
                delete_critical_item(conn, int(body["id"]))
                self._send_json({"ok": True})
                return

            if parsed.path == "/api/escalation_create":
                length = int(self.headers.get("Content-Length", 0))
                body = json.loads(self.rfile.read(length) or b"{}")
                conn = get_conn()
                eid = create_escalation(
                    conn, body.get("title", ""), body.get("note", ""),
                    body.get("severity", "medium"), body.get("link", ""),
                )
                self._send_json({"ok": True, "id": eid})
                return

            if parsed.path == "/api/escalation_update":
                length = int(self.headers.get("Content-Length", 0))
                body = json.loads(self.rfile.read(length) or b"{}")
                conn = get_conn()
                update_escalation(
                    conn, int(body["id"]), body.get("title", ""), body.get("note", ""),
                    body.get("severity", "medium"), body.get("link", ""),
                )
                self._send_json({"ok": True})
                return

            if parsed.path == "/api/escalation_resolve":
                length = int(self.headers.get("Content-Length", 0))
                body = json.loads(self.rfile.read(length) or b"{}")
                conn = get_conn()
                set_escalation_resolved(conn, int(body["id"]), bool(body.get("resolved", True)))
                self._send_json({"ok": True})
                return

            if parsed.path == "/api/escalation_delete":
                length = int(self.headers.get("Content-Length", 0))
                body = json.loads(self.rfile.read(length) or b"{}")
                conn = get_conn()
                delete_escalation(conn, int(body["id"]))
                self._send_json({"ok": True})
                return

            if parsed.path == "/api/escalation_keyword_add":
                length = int(self.headers.get("Content-Length", 0))
                body = json.loads(self.rfile.read(length) or b"{}")
                conn = get_conn()
                add_escalation_keyword(conn, body.get("keyword", ""))
                self._send_json({"ok": True})
                return

            if parsed.path == "/api/escalation_keyword_delete":
                length = int(self.headers.get("Content-Length", 0))
                body = json.loads(self.rfile.read(length) or b"{}")
                conn = get_conn()
                delete_escalation_keyword(conn, int(body["id"]))
                self._send_json({"ok": True})
                return

            if parsed.path == "/api/escalation_autocapture":
                length = int(self.headers.get("Content-Length", 0))
                body = json.loads(self.rfile.read(length) or b"{}")
                conn = get_conn()
                set_app_setting(conn, "escalation_autocapture", "1" if body.get("enabled") else "0")
                self._send_json({"ok": True})
                return

            if parsed.path == "/api/sticky_create":
                length = int(self.headers.get("Content-Length", 0))
                body = json.loads(self.rfile.read(length) or b"{}")
                conn = get_conn()
                sid = create_sticky_note(conn, body.get("text", ""), body.get("day"), body.get("color", ""),
                                         body.get("title", ""), body.get("box_id"))
                self._send_json({"ok": True, "id": sid})
                return

            if parsed.path == "/api/sticky_update":
                length = int(self.headers.get("Content-Length", 0))
                body = json.loads(self.rfile.read(length) or b"{}")
                conn = get_conn()
                update_sticky_note(conn, int(body["id"]), body.get("text", ""), body.get("day"), body.get("color", ""),
                                   body["title"] if "title" in body else _KEEP,
                                   body["box_id"] if "box_id" in body else _KEEP)
                self._send_json({"ok": True})
                return

            if parsed.path == "/api/sticky_delete":
                length = int(self.headers.get("Content-Length", 0))
                body = json.loads(self.rfile.read(length) or b"{}")
                conn = get_conn()
                delete_sticky_note(conn, int(body["id"]))
                self._send_json({"ok": True})
                return

            if parsed.path == "/api/sticky_move":
                length = int(self.headers.get("Content-Length", 0))
                body = json.loads(self.rfile.read(length) or b"{}")
                conn = get_conn()
                move_sticky_note(conn, int(body["id"]), body.get("box_id"))
                self._send_json({"ok": True})
                return

            if parsed.path == "/api/box_create":
                length = int(self.headers.get("Content-Length", 0))
                body = json.loads(self.rfile.read(length) or b"{}")
                conn = get_conn()
                bid = create_note_box(conn, body.get("title", ""))
                self._send_json({"ok": True, "id": bid})
                return

            if parsed.path == "/api/box_update":
                length = int(self.headers.get("Content-Length", 0))
                body = json.loads(self.rfile.read(length) or b"{}")
                conn = get_conn()
                rename_note_box(conn, int(body["id"]), body.get("title", ""))
                self._send_json({"ok": True})
                return

            if parsed.path == "/api/box_color":
                length = int(self.headers.get("Content-Length", 0))
                body = json.loads(self.rfile.read(length) or b"{}")
                conn = get_conn()
                set_note_box_color(conn, int(body["id"]), body.get("color"))
                self._send_json({"ok": True})
                return

            if parsed.path == "/api/box_delete":
                length = int(self.headers.get("Content-Length", 0))
                body = json.loads(self.rfile.read(length) or b"{}")
                conn = get_conn()
                delete_note_box(conn, int(body["id"]))
                self._send_json({"ok": True})
                return

            if parsed.path == "/api/sticky_reorder":
                length = int(self.headers.get("Content-Length", 0))
                body = json.loads(self.rfile.read(length) or b"{}")
                conn = get_conn()
                reorder_sticky_notes(conn, [int(i) for i in body.get("order", [])])
                self._send_json({"ok": True})
                return

            if parsed.path == "/api/worklog_create":
                length = int(self.headers.get("Content-Length", 0))
                body = json.loads(self.rfile.read(length) or b"{}")
                conn = get_conn()
                wid = create_work_log_entry(
                    conn, body.get("date", ""), body.get("category", ""),
                    body.get("count", 1), body.get("note", ""),
                )
                self._send_json({"ok": True, "id": wid})
                return

            if parsed.path == "/api/worklog_update":
                length = int(self.headers.get("Content-Length", 0))
                body = json.loads(self.rfile.read(length) or b"{}")
                conn = get_conn()
                update_work_log_entry(
                    conn, int(body["id"]), body.get("date", ""), body.get("category", ""),
                    body.get("count", 1), body.get("note", ""),
                )
                self._send_json({"ok": True})
                return

            if parsed.path == "/api/worklog_delete":
                length = int(self.headers.get("Content-Length", 0))
                body = json.loads(self.rfile.read(length) or b"{}")
                conn = get_conn()
                delete_work_log_entry(conn, int(body["id"]))
                self._send_json({"ok": True})
                return

            if parsed.path == "/api/statements_upload":
                length = int(self.headers.get("Content-Length", 0))
                body = json.loads(self.rfile.read(length) or b"{}")
                global _LAST_RECONCILIATION
                file_bytes = base64.b64decode(body.get("data_base64", ""))
                _LAST_RECONCILIATION = reconcile_statements_workbook(file_bytes)
                self._send_json(_LAST_RECONCILIATION)
                return

            self.send_response(404)
            self.end_headers()
        except Exception as e:
            self._send_json({"error": str(e)}, status=500)


INDEX_HTML = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<title>Activity Dashboard</title>
<style>
:root{
  color-scheme:dark;
  --bg:#0d1117;--surface:#161b22;--surface2:#1c2333;--border:#30363d;
  --fg:#e6edf3;--muted:#8b949e;--cyan:#58a6ff;--green:#3fb950;
  --yellow:#e3b341;--red:#f85149;--orange:#ffa657;--purple:#bc8cff;
}
*{box-sizing:border-box;margin:0;padding:0}
body{background:var(--bg);color:var(--fg);font-family:Arial,sans-serif;font-size:13px;min-height:100vh}
.topbar{background:var(--surface);border-bottom:1px solid var(--border);
  padding:12px 20px;display:flex;align-items:center;gap:16px;flex-wrap:wrap;
  position:sticky;top:0;z-index:40}
.topbar h1{font-size:16px;color:var(--cyan);font-weight:bold;white-space:nowrap}
.search-wrap{position:relative;flex:1;min-width:220px;max-width:420px}
#searchBox{width:100%;background:var(--surface2);border:1px solid var(--border);color:var(--fg);
  padding:7px 10px;border-radius:5px;font-size:13px}
#searchBox:focus{outline:none;border-color:var(--cyan)}
.sr-item{padding:8px 12px;border-bottom:1px solid var(--border);cursor:pointer}
.sr-item:hover{background:var(--surface)}
.sr-item:last-child{border-bottom:none}
.sr-date{font-size:10px;color:var(--muted);text-transform:uppercase}
.sr-title{font-size:12px;color:var(--fg);margin-top:2px}
.sr-meta{font-size:11px;color:var(--muted);margin-top:2px}
.esc-kw-list{display:flex;flex-wrap:wrap;gap:6px;margin:4px 0 10px}
.esc-kw-chip{display:inline-flex;align-items:center;gap:4px;background:var(--bg);border:1px solid var(--border);border-radius:12px;padding:2px 4px 2px 10px;font-size:12px}
.esc-kw-chip button{background:none;border:none;color:var(--muted);cursor:pointer;font-size:14px;line-height:1;padding:0 4px}
.esc-kw-chip button:hover{color:var(--red)}
.sx-date{font-weight:bold;color:var(--fg)}
.sx-row{cursor:pointer}
.sr-desc{font-size:11px;color:var(--muted);margin-top:3px;word-break:break-word}
.sx-time{color:var(--muted);font-size:12px;padding-right:16px}
.sx-row:hover{background:var(--surface2)}
.sx-other{background:var(--surface2);border:1px solid var(--border);border-radius:6px;overflow:hidden}
.sr-hl{background:var(--yellow);color:#1b1f27;border-radius:2px;padding:0 1px}
.sr-more{padding:7px 12px;font-size:11px;color:var(--cyan);cursor:pointer;border-bottom:1px solid var(--border)}
.sr-more:hover{text-decoration:underline}
.sr-more:last-child{border-bottom:none}
.layout{display:flex;gap:0;align-items:flex-start}
.layout.hidden{display:none}
.full-page{display:none;padding:18px 28px 40px;max-width:1300px;margin:0 auto}
.full-page.open{display:block}
.full-page-hdr{display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:10px;margin-bottom:16px}
.full-page-hdr h1{margin:0;font-size:19px}
.full-page-hdr .actions{display:flex;gap:8px;align-items:center;flex-wrap:wrap}
.sticky-search{background:var(--surface2);border:1px solid var(--border);color:var(--fg);
  border-radius:6px;padding:7px 10px;font-size:13px;width:220px}
.full-page .crit-form{max-width:520px}
.full-page .wl-entries{max-height:320px}
.cal-panel{width:300px;flex-shrink:0;background:var(--surface);border-right:1px solid var(--border);
  padding:16px;min-height:calc(100vh - 53px)}
.cal-nav{display:flex;align-items:center;justify-content:space-between;margin-bottom:12px}
.cal-nav button{background:var(--surface2);border:1px solid var(--border);color:var(--fg);
  padding:4px 10px;border-radius:4px;cursor:pointer;font-size:13px}
.cal-nav button:hover{border-color:var(--cyan);color:var(--cyan)}
.cal-title{font-size:13px;font-weight:bold}
.cal-grid{display:grid;grid-template-columns:repeat(7,1fr);gap:3px}
.cal-dow{text-align:center;font-size:9px;color:var(--muted);padding-bottom:4px;text-transform:uppercase}
.cal-day{aspect-ratio:1;border-radius:4px;background:var(--surface2);cursor:pointer;
  display:flex;flex-direction:column;align-items:center;justify-content:center;
  font-size:11px;border:1px solid transparent;position:relative}
.cal-day:hover{border-color:var(--cyan)}
.cal-day.empty{visibility:hidden;cursor:default}
.cal-day.selected{border-color:var(--cyan);box-shadow:0 0 0 1px var(--cyan)}
.cal-day.today .cal-day-num{color:var(--cyan);font-weight:bold}
.cal-day-num{font-size:11px}
.cal-day-bar{position:absolute;bottom:2px;left:4px;right:4px;height:3px;border-radius:2px;background:var(--cyan);opacity:0}
.cal-legend{margin-top:14px;font-size:10px;color:var(--muted);line-height:1.6}
.main{flex:1;min-width:0;padding:20px 24px}
.stat-grid{display:flex;gap:12px;flex-wrap:wrap;margin-bottom:18px}
.stat-card{background:var(--surface);border:1px solid var(--border);border-radius:6px;
  padding:14px 18px;min-width:120px;text-align:center;flex:1}
.stat-card .val{font-size:22px;font-weight:bold;color:var(--cyan)}
.stat-card .lbl{font-size:10px;color:var(--muted);margin-top:4px;text-transform:uppercase;letter-spacing:.05em}
.section{background:var(--surface);border:1px solid var(--border);border-radius:6px;
  padding:16px 18px;margin-bottom:18px}
.section-hdr{display:flex;align-items:center;justify-content:space-between;margin-bottom:14px}
.section h2{font-size:12px;color:var(--muted);text-transform:uppercase;letter-spacing:.06em}
.day-hdr{display:flex;align-items:center;justify-content:space-between;margin-bottom:16px}
.day-hdr h1{font-size:18px;color:var(--fg);white-space:nowrap}
/* Stays in view under the sticky top bar while the day scrolls; the negative
   margins let its background cover .main's padding. */
@media (min-height:600px){
  .main > .day-hdr{position:sticky;top:var(--topbar-h,60px);z-index:30;background:var(--bg);
    margin:-20px -24px 12px;padding:10px 24px;border-bottom:1px solid var(--border)}
}
.btn{background:var(--surface2);border:1px solid var(--border);color:var(--fg);
  padding:6px 12px;border-radius:5px;cursor:pointer;font-size:12px}
.btn:hover{border-color:var(--cyan);color:var(--cyan)}
.timeline{position:relative;height:34px;background:var(--surface2);border-radius:4px;overflow:hidden}
.seg{position:absolute;top:0;bottom:0;min-width:1px}
.ticks{position:relative;height:16px;margin-top:2px}
.tick{position:absolute;font-size:9px;color:var(--muted);transform:translateX(-50%)}
.app-row{display:flex;align-items:center;gap:10px;padding:5px 0}
.app-name{width:130px;flex-shrink:0;font-size:12px}
.app-bar-wrap{flex:1;background:var(--surface2);border-radius:3px;height:10px;overflow:hidden}
.app-bar{height:100%;border-radius:3px}
.app-dur{width:70px;text-align:right;font-size:11px;color:var(--muted);flex-shrink:0}
table{width:100%;border-collapse:collapse}
th{text-align:left;font-size:10px;color:var(--muted);text-transform:uppercase;letter-spacing:.05em;
  padding:6px 8px;border-bottom:1px solid var(--border)}
td{padding:6px 8px;border-bottom:1px solid var(--border);font-size:12px;vertical-align:top}
.title-cell{color:var(--fg)}
.dur-cell{text-align:right;color:var(--muted);white-space:nowrap}
.chip{padding:2px 8px;border-radius:10px;font-size:11px;font-weight:bold;white-space:nowrap}
.empty{color:var(--muted);font-style:italic;padding:10px 0}
.app-group-header-row{cursor:pointer;background:var(--surface2)}
.app-group-header-row:hover{background:#232b3d}
.app-group-header-row td{padding:8px}
.app-group-chevron{color:var(--muted);font-size:10px;width:10px;display:inline-block}
.app-group-count{color:var(--muted);font-size:11px}
.app-group-time{color:var(--fg);font-weight:bold;font-size:12px}
.app-group-item .title-cell{padding-left:24px}
@media print{
  .app-group-chevron{display:none}
  .app-group-header-row{background:#f0f0f0}
}
.note-cell{min-width:160px}
.note-input{width:100%;background:var(--surface2);border:1px solid var(--border);
  color:var(--fg);padding:4px 8px;border-radius:4px;font-size:11px}
.note-input:focus{outline:none;border-color:var(--cyan)}
.note-input::placeholder{color:var(--muted)}
.note-input.note-hit{background:#e3b34133;border-color:var(--yellow)}
.note-cell-print{color:#333;font-style:italic;font-size:11px;max-width:220px}
mark{background:#e3b34155;color:var(--fg);border-radius:2px}
.due-wrap{position:relative}
.due-alert{display:none;align-items:center;gap:4px;color:var(--red);font-weight:bold;
  font-size:12px;cursor:pointer;white-space:nowrap}
.due-alert:hover{text-decoration:underline}
.due-dropdown{display:none;position:absolute;top:calc(100% + 4px);right:0;z-index:60;
  background:var(--surface2);border:1px solid var(--red);border-radius:6px;
  min-width:280px;max-width:360px;max-height:400px;overflow-y:auto;box-shadow:0 8px 24px #0009}
.due-item{padding:8px 12px;border-bottom:1px solid var(--border);cursor:pointer}
.due-item:hover{background:var(--surface)}
.due-item:last-child{border-bottom:none}
.notes-panel{margin-top:16px;border-top:1px solid var(--border);padding-top:14px}
.notes-hdr{display:flex;align-items:center;justify-content:space-between;margin-bottom:10px}
.notes-hdr h2{font-size:11px;color:var(--muted);text-transform:uppercase;letter-spacing:.06em}
.note-form{background:var(--surface2);border:1px solid var(--border);border-radius:6px;
  padding:10px;margin-bottom:10px;display:flex;flex-direction:column;gap:8px}
.note-form textarea,.note-form input[type=text]{width:100%;background:var(--bg);border:1px solid var(--border);color:var(--fg);
  border-radius:4px;padding:6px 8px;font-size:12px;font-family:inherit}
.note-form textarea{resize:vertical;min-height:50px}
.note-form label{font-size:11px;color:var(--muted);display:flex;align-items:center;gap:6px}
.note-form input[type=date],.note-form select{background:var(--bg);border:1px solid var(--border);
  color:var(--fg);border-radius:4px;padding:4px 6px;font-size:11px}
.nf-reminder-fields{display:flex;flex-direction:column;gap:6px}
.imp-row{display:flex;gap:6px;align-items:center;font-size:11px;color:var(--muted)}
.imp-btn{background:var(--bg);border:1px solid var(--border);color:var(--muted);
  padding:3px 10px;border-radius:4px;cursor:pointer;font-size:11px}
.imp-btn.active[data-imp=low],.imp-btn.active[data-sev=low]{background:#1c2d3f;border-color:var(--cyan);color:var(--cyan)}
.imp-btn.active[data-imp=medium],.imp-btn.active[data-sev=medium]{background:#3d2f0f;border-color:var(--yellow);color:var(--yellow)}
.imp-btn.active[data-imp=high],.imp-btn.active[data-sev=high]{background:#3d0f0f;border-color:var(--red);color:var(--red)}
.note-form-actions{display:flex;gap:6px}
.gn-item{background:var(--surface2);border:1px solid var(--border);border-left:3px solid var(--muted);
  border-radius:4px;padding:8px 10px;margin-bottom:8px;font-size:12px}
.gn-item.imp-low{border-left-color:var(--cyan)}
.gn-item.imp-medium{border-left-color:var(--yellow)}
.gn-item.imp-high{border-left-color:var(--red)}
.gn-item.due{box-shadow:0 0 0 1px var(--red)}
.gn-item.dismissed{opacity:.5}
.gn-subject{color:var(--fg);font-weight:bold;margin-bottom:2px;word-break:break-word}
.gn-text{color:var(--fg);margin-bottom:4px;word-break:break-word}
.gn-meta{display:flex;align-items:center;justify-content:space-between;gap:6px;font-size:10px;color:var(--muted)}
.gn-actions{display:flex;gap:8px;flex-shrink:0}
.gn-actions button{background:none;border:none;color:var(--muted);cursor:pointer;font-size:10px;padding:0}
.gn-actions button:hover{color:var(--cyan)}
.gn-empty{color:var(--muted);font-style:italic;font-size:11px}
.day-reminders{margin-bottom:14px}
.day-reminder{background:var(--surface2);border:1px solid var(--border);border-left:4px solid var(--muted);
  border-radius:4px;padding:10px 12px;margin-bottom:8px}
.day-reminder.imp-low{border-left-color:var(--cyan)}
.day-reminder.imp-medium{border-left-color:var(--yellow)}
.day-reminder.imp-high{border-left-color:var(--red)}
.day-reminder.due{box-shadow:0 0 0 1px var(--red)}
.day-reminder.dismissed{opacity:.5}
.day-reminder .gn-text{font-size:13px}
#toast{position:fixed;bottom:20px;left:50%;transform:translateX(-50%);
  background:var(--surface2);border:1px solid var(--border);padding:8px 16px;border-radius:6px;
  font-size:12px;color:var(--fg);display:none;z-index:100}

.modal-backdrop{display:none;position:fixed;inset:0;background:rgba(0,0,0,.6);z-index:200;
  align-items:center;justify-content:center}
.modal-backdrop.open{display:flex}
.modal{background:var(--surface);border:1px solid var(--border);border-radius:8px;
  width:600px;max-width:92vw;max-height:86vh;overflow:auto;padding:18px}
.modal-hdr{display:flex;align-items:center;justify-content:space-between;margin-bottom:2px}
.modal-hdr h2{margin:0}
.modal-hdr button{background:none;border:none;color:var(--muted);font-size:18px;cursor:pointer;line-height:1}
.modal-hdr button:hover{color:var(--fg)}
.modal-sub{color:var(--muted);font-size:12px;margin-bottom:14px}
.crit-toolbar{display:flex;gap:8px;margin-bottom:14px}
.crit-form{background:var(--surface2);border:1px solid var(--border);border-radius:6px;
  padding:12px;margin-bottom:14px;display:none}
.crit-form.open{display:block}
.crit-form input[type=text],.crit-form textarea{width:100%;background:var(--bg);
  border:1px solid var(--border);color:var(--fg);border-radius:4px;padding:7px 9px;
  margin-bottom:8px;font-family:inherit;font-size:13px;box-sizing:border-box}
.crit-form textarea{min-height:56px;resize:vertical}
.crit-item{background:var(--surface2);border:1px solid var(--border);border-left:4px solid var(--muted);
  border-radius:4px;padding:10px 12px;margin-bottom:8px}
.crit-item.sev-low{border-left-color:var(--cyan)}
.crit-item.sev-medium{border-left-color:var(--yellow)}
.crit-item.sev-high{border-left-color:var(--red)}
.crit-item.resolved{opacity:.5}
.crit-badge{display:inline-block;font-size:10px;font-weight:bold;text-transform:uppercase;
  padding:2px 6px;border-radius:3px;margin-right:6px;vertical-align:middle}
.crit-badge.sev-low{background:#58a6ff33;color:var(--cyan)}
.crit-badge.sev-medium{background:#e3b34133;color:var(--yellow)}
.crit-badge.sev-high{background:#f8514933;color:var(--red)}
.crit-title{font-weight:bold;font-size:13px}
.crit-note{font-size:12px;color:var(--fg);margin-top:4px;white-space:pre-wrap}
.crit-link-row{margin-top:6px;display:flex;align-items:center;gap:8px;font-size:11px}
.crit-link{color:var(--cyan);word-break:break-all}
.crit-link-row button{background:none;border:1px solid var(--border);color:var(--muted);
  cursor:pointer;font-size:10px;padding:1px 6px;border-radius:3px}
.crit-link-row button:hover{color:var(--fg)}
.crit-meta{display:flex;align-items:center;justify-content:space-between;margin-top:6px;
  font-size:11px;color:var(--muted)}
.crit-actions button{background:none;border:none;color:var(--muted);cursor:pointer;
  font-size:11px;padding:0;margin-left:10px}
.crit-actions button:hover{color:var(--cyan)}
.crit-empty{color:var(--muted);font-style:italic;font-size:12px}
.crit-form .form-row{display:flex;gap:8px}
.crit-form .form-row > *{flex:1}
.crit-form input[type=color]{width:44px;height:32px;padding:2px;border:1px solid var(--border);
  border-radius:4px;background:var(--bg);cursor:pointer;flex:none}

.sticky-wall{display:flex;flex-wrap:wrap;gap:18px;padding:8px 2px 4px}
.sticky-card{width:170px;min-height:140px;padding:14px 12px 10px;border-radius:2px;
  box-shadow:0 6px 14px rgba(0,0,0,.45);position:relative;display:flex;flex-direction:column;
  font-size:12.5px;line-height:1.45;transform:rotate(var(--rot,0deg));transition:transform .15s ease}
.sticky-card:hover{transform:rotate(0deg) scale(1.04);z-index:2}
.sticky-card::before{content:'';position:absolute;top:-6px;left:50%;transform:translateX(-50%);
  width:12px;height:12px;border-radius:50%;background:rgba(255,255,255,.55);box-shadow:0 1px 3px rgba(0,0,0,.5)}
.sticky-day{font-size:10px;font-weight:bold;opacity:.72;margin-bottom:6px;text-transform:uppercase;letter-spacing:.03em}
.sticky-text{flex:1;white-space:pre-wrap;word-break:break-word}
.sticky-actions{display:flex;gap:10px;margin-top:8px;opacity:.8}
.sticky-actions button{background:none;border:none;cursor:pointer;font-size:11px;padding:0;font-weight:bold}
.sticky-actions button:hover{text-decoration:underline}
.sticky-card.small{width:150px;min-height:110px;padding:10px 10px 8px;font-size:11.5px}
.sticky-card[draggable="true"]{cursor:grab}
.sticky-card.dragging{opacity:.35}
.sticky-card.drag-over{outline:2px dashed var(--cyan);outline-offset:3px}
.box-strip{display:flex;flex-wrap:wrap;gap:10px;margin:0 0 16px;align-items:stretch}
.box-tile{background:var(--surface2);border:1px solid var(--border);border-radius:8px;padding:10px 14px;min-width:140px;max-width:240px;cursor:pointer}
.box-tile:hover{border-color:var(--cyan)}
.box-tile.current{border-color:var(--cyan);box-shadow:0 0 0 1px var(--cyan) inset}
.box-tile.drag-over{outline:2px dashed var(--cyan);outline-offset:2px;background:var(--surface)}
.bt-title{font-weight:bold;font-size:13px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.bt-count{font-size:11px;color:var(--muted);margin-top:3px}
.box-strip.big{display:grid;grid-template-columns:repeat(auto-fill,minmax(290px,1fr));gap:16px;margin-bottom:22px}
.box-tile.big{max-width:none;min-height:170px;padding:18px 20px;border-radius:12px}
.box-tile.big .bt-title{font-size:17px;white-space:normal;overflow:visible}
.box-tile.big .bt-count{font-size:12px;margin-top:4px}
.bt-preview{list-style:none;margin:12px 0 0;padding:0;font-size:12px;color:var(--fg)}
.bt-preview li{padding:4px 0;border-top:1px solid var(--border);overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.bt-preview li.more{color:var(--muted);font-style:italic}
.box-strip.big .box-new{flex-direction:column;align-items:stretch;justify-content:center;gap:10px;min-height:170px;padding:18px 20px;border:1px dashed var(--border);border-radius:12px}
.box-strip.big .box-new input{width:auto}
.box-tile.big{position:relative}
.box-tile.colored{border-color:var(--box-color);background:color-mix(in srgb,var(--box-color) 16%,var(--surface2))}
.box-tile.colored:hover{border-color:var(--box-color);box-shadow:0 0 0 1px var(--box-color) inset}
.box-tile.colored .bt-title{color:color-mix(in srgb,var(--box-color) 55%,var(--fg))}
.box-tile.big.colored{border-top:4px solid var(--box-color)}
.bt-color{position:absolute;top:10px;right:10px;display:flex;align-items:center;gap:4px;opacity:.55;transition:opacity .15s}
.box-tile:hover .bt-color{opacity:1}
.bt-color input[type=color]{width:26px;height:26px;padding:0;border:1px solid var(--border);border-radius:6px;background:none;cursor:pointer}
.bt-color-reset{background:var(--surface);border:1px solid var(--border);color:var(--muted);border-radius:6px;width:26px;height:26px;cursor:pointer;font-size:13px;line-height:1}
.bt-color-reset:hover{color:var(--fg)}
.box-tile.big .bt-title{padding-right:66px}
.box-new{display:flex;gap:6px;align-items:center}
.box-new input{background:var(--surface2);border:1px solid var(--border);color:var(--fg);border-radius:6px;padding:7px 10px;font-size:12px;width:190px}
.box-new input:focus{outline:none;border-color:var(--cyan)}
.sticky-title{font-weight:bold;margin-bottom:5px;word-break:break-word}
.sticky-text.clamp{display:-webkit-box;-webkit-line-clamp:6;-webkit-box-orient:vertical;overflow:hidden}
.sticky-card[onclick]{cursor:pointer}
.sticky-card[draggable="true"][onclick]{cursor:grab}
.np-meta{display:flex;flex-wrap:wrap;gap:8px;margin-bottom:14px}
.np-chip{background:var(--surface2);border:1px solid var(--border);border-radius:12px;padding:3px 10px;font-size:11px;color:var(--muted)}
.np-swatch{display:inline-block;width:10px;height:10px;border-radius:50%;vertical-align:middle;margin-right:3px}
.np-text{white-space:pre-wrap;word-break:break-word;font-size:14px;line-height:1.55;background:var(--surface2);border:1px solid var(--border);border-left:6px solid var(--yellow);border-radius:8px;padding:16px 18px;max-width:900px}
.np-move{margin-top:14px;font-size:12px;color:var(--muted)}
.np-move select{background:var(--bg);color:var(--fg);border:1px solid var(--border);border-radius:5px;padding:4px 6px}
.day-sticky-wrap{display:flex;flex-wrap:wrap;gap:12px;margin-bottom:14px}

.scope-tabs{display:flex;gap:6px}
.scope-btn{background:var(--surface2);border:1px solid var(--border);color:var(--fg);
  padding:5px 12px;border-radius:4px;cursor:pointer;font-size:12px}
.scope-btn.active{background:#58a6ff22;border-color:var(--cyan);color:var(--cyan);font-weight:bold}
.wl-chart-wrap{background:var(--surface2);border:1px solid var(--border);border-radius:6px;
  padding:14px;margin:14px 0;position:relative}
.wl-legend{display:flex;flex-wrap:wrap;gap:14px;margin-top:10px;font-size:11px;color:var(--muted)}
.wl-legend-item{display:flex;align-items:center;gap:6px}
.wl-legend-swatch{width:10px;height:10px;border-radius:2px;display:inline-block;flex:none}
.wl-tooltip{position:fixed;background:#0d1117ee;border:1px solid var(--border);color:var(--fg);
  font-size:11px;padding:5px 9px;border-radius:5px;pointer-events:none;white-space:nowrap;
  display:none;z-index:300}
.wl-empty{color:var(--muted);font-style:italic;font-size:12px;padding:20px 0;text-align:center}
.wl-entries{margin-top:10px;max-height:180px;overflow-y:auto}
.wl-entry{display:flex;align-items:center;justify-content:space-between;gap:10px;
  background:var(--surface2);border:1px solid var(--border);border-left:3px solid var(--muted);
  border-radius:4px;padding:6px 10px;margin-bottom:6px;font-size:12px}
.wl-entry-main{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.wl-entry-note{color:var(--muted);font-size:11px;margin-left:6px}
.wl-entry-actions{display:flex;gap:8px;flex:none}
.wl-entry-actions button{background:none;border:none;color:var(--muted);cursor:pointer;font-size:11px;padding:0}
.wl-entry-actions button:hover{color:var(--cyan)}

.stmt-funnel{display:flex;align-items:center;gap:10px;margin:16px 0;flex-wrap:wrap}
.stmt-funnel-box{background:var(--surface2);border:1px solid var(--border);border-radius:8px;
  padding:14px 22px;text-align:center;min-width:110px}
.stmt-funnel-box .num{font-size:22px;font-weight:bold}
.stmt-funnel-box .lbl{font-size:11px;color:var(--muted);text-transform:uppercase;letter-spacing:.03em;margin-top:2px}
.stmt-funnel-box.good .num{color:var(--green)}
.stmt-funnel-box.bad .num{color:var(--red)}
.stmt-funnel-arrow{color:var(--muted);font-size:18px}
.stmt-funnel-box.clickable{cursor:pointer}
.stmt-funnel-box.clickable.active{border-color:var(--cyan);box-shadow:0 0 0 1px var(--cyan)}
.stmt-legend{display:flex;flex-wrap:wrap;gap:16px;margin-bottom:16px;font-size:12px;color:var(--muted)}
.stat-card.clickable{cursor:pointer;user-select:none}
.stat-card.clickable:hover{border-color:var(--cyan)}
.stat-card.active{border-color:var(--cyan);box-shadow:0 0 0 1px var(--cyan)}
.stmt-slicers{display:flex;gap:8px;flex-wrap:wrap;margin-bottom:14px}
.stmt-slicer{background:var(--surface2);border:1px solid var(--border);color:var(--fg);
  border-radius:5px;padding:6px 8px;font-size:12px}
.stmt-table-wrap{overflow:auto;max-height:60vh;border:1px solid var(--border);border-radius:6px}
.stmt-table{width:100%;border-collapse:collapse;font-size:12px;white-space:nowrap}
.stmt-table th{text-align:left;padding:8px 10px;border-bottom:1px solid var(--border);color:var(--muted);
  text-transform:uppercase;font-size:10px;position:sticky;top:0;z-index:5;background:var(--surface2)}
.stmt-th-inner{display:flex;align-items:center;gap:6px}
.stmt-th-filter-btn{background:none;border:none;color:var(--muted);cursor:pointer;font-size:11px;
  padding:0;line-height:1;flex:none}
.stmt-th-filter-btn:hover,.stmt-th-filter-btn.active{color:var(--cyan)}
.stmt-th-filter-box{display:none;position:absolute;top:100%;left:0;z-index:20;margin-top:2px;
  background:var(--surface2);border:1px solid var(--cyan);border-radius:5px;padding:5px;box-shadow:0 4px 12px #0009}
.stmt-th-filter-box.open{display:block}
.stmt-th-filter-box input{width:120px;background:var(--bg);border:1px solid var(--border);color:var(--fg);
  border-radius:4px;padding:4px 6px;font-size:11px;text-transform:none;font-weight:normal}
.stmt-table td{padding:7px 10px;border-bottom:1px solid var(--border)}
.stmt-badge{display:inline-block;padding:2px 9px;border-radius:10px;font-size:11px;font-weight:bold;white-space:nowrap}
.stmt-badge.match{background:#3fb95022;color:var(--green)}
.stmt-badge.amount_diff,.stmt-badge.date_diff{background:#e3b34122;color:var(--yellow)}
.stmt-badge.missing_sap,.stmt-badge.missing_basware,.stmt-badge.missing_statement,.stmt-badge.duplicate{background:#f8514922;color:var(--red)}
.stmt-diff-nonzero{color:var(--red);font-weight:bold}
.stmt-overdue{display:inline-block;padding:2px 8px;border-radius:10px;font-size:11px;font-weight:bold;white-space:nowrap}
.stmt-overdue.sev-low{background:#e3b34122;color:var(--yellow)}
.stmt-overdue.sev-med{background:#ffa65722;color:var(--orange)}
.stmt-overdue.sev-high{background:#f8514922;color:var(--red)}
.stmt-upload-area{background:var(--surface2);border:1px dashed var(--border);border-radius:8px;
  padding:40px 20px;text-align:center;color:var(--muted)}

.print-only{display:none}
.print-heading{font-size:15px;font-weight:bold;margin-bottom:12px}
@media print{
  .topbar,.layout,.modal-backdrop,.full-page{display:none !important}
  .print-only{display:block !important}
  body{background:#fff;color:#000}
  .print-heading{color:#000}
  .section{background:#fff;border:1px solid #ccc;margin-bottom:12px}
  #printArea{padding:0}
  .print-day + .print-day{page-break-before:always}
  th,td{color:#000;border-bottom:1px solid #ccc}
  .stat-card{background:#f7f7f7;border:1px solid #ccc}
  .stat-card .val{color:#111}
  .app-bar-wrap{background:#eee}
  .timeline{background:#eee}
  a[href]::after{content:none}
  .print-crit-item{border-bottom:1px solid #ccc;padding:8px 0;color:#000}
  .print-crit-sev{font-weight:bold;text-transform:uppercase;font-size:10px}
  .print-crit-sev.sev-high{color:#b91c1c}
  .print-crit-sev.sev-medium{color:#92650c}
  .print-crit-sev.sev-low{color:#0969da}
  .print-crit-note{font-size:12px;margin-top:2px}
  .print-crit-link{font-size:11px;color:#333}
}
</style>
</head>
<body>
<div class="topbar">
  <h1>📊 Activity Dashboard</h1>
  <div class="search-wrap">
    <input id="searchBox" type="text" placeholder="Search everything you've worked on (invoice #, case ID, app, document...)" autocomplete="off">
  </div>
  <div class="due-wrap">
    <div id="dueAlert" class="due-alert" onclick="toggleDueDropdown()"></div>
    <div id="dueDropdown" class="due-dropdown"></div>
  </div>
</div>
<div class="layout" id="layoutView">
  <div class="cal-panel">
    <div class="cal-nav">
      <button onclick="shiftMonth(-1)">◀</button>
      <div class="cal-title" id="calTitle"></div>
      <button onclick="shiftMonth(1)">▶</button>
    </div>
    <div class="cal-grid" id="calDow"></div>
    <div class="cal-grid" id="calGrid" style="margin-top:4px"></div>
    <div class="cal-legend">Underline = the day has records. Click any day to view it.</div>

    <div class="notes-panel">
      <div class="notes-hdr">
        <h2>General Notes</h2>
        <button class="btn" onclick="toggleNoteForm(true)">+ Add</button>
      </div>
      <div id="noteForm" class="note-form" style="display:none">
        <div id="nfEditingLabel" style="display:none;color:var(--cyan);font-size:11px;font-weight:bold">Editing note</div>
        <input type="text" id="nfSubject" placeholder="Subject (short headline)…">
        <textarea id="nfText" placeholder="Note details…"></textarea>
        <label><input type="checkbox" id="nfHasDay" onchange="onNfHasDayChange()"> Attach to a specific day</label>
        <input type="date" id="nfDay" style="display:none">
        <div class="imp-row">
          Importance:
          <button type="button" class="imp-btn" data-imp="low" onclick="setImportance('low')">Low</button>
          <button type="button" class="imp-btn active" data-imp="medium" onclick="setImportance('medium')">Medium</button>
          <button type="button" class="imp-btn" data-imp="high" onclick="setImportance('high')">High</button>
        </div>
        <label><input type="checkbox" id="nfHasReminder" onchange="onNfHasReminderChange()"> Remind me (needs action)</label>
        <div id="nfReminderFields" class="nf-reminder-fields" style="display:none">
          <input type="date" id="nfRemindDate">
          <select id="nfRemindScope">
            <option value="day">Remind starting that day</option>
            <option value="week">Remind starting that week</option>
            <option value="month">Remind starting that month</option>
          </select>
        </div>
        <label><input type="checkbox" id="nfCopyToCritical"> Also save a copy to Critical Statements</label>
        <label><input type="checkbox" id="nfCopyToEscalation"> Also save a copy to Escalations</label>
        <div class="note-form-actions">
          <button class="btn" id="nfSaveBtn" onclick="saveGeneralNote()">Save</button>
          <button class="btn" onclick="toggleNoteForm(false)">Cancel</button>
        </div>
      </div>
      <div id="generalNotesList"></div>
    </div>
  </div>
  <div class="main" id="main"></div>
</div>
<div id="printArea" class="print-only"></div>
<div id="toast"></div>

<div id="criticalPage" class="full-page">
  <div class="full-page-hdr">
    <h1>🚨 Critical Statements</h1>
    <div class="actions">
      <input type="text" id="criticalSearchBox" class="sticky-search" placeholder="Search statements…" oninput="onCriticalSearchInput()">
      <button class="btn" onclick="toggleCriticalForm(true)">+ Add</button>
      <button class="btn" onclick="exportCriticalList()">🖨 Export List</button>
      <button class="btn" onclick="closeCriticalPanel()">← Back</button>
    </div>
  </div>
  <div class="modal-sub">Invoices, statements, and anything else you don't want to hunt for again. Stores a note and a path/link — not a copy of the file.</div>
  <div class="crit-toolbar">
    <label style="font-size:12px;color:var(--muted);display:flex;align-items:center;gap:5px">
      <input type="checkbox" id="critShowResolved" onchange="loadCriticalItems()"> Show resolved
    </label>
  </div>
  <div id="critForm" class="crit-form">
    <div id="critEditingLabel" style="display:none;color:var(--cyan);font-size:11px;font-weight:bold;margin-bottom:6px">Editing item</div>
    <input type="text" id="critTitle" placeholder="Title (e.g. Invoice #4521 — amount mismatch)…">
    <textarea id="critNote" placeholder="Note / details…"></textarea>
    <input type="text" id="critLink" placeholder="Path or link (network path, SharePoint URL, etc.) — optional">
    <div class="imp-row">
      Severity:
      <button type="button" class="imp-btn" data-sev="low" onclick="setCriticalSeverity('low')">Low</button>
      <button type="button" class="imp-btn active" data-sev="medium" onclick="setCriticalSeverity('medium')">Medium</button>
      <button type="button" class="imp-btn" data-sev="high" onclick="setCriticalSeverity('high')">High</button>
    </div>
    <label><input type="checkbox" id="critCopyToGeneral" onchange="onCritCopyToGeneralChange()"> Also save a copy to General Notes</label>
    <div id="critCopyDayRow" style="display:none;margin-bottom:8px">
      <label style="display:flex;align-items:center;gap:6px;font-size:12px;color:var(--muted)">
        <input type="checkbox" id="critCopyHasDay" onchange="onCritCopyHasDayChange()"> Attach to a specific day
      </label>
      <input type="date" id="critCopyDay" style="display:none">
    </div>
    <div class="note-form-actions">
      <button class="btn" id="critSaveBtn" onclick="saveCriticalItem()">Save</button>
      <button class="btn" onclick="toggleCriticalForm(false)">Cancel</button>
    </div>
  </div>
  <div id="criticalList"></div>
</div>

<div id="escalationPage" class="full-page">
  <div class="full-page-hdr">
    <h1>📣 Escalations</h1>
    <div class="actions">
      <input type="text" id="escSearchBox" class="sticky-search" placeholder="Search escalations…" oninput="onEscalationSearchInput()">
      <button class="btn" onclick="toggleEscalationForm(true)">+ Add</button>
      <button class="btn" onclick="toggleEscalationKeywords()">⚙ Keywords</button>
      <button class="btn" onclick="exportEscalationList()">🖨 Export List</button>
      <button class="btn" onclick="closeEscalationPanel()">← Back</button>
    </div>
  </div>
  <div class="modal-sub">Items escalated to someone else — who/what it is, a note, and a path/link — so you don't lose track while waiting on a response.</div>
  <div id="escKwPanel" class="crit-form">
    <label><input type="checkbox" id="escAutoCapture" onchange="setEscalationAutoCapture()"> Auto-add an Escalation note when an Outlook email subject contains one of these keywords</label>
    <div id="escKwList" class="esc-kw-list"></div>
    <div style="display:flex;gap:6px">
      <input type="text" id="escKwInput" style="flex:1;margin-bottom:0" placeholder="Add a keyword or phrase…" onkeydown="if(event.key==='Enter')addEscalationKeyword()">
      <button class="btn" onclick="addEscalationKeyword()">Add</button>
    </div>
  </div>
  <div class="crit-toolbar">
    <label style="font-size:12px;color:var(--muted);display:flex;align-items:center;gap:5px">
      <input type="checkbox" id="escShowResolved" onchange="loadEscalations()"> Show resolved
    </label>
  </div>
  <div id="escForm" class="crit-form">
    <div id="escEditingLabel" style="display:none;color:var(--cyan);font-size:11px;font-weight:bold;margin-bottom:6px">Editing item</div>
    <input type="text" id="escTitle" placeholder="Title (e.g. Invoice #4521 — escalated to AP team)…">
    <textarea id="escNote" placeholder="Note / details…"></textarea>
    <input type="text" id="escLink" placeholder="Path or link (network path, SharePoint URL, etc.) — optional">
    <div class="imp-row">
      Severity:
      <button type="button" class="imp-btn" data-sev="low" onclick="setEscalationSeverity('low')">Low</button>
      <button type="button" class="imp-btn active" data-sev="medium" onclick="setEscalationSeverity('medium')">Medium</button>
      <button type="button" class="imp-btn" data-sev="high" onclick="setEscalationSeverity('high')">High</button>
    </div>
    <div class="note-form-actions">
      <button class="btn" id="escSaveBtn" onclick="saveEscalation()">Save</button>
      <button class="btn" onclick="toggleEscalationForm(false)">Cancel</button>
    </div>
  </div>
  <div id="escalationList"></div>
</div>

<div id="boxPage" class="full-page">
  <div class="full-page-hdr">
    <div style="display:flex;align-items:center;gap:8px;min-width:0">
      <h1 id="boxPageTitle">📦</h1>
      <input type="text" id="boxRenameInput" maxlength="80" style="display:none;font-size:17px;padding:5px 8px;background:var(--bg);color:var(--fg);border:1px solid var(--cyan);border-radius:6px"
             onkeydown="if(event.key==='Enter')saveBoxRename();if(event.key==='Escape')toggleBoxRename(false)">
    </div>
    <div class="actions">
      <input type="text" id="boxSearchBox" class="sticky-search" placeholder="Search this box…" oninput="renderBoxNotes()">
      <button class="btn" onclick="openNewNote(currentBoxId, 'box:' + currentBoxId)">+ Add note</button>
      <button class="btn" onclick="toggleBoxRename(true)">✎ Rename</button>
      <button class="btn" id="boxDeleteBtn" onclick="deleteBox()">🗑 Delete box</button>
      <button class="btn" onclick="closeBoxPage()">← Back</button>
    </div>
  </div>
  <div class="modal-sub">Click a note to read it in full. Drag a note onto another box (or onto Sticky Notes) to move it.</div>
  <div id="boxStripPage"></div>
  <div id="boxNotes" class="sticky-wall"></div>
</div>

<div id="notePage" class="full-page">
  <div class="full-page-hdr">
    <h1 id="npHeading">Note</h1>
    <div class="actions">
      <button class="btn" id="npEditBtn" onclick="npStartEdit()">✎ Edit</button>
      <button class="btn" id="npDeleteBtn" onclick="npDelete()">🗑 Delete</button>
      <button class="btn" onclick="closeNotePage()">← Back</button>
    </div>
  </div>
  <div id="npView"></div>
  <div id="npForm" class="crit-form" style="max-width:780px">
    <input type="text" id="npTitle" maxlength="200" placeholder="Title — a short headline for a long note…">
    <textarea id="npText" style="min-height:260px" placeholder="Note…"></textarea>
    <div style="display:flex;align-items:center;gap:10px;margin-bottom:8px;flex-wrap:wrap">
      <label style="display:flex;align-items:center;gap:6px;font-size:12px;color:var(--muted)">
        <input type="checkbox" id="npHasDay" onchange="npDayToggle()"> Attach to a specific day
      </label>
      <input type="date" id="npDay" style="display:none">
      <span style="flex:1"></span>
      <input type="color" id="npColor" value="#e3b341">
    </div>
    <div style="margin-bottom:10px;font-size:12px;color:var(--muted)">Keep it in:
      <select id="npBox" style="background:var(--bg);color:var(--fg);border:1px solid var(--border);border-radius:5px;padding:4px 6px"></select>
    </div>
    <div class="note-form-actions">
      <button class="btn" onclick="npSave()">Save</button>
      <button class="btn" onclick="npCancel()">Cancel</button>
    </div>
  </div>
</div>

<div id="stickyPage" class="full-page">
  <div class="full-page-hdr">
    <h1>📌 Sticky Notes</h1>
    <div class="actions">
      <input type="text" id="stickySearchBox" class="sticky-search" placeholder="Search notes…" oninput="onStickySearchInput()">
      <button class="btn" onclick="toggleStickyForm(true)">+ Add</button>
      <button class="btn" onclick="closeStickyPanel()">← Back</button>
    </div>
  </div>
  <div class="modal-sub">Quick freeform notes, separate from General Notes — optionally pin one to a specific day, in any color.</div>
  <div id="stickyForm" class="crit-form">
    <div id="stickyEditingLabel" style="display:none;color:var(--cyan);font-size:11px;font-weight:bold;margin-bottom:6px">Editing note</div>
    <input type="text" id="stickyTitle" maxlength="200" placeholder="Title (optional — handy for a long note)…">
    <textarea id="stickyText" placeholder="Note…"></textarea>
    <div style="display:flex;align-items:center;gap:10px;margin-bottom:8px;flex-wrap:wrap">
      <label style="display:flex;align-items:center;gap:6px;font-size:12px;color:var(--muted)">
        <input type="checkbox" id="stickyHasDay" onchange="onStickyHasDayChange()"> Attach to a specific day
      </label>
      <input type="date" id="stickyDay" style="display:none">
      <span style="flex:1"></span>
      <input type="color" id="stickyColor" value="#e3b341">
    </div>
    <label><input type="checkbox" id="stickyCopyToCritical" onchange="onStickyCopyToCriticalChange()"> Also save a copy to Critical Statements</label>
    <div id="stickyCopySeverityRow" class="imp-row" style="display:none">
      Severity:
      <button type="button" class="imp-btn" data-sev="low" onclick="setStickyCopySeverity('low')">Low</button>
      <button type="button" class="imp-btn active" data-sev="medium" onclick="setStickyCopySeverity('medium')">Medium</button>
      <button type="button" class="imp-btn" data-sev="high" onclick="setStickyCopySeverity('high')">High</button>
    </div>
    <div class="note-form-actions">
      <button class="btn" id="stickySaveBtn" onclick="saveStickyNote()">Save</button>
      <button class="btn" onclick="toggleStickyForm(false)">Cancel</button>
    </div>
  </div>
  <div id="boxStripSticky"></div>
  <div id="stickyWall" class="sticky-wall" ondragover="event.preventDefault()" ondrop="onStickyWallDrop(event)"></div>
</div>

<div id="worklogPage" class="full-page">
  <div class="full-page-hdr">
    <h1>📈 Work Log</h1>
    <div class="actions">
      <input type="text" id="wlSearchBox" class="sticky-search" placeholder="Search entries…" oninput="onWorkLogSearchInput()">
      <button class="btn" onclick="toggleWorkLogForm(true)">+ Add</button>
      <button class="btn" onclick="closeWorkLogPanel()">← Back</button>
    </div>
  </div>
  <div class="modal-sub">Track what you worked on — invoices, statements, anything you count — and see volume by day, week, or month.</div>
  <div class="crit-toolbar">
    <div class="scope-tabs">
      <button type="button" class="scope-btn active" data-scope="day" onclick="setWorkLogScope('day')">Day</button>
      <button type="button" class="scope-btn" data-scope="week" onclick="setWorkLogScope('week')">Week</button>
      <button type="button" class="scope-btn" data-scope="month" onclick="setWorkLogScope('month')">Month</button>
    </div>
  </div>
  <div id="wlForm" class="crit-form">
    <div id="wlEditingLabel" style="display:none;color:var(--cyan);font-size:11px;font-weight:bold;margin-bottom:6px">Editing entry</div>
    <div class="form-row">
      <input type="text" id="wlCategory" list="wlCategoryList" placeholder="What (e.g. Invoice)…">
      <input type="number" id="wlCount" min="1" value="1" style="max-width:80px">
      <input type="date" id="wlDate" style="max-width:150px">
    </div>
    <datalist id="wlCategoryList"></datalist>
    <input type="text" id="wlNote" placeholder="Note — optional">
    <div class="note-form-actions">
      <button class="btn" id="wlSaveBtn" onclick="saveWorkLogEntry()">Save</button>
      <button class="btn" onclick="toggleWorkLogForm(false)">Cancel</button>
    </div>
  </div>
  <div class="stat-grid" id="wlStats"></div>
  <div class="wl-chart-wrap">
    <div id="wlChart"></div>
    <div id="wlLegend" class="wl-legend"></div>
  </div>
  <div id="wlEntries" class="wl-entries"></div>
</div>
<div id="statementsPage" class="full-page">
  <div class="full-page-hdr">
    <h1>🔍 Check Statements</h1>
    <div class="actions">
      <input type="file" id="stmtFileInput" accept=".xlsx" style="display:none" onchange="onStatementsFileChosen(event)">
      <button class="btn" onclick="document.getElementById('stmtFileInput').click()">📁 Upload Statement File</button>
      <button class="btn" id="stmtExportBtn" onclick="exportStatementsReport()" style="display:none">🖨 Export Report</button>
      <button class="btn" onclick="closeStatementsPanel()">← Back</button>
    </div>
  </div>
  <div class="modal-sub">Upload a workbook with Statement, Basware, and SAP sheets — checks that every Statement invoice's number, date, and amount matches Basware and SAP.</div>

  <div id="stmtEmpty" class="stmt-upload-area">
    <div style="font-size:32px;margin-bottom:8px">📊</div>
    No file uploaded yet. Click "Upload Statement File" and pick an .xlsx with Statement / Basware / SAP sheets.
  </div>

  <div id="stmtResults" style="display:none">
    <div class="stat-grid" id="stmtStats"></div>
    <div class="stmt-funnel" id="stmtFunnel"></div>
    <div class="stmt-legend" id="stmtLegend"></div>
    <div class="stmt-slicers" id="stmtSlicers"></div>
    <div class="stmt-table-wrap">
      <table class="stmt-table">
        <thead id="stmtTableHead"></thead>
        <tbody id="stmtTableBody"></tbody>
      </table>
    </div>
  </div>
</div>

<div id="wlTooltip" class="wl-tooltip"></div>

<script>
const state = { year: null, month: null, selected: null, searchTerm: "", reminders: [], editingReminderId: null, stickyNotes: [], boxes: [] };
const today = new Date();
let currentImportance = 'medium';

// Hours worked are deliberately not shown anywhere (the dashboard gets shown to
// colleagues). Set to true to bring back the stat cards, timeline, time-by-app,
// durations and calendar bars.
const SHOW_TIME_TRACKING = false;
const DETAIL_COLS = SHOW_TIME_TRACKING ? 5 : 4;

function fmtDur(sec){
  sec = Math.round(sec);
  const h = Math.floor(sec/3600), m = Math.floor((sec%3600)/60), s = sec%60;
  if (h) return `${h}h ${String(m).padStart(2,'0')}m`;
  if (m) return `${m}m ${String(s).padStart(2,'0')}s`;
  return `${s}s`;
}
function esc(s){
  return (s ?? "").replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
}
function hl(s, q){
  const safe = esc(s);
  const term = (q || '').trim();
  if (!term) return safe;
  const re = new RegExp(esc(term).replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'ig');
  return safe.replace(re, m => `<mark class="sr-hl">${m}</mark>`);
}
function toast(msg){
  const t = document.getElementById('toast');
  t.textContent = msg; t.style.display = 'block';
  clearTimeout(toast._h);
  toast._h = setTimeout(() => t.style.display = 'none', 2500);
}
function toISODate(y,m,d){
  return `${y}-${String(m).padStart(2,'0')}-${String(d).padStart(2,'0')}`;
}

// ── Calendar ─────────────────────────────────────────────────────────────
function shiftMonth(delta){
  let m = state.month + delta, y = state.year;
  if (m < 1){ m = 12; y--; } else if (m > 12){ m = 1; y++; }
  loadCalendar(y, m);
}

async function loadCalendar(year, month){
  state.year = year; state.month = month;
  const dow = document.getElementById('calDow');
  if (!dow.childElementCount){
    dow.innerHTML = ['S','M','T','W','T','F','S'].map(d => `<div class="cal-dow">${d}</div>`).join('');
  }
  document.getElementById('calTitle').textContent =
    new Date(year, month-1, 1).toLocaleString('en-US', {month:'long', year:'numeric'});

  const res = await fetch(`/api/calendar?year=${year}&month=${month}`);
  const data = await res.json();
  const days = data.days || {};
  const maxSec = Math.max(1, ...Object.values(days));

  const firstDow = new Date(year, month-1, 1).getDay();
  const numDays = new Date(year, month, 0).getDate();
  const grid = document.getElementById('calGrid');
  let html = '';
  for (let i=0;i<firstDow;i++) html += `<div class="cal-day empty"></div>`;
  for (let d=1; d<=numDays; d++){
    const iso = toISODate(year, month, d);
    const sec = days[iso] || 0;
    const isToday = iso === toISODate(today.getFullYear(), today.getMonth()+1, today.getDate());
    const isSel = iso === state.selected;
    // Hours hidden: every day with records gets the same full underline, so it
    // says only that the day has data, never how long was worked.
    const barOpacity = !sec ? 0 : (SHOW_TIME_TRACKING ? 0.25 + 0.75 * (sec/maxSec) : 1);
    html += `<div class="cal-day${isToday?' today':''}${isSel?' selected':''}" onclick="selectDay('${iso}')">
        <div class="cal-day-num">${d}</div>
        <div class="cal-day-bar" style="opacity:${barOpacity}"></div>
      </div>`;
  }
  grid.innerHTML = html;
  if (SHOW_TIME_TRACKING){
    document.querySelector('.cal-legend').textContent = 'Bar under a day = time tracked that day. Click any day to view it.';
  }
}

function selectDay(iso){
  state.selected = iso;
  loadCalendar(state.year, state.month);
  loadDay(iso);
}

// ── Day detail ───────────────────────────────────────────────────────────

function groupTitlesByApp(topTitles){
  const map = new Map();
  for (const t of topTitles){
    if (!map.has(t.app)) map.set(t.app, {app: t.app, color: t.color, total: 0, items: []});
    const g = map.get(t.app);
    g.total += t.duration;
    g.items.push(t);
  }
  return [...map.values()].sort((a, b) => b.total - a.total);
}

function toggleAppGroup(groupId){
  const rows = document.querySelectorAll('.' + groupId);
  const chevron = document.getElementById('chev-' + groupId);
  const isHidden = rows.length && getComputedStyle(rows[0]).display === 'none';
  rows.forEach(r => r.style.display = isHidden ? 'table-row' : 'none');
  if (chevron) chevron.textContent = isHidden ? '▼' : '▶';
}

function buildActivityRowsHtml(topTitles, interactive, hl, term, dateLabel){
  if (!topTitles.length) return `<tr><td colspan="${DETAIL_COLS}" class="empty">No activity recorded.</td></tr>`;
  const termLower = (term || '').toLowerCase();
  // With an active search, list only the rows that actually contain it.
  const titles = termLower
    ? topTitles.filter(t => t.title.toLowerCase().includes(termLower) || (t.note || '').toLowerCase().includes(termLower))
    : topTitles;
  if (!titles.length) return `<tr><td colspan="${DETAIL_COLS}" class="empty">Nothing on this day matches "${esc(term)}".</td></tr>`;
  const groups = groupTitlesByApp(titles);

  return groups.map((g, gi) => {
    const groupId = `ag-${gi}`;
    // Start expanded when searching, or in print mode (a printed page
    // shouldn't hide anything behind a click).
    const startExpanded = interactive === false || !!termLower;

    const headerInner = `
      <div style="display:flex;align-items:center;gap:8px">
        ${interactive === false ? '' : `<span class="app-group-chevron" id="chev-${groupId}">${startExpanded ? '▼' : '▶'}</span>`}
        ${termLower && dateLabel ? `<span class="sx-date">${dateLabel}</span>` : ''}
        <span class="chip" style="background:${g.color}22;color:${g.color}">${esc(g.app)}</span>
        <span class="app-group-count">${g.items.length} item${g.items.length > 1 ? 's' : ''}</span>
        <span style="flex:1"></span>
        ${SHOW_TIME_TRACKING ? `<span class="app-group-time">${fmtDur(g.total)}</span>` : ''}
      </div>`;
    const headerRow = interactive === false
      ? `<tr class="app-group-header-row"><td colspan="${DETAIL_COLS}">${headerInner}</td></tr>`
      : `<tr class="app-group-header-row" onclick="toggleAppGroup('${groupId}')"><td colspan="${DETAIL_COLS}">${headerInner}</td></tr>`;

    const itemRows = g.items.map(t => {
      const noteCell = interactive
        ? `<td class="note-cell"><input type="text" class="note-input${termLower && (t.note || '').toLowerCase().includes(termLower) ? ' note-hit' : ''}" data-app="${esc(t.app)}" data-title="${esc(t.title)}" value="${esc(t.note || '')}" placeholder="add a note…"></td>`
        : `<td class="note-cell-print">${t.note ? esc(t.note) : ''}</td>`;
      const style = startExpanded ? '' : ' style="display:none"';
      return `
      <tr class="app-group-item ${groupId}"${style}>
        <td></td>
        <td class="title-cell">${hl(t.title)}</td>
        <td class="sx-time">${visitTimesHtml(t.visits)}</td>
        ${SHOW_TIME_TRACKING ? `<td class="dur-cell">${fmtDur(t.duration)}</td>` : ''}
        ${noteCell}
      </tr>`;
    }).join('');

    return headerRow + itemRows;
  }).join('');
}

// Shared by the day view and the search results view so the buttons are
// always in the same place.
function toolbarButtonsHtml(){
  return `
    <div style="display:flex;gap:6px;flex-wrap:wrap">
      <button class="btn" onclick="openCriticalPanel()">🚨 Critical Statements</button>
      <button class="btn" onclick="openEscalationPanel()">📣 Escalations</button>
      <button class="btn" onclick="openStickyPanel()">📌 Sticky Note</button>
      <button class="btn" onclick="openWorkLogPanel()">📈 Work Log</button>
      <button class="btn" onclick="openStatementsPanel()">🔍 Check Statements</button>
    </div>`;
}

function buildDaySectionHTML(d, interactive){
  const dayStart = Math.floor(new Date(d.date).getTime()/1000);
  let segs = '';
  for (const b of d.blocks){
    const left = ((b.start - dayStart) / 86400 * 100).toFixed(4);
    const width = Math.max(b.duration / 86400 * 100, 0.05).toFixed(4);
    const label = b.idle ? 'Idle' : `${b.app} — ${b.title}`;
    const t1 = new Date(b.start*1000).toTimeString().slice(0,5);
    const t2 = new Date(b.end*1000).toTimeString().slice(0,5);
    segs += `<div class="seg" style="left:${left}%;width:${width}%;background:${b.color}" title="${esc(label)}  •  ${fmtDur(b.duration)}  •  ${t1}–${t2}"></div>`;
  }
  let ticks = '';
  for (let h=0; h<24; h+=2) ticks += `<div class="tick" style="left:${(h/24*100).toFixed(2)}%">${String(h).padStart(2,'0')}:00</div>`;

  let appsHtml = d.top_apps.length ? d.top_apps.map(a => {
    const pct = d.total_active ? (a.duration/d.total_active*100) : 0;
    return `<div class="app-row">
      <div class="app-name">${esc(a.app)}</div>
      <div class="app-bar-wrap"><div class="app-bar" style="width:${pct.toFixed(1)}%;background:${a.color}"></div></div>
      <div class="app-dur">${fmtDur(a.duration)}</div>
    </div>`;
  }).join('') : `<div class="empty">No app usage recorded.</div>`;

  const term = interactive ? state.searchTerm.trim() : '';
  function hl(text){
    if (!term) return esc(text);
    const re = new RegExp('(' + term.replace(/[.*+?^${}()|[\]\\]/g,'\\$&') + ')', 'ig');
    return esc(text).replace(re, '<mark>$1</mark>');
  }

  const rowsHtml = buildActivityRowsHtml(d.top_titles, interactive, hl, term, usDate(d.date));

  const termLc = term.toLowerCase();
  const dayReminders = state.reminders.filter(r => r.day === d.date
    && (!termLc || ((r.subject || '') + ' ' + (r.text || '')).toLowerCase().includes(termLc)));
  const dayRemindersHtml = dayReminders.length
    ? `<div class="day-reminders">${dayReminders.map(r => renderReminderCard(r, true, interactive)).join('')}</div>`
    : '';

  const daySticky = (state.stickyNotes || []).filter(s => s.day === d.date
    && (!termLc || (s.text || '').toLowerCase().includes(termLc)));
  const dayStickyHtml = daySticky.length
    ? `<div class="day-sticky-wrap">${daySticky.map((s, i) => renderStickyCard(s, i, interactive, true, interactive !== false, 'home')).join('')}</div>`
    : '';

  const exportBtns = interactive ? toolbarButtonsHtml() : '';

  // No activity -> no empty table. Day-attached notes are rendered inside this
  // section, so on a day that only has notes they are still shown.
  const activityDetailHtml = d.top_titles.length ? `
    <div class="section">
      <h2>Activity Detail${term ? ` — only "${esc(term)}" · ${usDate(d.date)}` : ''}</h2>
      ${dayRemindersHtml}
      <table>
        <thead><tr><th>App</th><th>Window / Task</th><th>Recorded at</th>${SHOW_TIME_TRACKING ? '<th style="text-align:right">Duration</th>' : ''}<th>Note</th></tr></thead>
        <tbody>${rowsHtml}</tbody>
      </table>
    </div>` : (dayRemindersHtml ? `<div class="section">${dayRemindersHtml}</div>` : '');

  // Plain day view = that day's notes (activity detail is for search results).
  const activityNotes = d.top_titles.filter(t => (t.note || '').trim());
  const activityNotesHtml = activityNotes.length ? `
    <div class="day-reminders">${activityNotes.map(t => `
      <div class="day-reminder imp-low">
        <div class="gn-subject"><span class="chip" style="background:${t.color}22;color:${t.color}">${esc(t.app)}</span> ${esc(t.title)}</div>
        <div class="gn-text">${esc(t.note)}</div>
      </div>`).join('')}
    </div>` : '';
  const notesViewHtml = `
    <div class="section">
      <div style="display:flex;align-items:center;justify-content:space-between;gap:10px;margin-bottom:10px">
        <h2 style="margin:0">Notes — ${usDate(d.date)}</h2>
        <button class="btn" onclick="addNoteForDay()">+ Add note for this day</button>
      </div>
      ${dayRemindersHtml}
      ${activityNotesHtml}
      ${(!dayRemindersHtml && !activityNotesHtml && !dayStickyHtml) ? '<div class="gn-empty">No notes for this day.</div>' : ''}
    </div>`;
  const mainSectionHtml = (interactive && !term) ? notesViewHtml : activityDetailHtml;

  const timeSectionsHtml = SHOW_TIME_TRACKING ? `
    <div class="stat-grid">
      <div class="stat-card"><div class="val">${d.total_active_str}</div><div class="lbl">Active time</div></div>
      <div class="stat-card"><div class="val">${d.total_idle_str}</div><div class="lbl">Idle time</div></div>
      <div class="stat-card"><div class="val">${d.app_count}</div><div class="lbl">Apps used</div></div>
      <div class="stat-card"><div class="val">${d.longest_str}</div><div class="lbl">Longest session</div></div>
    </div>
    <div class="section">
      <h2>Daily Timeline</h2>
      <div class="timeline">${segs || ''}</div>
      <div class="ticks">${ticks}</div>
    </div>
    <div class="section">
      <h2>Time by App</h2>
      ${appsHtml}
    </div>` : '';

  return `
    <div class="day-hdr">
      <div style="display:flex;align-items:center;gap:12px;flex-wrap:wrap">
        <h1>${d.date_str}</h1>
        ${term ? `<button class="btn" onclick="runSearch(state.searchTerm)">← All results for "${esc(term)}"</button>` : ''}
      </div>
      ${exportBtns}
    </div>
    ${interactive ? '<div id="boxStrip"></div>' : ''}
    ${dayStickyHtml}
    ${timeSectionsHtml}
    ${mainSectionHtml}
  `;
}

async function loadDay(iso){
  const main = document.getElementById('main');
  state.dayData = null;
  main.innerHTML = `<div class="empty">Loading ${iso}…</div>`;
  const res = await fetch(`/api/day?date=${iso}`);
  const d = await res.json();
  state.dayData = d;
  main.innerHTML = buildDaySectionHTML(d, true);
  renderBoxStrips();
}

function rerenderDay(){
  if (state.dayData){
    document.getElementById('main').innerHTML = buildDaySectionHTML(state.dayData, true);
    renderBoxStrips();
  }
}

// ── Notes ────────────────────────────────────────────────────────────────
document.getElementById('main').addEventListener('focusout', (e) => {
  if (e.target.classList && e.target.classList.contains('note-input')){
    saveNote(e.target.dataset.app, e.target.dataset.title, e.target.value);
  }
});
document.getElementById('main').addEventListener('keydown', (e) => {
  if (e.target.classList && e.target.classList.contains('note-input') && e.key === 'Enter'){
    e.target.blur();
  }
});

async function saveNote(app, title, note){
  try {
    await fetch('/api/note', {
      method: 'POST',
      headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({date: state.selected, app, title, note}),
    });
    toast('Note saved');
  } catch(e){
    toast('Could not save note — ' + e);
  }
}

// ── Reminders (day-attached or general notes, with due alerts) ────────────

function reminderMeta(r){
  const parts = [];
  if (r.remind_date && r.remind_scope){
    parts.push(`remind from ${r.remind_date} (${r.remind_scope})`);
  }
  if (r.dismissed) parts.push('done');
  else if (r.due) parts.push('DUE');
  return parts.join(' • ');
}

function reminderLabel(r){
  return (r.subject && r.subject.trim()) ? r.subject : (r.text || '(no subject)');
}

function renderReminderCard(r, big, interactive){
  const cls = big ? 'day-reminder' : 'gn-item';
  const dueCls = (r.due && !r.dismissed) ? ' due' : '';
  const dismissedCls = r.dismissed ? ' dismissed' : '';
  const subjectHtml = r.subject ? `<div class="gn-subject">${esc(r.subject)}</div>` : '';
  const textHtml = r.text ? `<div class="gn-text">${esc(r.text)}</div>` : '';
  const actions = interactive === false ? '' : `
        <span class="gn-actions">
          <button onclick="editReminder(${r.id})">Edit</button>
          ${r.dismissed
            ? `<button onclick="reopenReminder(${r.id})">Reopen</button>`
            : `<button onclick="dismissReminder(${r.id})">Mark done</button>`}
          <button onclick="deleteReminder(${r.id})">Delete</button>
        </span>`;
  return `
    <div class="${cls} imp-${r.importance}${dueCls}${dismissedCls}">
      ${subjectHtml}
      ${textHtml}
      <div class="gn-meta">
        <span>${esc(reminderMeta(r))}</span>
        ${actions}
      </div>
    </div>`;
}

function renderGeneralNotes(){
  const list = document.getElementById('generalNotesList');
  let items = state.reminders.filter(r => !r.day);
  const term = state.searchTerm.trim().toLowerCase();
  if (term){
    items = items.filter(r =>
      (r.subject || '').toLowerCase().includes(term) || (r.text || '').toLowerCase().includes(term));
  }
  list.innerHTML = items.length
    ? items.map(r => renderReminderCard(r, false, true)).join('')
    : `<div class="gn-empty">${term ? 'No matching notes.' : 'No general notes yet.'}</div>`;
}

function renderDueAlert(){
  const due = state.reminders.filter(r => r.due && !r.dismissed);
  const el = document.getElementById('dueAlert');
  if (!due.length){
    el.style.display = 'none';
    document.getElementById('dueDropdown').style.display = 'none';
    return;
  }
  el.style.display = 'flex';
  el.textContent = due.length > 1 ? `⚠ ${due.length} notes need action` : `⚠ 1 note needs action`;
}

function toggleDueDropdown(){
  const dd = document.getElementById('dueDropdown');
  if (dd.style.display === 'block'){ dd.style.display = 'none'; return; }
  const due = state.reminders.filter(r => r.due && !r.dismissed);
  dd.innerHTML = due.length ? due.map(r => `
    <div class="due-item" onclick="jumpToReminder(${r.id})">
      <div class="gn-text">${esc(reminderLabel(r))}</div>
      <div class="gn-meta"><span>${r.day ? 'Day: ' + r.day : 'General'} • ${esc(reminderMeta(r))}</span></div>
    </div>
  `).join('') : `<div class="sr-empty">Nothing due</div>`;
  dd.style.display = 'block';
}

function jumpToReminder(id){
  document.getElementById('dueDropdown').style.display = 'none';
  const r = state.reminders.find(x => x.id === id);
  if (r && r.day){
    const [y, m] = r.day.split('-').map(Number);
    loadCalendar(y, m);
    selectDay(r.day);
  }
}

async function loadReminders(){
  const res = await fetch('/api/reminders');
  const data = await res.json();
  state.reminders = data.reminders;
  renderGeneralNotes();
  renderDueAlert();
}

async function afterReminderChange(){
  await loadReminders();
  if (state.selected) await loadDay(state.selected);
}

// Derives a Critical-Statements title/note pair from a single blob of free
// text (used when copying a note that has no separate subject/title field).
function deriveTitleFromText(text){
  const trimmed = text.trim();
  if (trimmed.length <= 70) return {title: trimmed, note: ''};
  return {title: trimmed.slice(0, 67) + '…', note: trimmed};
}

function toggleNoteForm(show, prefill){
  const f = document.getElementById('noteForm');
  const willShow = show !== undefined ? show : (f.style.display === 'none');
  f.style.display = willShow ? 'flex' : 'none';
  document.getElementById('nfCopyToCritical').checked = false;
  document.getElementById('nfCopyToEscalation').checked = false;
  if (!willShow){
    state.editingReminderId = null;
    return;
  }

  state.editingReminderId = prefill ? prefill.id : null;
  document.getElementById('nfEditingLabel').style.display = prefill ? 'block' : 'none';
  document.getElementById('nfSaveBtn').textContent = prefill ? 'Update Note' : 'Save';

  document.getElementById('nfSubject').value = prefill ? (prefill.subject || '') : '';
  document.getElementById('nfText').value = prefill ? (prefill.text || '') : '';

  const hasDay = prefill ? !!prefill.day : false;
  document.getElementById('nfHasDay').checked = hasDay;
  document.getElementById('nfDay').style.display = hasDay ? 'block' : 'none';
  document.getElementById('nfDay').value = (prefill && prefill.day) || state.selected || todayISO;

  setImportance((prefill && prefill.importance) || 'medium');

  const hasReminder = !!(prefill && prefill.remind_date && prefill.remind_scope);
  document.getElementById('nfHasReminder').checked = hasReminder;
  document.getElementById('nfReminderFields').style.display = hasReminder ? 'flex' : 'none';
  document.getElementById('nfRemindDate').value = (prefill && prefill.remind_date) || state.selected || todayISO;
  document.getElementById('nfRemindScope').value = (prefill && prefill.remind_scope) || 'day';
}

function editReminder(id){
  const r = state.reminders.find(x => x.id === id);
  if (!r) return;
  toggleNoteForm(true, r);
  document.getElementById('noteForm').scrollIntoView({behavior: 'smooth', block: 'center'});
}

function addNoteForDay(){
  toggleNoteForm(true);
  document.getElementById('nfHasDay').checked = true;
  onNfHasDayChange();
  document.getElementById('nfDay').value = state.selected || todayISO;
  document.getElementById('noteForm').scrollIntoView({behavior: 'smooth', block: 'center'});
  document.getElementById('nfSubject').focus();
}

function onNfHasDayChange(){
  document.getElementById('nfDay').style.display =
    document.getElementById('nfHasDay').checked ? 'block' : 'none';
}
function onNfHasReminderChange(){
  document.getElementById('nfReminderFields').style.display =
    document.getElementById('nfHasReminder').checked ? 'flex' : 'none';
}

function setImportance(val){
  currentImportance = val;
  document.querySelectorAll('.imp-btn').forEach(b => b.classList.toggle('active', b.dataset.imp === val));
}

async function saveGeneralNote(){
  const subject = document.getElementById('nfSubject').value.trim();
  const text = document.getElementById('nfText').value.trim();
  if (!subject && !text){ toast('Note is empty'); return; }
  const hasDay = document.getElementById('nfHasDay').checked;
  const day = hasDay ? document.getElementById('nfDay').value : null;
  const hasReminder = document.getElementById('nfHasReminder').checked;
  const remindDate = hasReminder ? document.getElementById('nfRemindDate').value : null;
  const remindScope = hasReminder ? document.getElementById('nfRemindScope').value : null;

  const payload = {subject, text, day, importance: currentImportance, remind_date: remindDate, remind_scope: remindScope};
  const editingId = state.editingReminderId;

  if (editingId){
    await fetch('/api/reminder_update', {
      method: 'POST',
      headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({...payload, id: editingId}),
    });
  } else {
    await fetch('/api/reminder', {
      method: 'POST',
      headers: {'Content-Type': 'application/json'},
      body: JSON.stringify(payload),
    });
  }
  if (document.getElementById('nfCopyToCritical').checked){
    const derived = subject ? {title: subject, note: text} : deriveTitleFromText(text);
    await fetch('/api/critical_create', {
      method: 'POST', headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({title: derived.title, note: derived.note, severity: currentImportance, link: ''}),
    });
  }
  if (document.getElementById('nfCopyToEscalation').checked){
    const derived = subject ? {title: subject, note: text} : deriveTitleFromText(text);
    await fetch('/api/escalation_create', {
      method: 'POST', headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({title: derived.title, note: derived.note, severity: currentImportance, link: ''}),
    });
  }
  toggleNoteForm(false);
  toast(editingId ? 'Note updated' : 'Note saved');
  await afterReminderChange();
}

async function dismissReminder(id){
  await fetch('/api/reminder_dismiss', {
    method: 'POST', headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({id, dismissed: true}),
  });
  await afterReminderChange();
}

async function reopenReminder(id){
  await fetch('/api/reminder_dismiss', {
    method: 'POST', headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({id, dismissed: false}),
  });
  await afterReminderChange();
}

async function deleteReminder(id){
  await fetch('/api/reminder_delete', {
    method: 'POST', headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({id}),
  });
  await afterReminderChange();
}

// ── Critical Statements ──────────────────────────────────────────────────
let currentCriticalSeverity = 'medium';
let criticalItems = [];
let editingCriticalId = null;

async function openCriticalPanel(){
  document.getElementById('stickyPage').classList.remove('open');
  document.getElementById('worklogPage').classList.remove('open');
  document.getElementById('statementsPage').classList.remove('open');
  document.getElementById('escalationPage').classList.remove('open');
  closeBoxPages();
  document.getElementById('layoutView').classList.add('hidden');
  document.getElementById('criticalPage').classList.add('open');
  criticalSearchTerm = '';
  document.getElementById('criticalSearchBox').value = '';
  await loadCriticalItems();
}
function closeCriticalPanel(){
  document.getElementById('criticalPage').classList.remove('open');
  document.getElementById('layoutView').classList.remove('hidden');
  toggleCriticalForm(false);
}

let criticalSearchTerm = '';
function onCriticalSearchInput(){
  criticalSearchTerm = document.getElementById('criticalSearchBox').value.trim().toLowerCase();
  renderCriticalList();
}

async function loadCriticalItems(){
  const all = document.getElementById('critShowResolved').checked ? '?all=1' : '';
  const res = await fetch(`/api/critical${all}`);
  const data = await res.json();
  criticalItems = data.items || [];
  renderCriticalList();
}

function setCriticalSeverity(val){
  currentCriticalSeverity = val;
  document.querySelectorAll('#critForm .imp-btn').forEach(b => b.classList.toggle('active', b.dataset.sev === val));
}

function toggleCriticalForm(show, prefill){
  const form = document.getElementById('critForm');
  form.classList.toggle('open', !!show);
  document.getElementById('critCopyToGeneral').checked = false;
  document.getElementById('critCopyDayRow').style.display = 'none';
  document.getElementById('critCopyHasDay').checked = false;
  document.getElementById('critCopyDay').style.display = 'none';
  if (!show){
    editingCriticalId = null;
    document.getElementById('critTitle').value = '';
    document.getElementById('critNote').value = '';
    document.getElementById('critLink').value = '';
    document.getElementById('critEditingLabel').style.display = 'none';
    document.getElementById('critSaveBtn').textContent = 'Save';
    setCriticalSeverity('medium');
    return;
  }
  editingCriticalId = prefill ? prefill.id : null;
  document.getElementById('critEditingLabel').style.display = prefill ? 'block' : 'none';
  document.getElementById('critSaveBtn').textContent = prefill ? 'Update' : 'Save';
  document.getElementById('critTitle').value = prefill ? prefill.title : '';
  document.getElementById('critNote').value = prefill ? prefill.note : '';
  document.getElementById('critLink').value = prefill ? prefill.link : '';
  setCriticalSeverity(prefill ? prefill.severity : 'medium');
  document.getElementById('critTitle').focus();
}

function editCriticalItem(id){
  const item = criticalItems.find(i => i.id === id);
  if (item) toggleCriticalForm(true, item);
}

function onCritCopyToGeneralChange(){
  document.getElementById('critCopyDayRow').style.display =
    document.getElementById('critCopyToGeneral').checked ? 'block' : 'none';
}
function onCritCopyHasDayChange(){
  const on = document.getElementById('critCopyHasDay').checked;
  const dayInput = document.getElementById('critCopyDay');
  dayInput.style.display = on ? 'inline-block' : 'none';
  if (on && !dayInput.value) dayInput.value = state.selected || todayISO;
}

async function saveCriticalItem(){
  const title = document.getElementById('critTitle').value.trim();
  if (!title){ toast('Title is required'); return; }
  const note = document.getElementById('critNote').value.trim();
  const payload = {
    title,
    note,
    link: document.getElementById('critLink').value.trim(),
    severity: currentCriticalSeverity,
  };
  if (editingCriticalId){
    payload.id = editingCriticalId;
    await fetch('/api/critical_update', {
      method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify(payload),
    });
  } else {
    await fetch('/api/critical_create', {
      method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify(payload),
    });
  }
  if (document.getElementById('critCopyToGeneral').checked){
    const copyDay = document.getElementById('critCopyHasDay').checked
      ? document.getElementById('critCopyDay').value : null;
    await fetch('/api/reminder', {
      method: 'POST', headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({subject: title, text: note, day: copyDay, importance: currentCriticalSeverity}),
    });
    await loadReminders();
  }
  toggleCriticalForm(false);
  await loadCriticalItems();
}

async function setCriticalResolved(id, resolved){
  await fetch('/api/critical_resolve', {
    method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify({id, resolved}),
  });
  await loadCriticalItems();
}

async function deleteCriticalItem(id){
  await fetch('/api/critical_delete', {
    method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify({id}),
  });
  await loadCriticalItems();
}

function isUrl(s){ return /^https?:\/\//i.test(s); }

async function copyCriticalLink(btn, link){
  try {
    await navigator.clipboard.writeText(link);
    const orig = btn.textContent;
    btn.textContent = 'Copied';
    setTimeout(() => btn.textContent = orig, 1200);
  } catch (e){ toast('Could not copy — select and copy manually'); }
}

function renderCriticalList(){
  const wrap = document.getElementById('criticalList');
  if (!criticalItems.length){
    wrap.innerHTML = `<div class="crit-empty">No critical statements yet.</div>`;
    return;
  }
  const term = criticalSearchTerm;
  const visible = term
    ? criticalItems.filter(it => it.title.toLowerCase().includes(term) || it.note.toLowerCase().includes(term) || it.link.toLowerCase().includes(term))
    : criticalItems;
  if (!visible.length){
    wrap.innerHTML = `<div class="crit-empty">No critical statements match "${esc(term)}".</div>`;
    return;
  }
  wrap.innerHTML = visible.map(it => {
    const linkHtml = it.link ? `
      <div class="crit-link-row">
        ${isUrl(it.link) ? `<a class="crit-link" href="${esc(it.link)}" target="_blank" rel="noopener">${esc(it.link)}</a>`
                          : `<span class="crit-link">${esc(it.link)}</span>`}
        <button onclick="copyCriticalLink(this, '${esc(it.link).replace(/'/g, "\\'")}')">Copy</button>
      </div>` : '';
    const when = new Date(it.created_at * 1000).toLocaleDateString();
    return `
      <div class="crit-item sev-${it.severity}${it.resolved ? ' resolved' : ''}">
        <span class="crit-badge sev-${it.severity}">${it.severity}</span>
        <span class="crit-title">${esc(it.title)}</span>
        ${it.note ? `<div class="crit-note">${esc(it.note)}</div>` : ''}
        ${linkHtml}
        <div class="crit-meta">
          <span>Added ${when}${it.resolved ? ' · resolved' : ''}</span>
          <span class="crit-actions">
            <button onclick="editCriticalItem(${it.id})">Edit</button>
            ${it.resolved
              ? `<button onclick="setCriticalResolved(${it.id}, false)">Reopen</button>`
              : `<button onclick="setCriticalResolved(${it.id}, true)">Mark resolved</button>`}
            <button onclick="deleteCriticalItem(${it.id})">Delete</button>
          </span>
        </div>
      </div>`;
  }).join('');
}

function exportCriticalList(){
  if (!criticalItems.length){ toast('Nothing to export'); return; }
  const printArea = document.getElementById('printArea');
  const rows = criticalItems.map(it => `
    <div class="print-crit-item">
      <span class="print-crit-sev sev-${it.severity}">${it.severity}</span>
      <strong>${esc(it.title)}</strong>${it.resolved ? ' (resolved)' : ''}
      ${it.note ? `<div class="print-crit-note">${esc(it.note)}</div>` : ''}
      ${it.link ? `<div class="print-crit-link">${esc(it.link)}</div>` : ''}
    </div>`).join('');
  printArea.innerHTML = `<div class="print-heading">Critical Statements — ${new Date().toLocaleDateString()}</div>${rows}`;
  document.title = `Critical-Statements-${todayISO}`;
  window.print();
}

// ── Escalations ──────────────────────────────────────────────────────────
let currentEscalationSeverity = 'medium';
let escalationItems = [];
let editingEscalationId = null;

async function openEscalationPanel(){
  document.getElementById('stickyPage').classList.remove('open');
  document.getElementById('worklogPage').classList.remove('open');
  document.getElementById('statementsPage').classList.remove('open');
  document.getElementById('criticalPage').classList.remove('open');
  closeBoxPages();
  document.getElementById('layoutView').classList.add('hidden');
  document.getElementById('escalationPage').classList.add('open');
  escalationSearchTerm = '';
  document.getElementById('escSearchBox').value = '';
  await loadEscalations();
}
function closeEscalationPanel(){
  document.getElementById('escalationPage').classList.remove('open');
  document.getElementById('layoutView').classList.remove('hidden');
  document.getElementById('escKwPanel').classList.remove('open');
  toggleEscalationForm(false);
}

async function loadEscalationKeywords(){
  const res = await fetch('/api/escalation_keywords');
  const data = await res.json();
  document.getElementById('escAutoCapture').checked = !!data.autocapture;
  document.getElementById('escKwList').innerHTML = data.keywords.map(k => `
    <span class="esc-kw-chip">${esc(k.keyword)}<button title="Remove" onclick="deleteEscalationKeyword(${k.id})">×</button></span>
  `).join('') || '<span style="color:var(--muted);font-size:12px">No keywords yet.</span>';
}

async function toggleEscalationKeywords(){
  const panel = document.getElementById('escKwPanel');
  const show = !panel.classList.contains('open');
  panel.classList.toggle('open', show);
  if (show){
    await loadEscalationKeywords();
    document.getElementById('escKwInput').focus();
  }
}

async function addEscalationKeyword(){
  const input = document.getElementById('escKwInput');
  const keyword = input.value.trim();
  if (!keyword) return;
  await fetch('/api/escalation_keyword_add', {
    method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify({keyword}),
  });
  input.value = '';
  await loadEscalationKeywords();
}

async function deleteEscalationKeyword(id){
  await fetch('/api/escalation_keyword_delete', {
    method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify({id}),
  });
  await loadEscalationKeywords();
}

async function setEscalationAutoCapture(){
  await fetch('/api/escalation_autocapture', {
    method: 'POST', headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({enabled: document.getElementById('escAutoCapture').checked}),
  });
}

let escalationSearchTerm = '';
function onEscalationSearchInput(){
  escalationSearchTerm = document.getElementById('escSearchBox').value.trim().toLowerCase();
  renderEscalationList();
}

async function loadEscalations(){
  const all = document.getElementById('escShowResolved').checked ? '?all=1' : '';
  const res = await fetch(`/api/escalations${all}`);
  const data = await res.json();
  escalationItems = data.items || [];
  renderEscalationList();
}

// The tracker adds auto-captured notes from another process, so while this
// page is open, quietly re-check and show anything new without a refresh.
async function pollEscalations(){
  if (document.hidden || !document.getElementById('escalationPage').classList.contains('open')) return;
  const all = document.getElementById('escShowResolved').checked ? '?all=1' : '';
  const res = await fetch(`/api/escalations${all}`);
  const items = (await res.json()).items || [];
  if (JSON.stringify(items) === JSON.stringify(escalationItems)) return;
  const known = new Set(escalationItems.map(i => i.id));
  const added = items.filter(i => !known.has(i.id));
  escalationItems = items;
  renderEscalationList();
  if (added.length) toast(`New escalation: ${added[0].title}`);
}
setInterval(() => { pollEscalations().catch(() => {}); }, 4000);
document.addEventListener('visibilitychange', () => { if (!document.hidden) pollEscalations().catch(() => {}); });

function setEscalationSeverity(val){
  currentEscalationSeverity = val;
  document.querySelectorAll('#escForm .imp-btn').forEach(b => b.classList.toggle('active', b.dataset.sev === val));
}

function toggleEscalationForm(show, prefill){
  const form = document.getElementById('escForm');
  form.classList.toggle('open', !!show);
  if (!show){
    editingEscalationId = null;
    document.getElementById('escTitle').value = '';
    document.getElementById('escNote').value = '';
    document.getElementById('escLink').value = '';
    document.getElementById('escEditingLabel').style.display = 'none';
    document.getElementById('escSaveBtn').textContent = 'Save';
    setEscalationSeverity('medium');
    return;
  }
  editingEscalationId = prefill ? prefill.id : null;
  document.getElementById('escEditingLabel').style.display = prefill ? 'block' : 'none';
  document.getElementById('escSaveBtn').textContent = prefill ? 'Update' : 'Save';
  document.getElementById('escTitle').value = prefill ? prefill.title : '';
  document.getElementById('escNote').value = prefill ? prefill.note : '';
  document.getElementById('escLink').value = prefill ? prefill.link : '';
  setEscalationSeverity(prefill ? prefill.severity : 'medium');
  document.getElementById('escTitle').focus();
}

function editEscalation(id){
  const item = escalationItems.find(i => i.id === id);
  if (item) toggleEscalationForm(true, item);
}

async function saveEscalation(){
  const title = document.getElementById('escTitle').value.trim();
  if (!title){ toast('Title is required'); return; }
  const payload = {
    title,
    note: document.getElementById('escNote').value.trim(),
    link: document.getElementById('escLink').value.trim(),
    severity: currentEscalationSeverity,
  };
  if (editingEscalationId){
    payload.id = editingEscalationId;
    await fetch('/api/escalation_update', {
      method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify(payload),
    });
  } else {
    await fetch('/api/escalation_create', {
      method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify(payload),
    });
  }
  toggleEscalationForm(false);
  await loadEscalations();
}

async function setEscalationResolved(id, resolved){
  await fetch('/api/escalation_resolve', {
    method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify({id, resolved}),
  });
  await loadEscalations();
}

async function deleteEscalation(id){
  await fetch('/api/escalation_delete', {
    method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify({id}),
  });
  await loadEscalations();
}

function renderEscalationList(){
  const wrap = document.getElementById('escalationList');
  if (!escalationItems.length){
    wrap.innerHTML = `<div class="crit-empty">No escalations yet.</div>`;
    return;
  }
  const term = escalationSearchTerm;
  const visible = term
    ? escalationItems.filter(it => it.title.toLowerCase().includes(term) || it.note.toLowerCase().includes(term) || it.link.toLowerCase().includes(term))
    : escalationItems;
  if (!visible.length){
    wrap.innerHTML = `<div class="crit-empty">No escalations match "${esc(term)}".</div>`;
    return;
  }
  wrap.innerHTML = visible.map(it => {
    const linkHtml = it.link ? `
      <div class="crit-link-row">
        ${isUrl(it.link) ? `<a class="crit-link" href="${esc(it.link)}" target="_blank" rel="noopener">${esc(it.link)}</a>`
                          : `<span class="crit-link">${esc(it.link)}</span>`}
        <button onclick="copyCriticalLink(this, '${esc(it.link).replace(/'/g, "\\'")}')">Copy</button>
      </div>` : '';
    const when = new Date(it.created_at * 1000).toLocaleDateString();
    return `
      <div class="crit-item sev-${it.severity}${it.resolved ? ' resolved' : ''}">
        <span class="crit-badge sev-${it.severity}">${it.severity}</span>
        <span class="crit-title">${esc(it.title)}</span>
        ${it.note ? `<div class="crit-note">${esc(it.note)}</div>` : ''}
        ${linkHtml}
        <div class="crit-meta">
          <span>Added ${when}${it.resolved ? ' · resolved' : ''}</span>
          <span class="crit-actions">
            <button onclick="editEscalation(${it.id})">Edit</button>
            ${it.resolved
              ? `<button onclick="setEscalationResolved(${it.id}, false)">Reopen</button>`
              : `<button onclick="setEscalationResolved(${it.id}, true)">Mark resolved</button>`}
            <button onclick="deleteEscalation(${it.id})">Delete</button>
          </span>
        </div>
      </div>`;
  }).join('');
}

function exportEscalationList(){
  if (!escalationItems.length){ toast('Nothing to export'); return; }
  const printArea = document.getElementById('printArea');
  const rows = escalationItems.map(it => `
    <div class="print-crit-item">
      <span class="print-crit-sev sev-${it.severity}">${it.severity}</span>
      <strong>${esc(it.title)}</strong>${it.resolved ? ' (resolved)' : ''}
      ${it.note ? `<div class="print-crit-note">${esc(it.note)}</div>` : ''}
      ${it.link ? `<div class="print-crit-link">${esc(it.link)}</div>` : ''}
    </div>`).join('');
  printArea.innerHTML = `<div class="print-heading">Escalations — ${new Date().toLocaleDateString()}</div>${rows}`;
  document.title = `Escalations-${todayISO}`;
  window.print();
}

// ── Sticky Notes ──────────────────────────────────────────────────────────
let editingStickyId = null;

async function loadStickyNotes(){
  const res = await fetch('/api/sticky');
  const data = await res.json();
  state.stickyNotes = data.notes || [];
  renderStickyViews();
}

async function openStickyPanel(){
  document.getElementById('worklogPage').classList.remove('open');
  document.getElementById('criticalPage').classList.remove('open');
  document.getElementById('statementsPage').classList.remove('open');
  document.getElementById('escalationPage').classList.remove('open');
  closeBoxPages();
  document.getElementById('layoutView').classList.add('hidden');
  document.getElementById('stickyPage').classList.add('open');
  stickySearchTerm = '';
  document.getElementById('stickySearchBox').value = '';
  await loadStickyNotes();
}
function closeStickyPanel(){
  document.getElementById('stickyPage').classList.remove('open');
  document.getElementById('layoutView').classList.remove('hidden');
  toggleStickyForm(false);
}

let stickySearchTerm = '';
function onStickySearchInput(){
  stickySearchTerm = document.getElementById('stickySearchBox').value.trim().toLowerCase();
  renderStickyWall();
}

function onStickyHasDayChange(){
  const on = document.getElementById('stickyHasDay').checked;
  const dayInput = document.getElementById('stickyDay');
  dayInput.style.display = on ? 'inline-block' : 'none';
  if (on && !dayInput.value) dayInput.value = state.selected || todayISO;
}

function toggleStickyForm(show, prefill){
  const form = document.getElementById('stickyForm');
  form.classList.toggle('open', !!show);
  document.getElementById('stickyCopyToCritical').checked = false;
  document.getElementById('stickyCopySeverityRow').style.display = 'none';
  setStickyCopySeverity('medium');
  if (!show){
    editingStickyId = null;
    document.getElementById('stickyTitle').value = '';
    document.getElementById('stickyText').value = '';
    document.getElementById('stickyColor').value = '#e3b341';
    document.getElementById('stickyHasDay').checked = false;
    document.getElementById('stickyDay').value = '';
    document.getElementById('stickyDay').style.display = 'none';
    document.getElementById('stickyEditingLabel').style.display = 'none';
    document.getElementById('stickySaveBtn').textContent = 'Save';
    return;
  }
  editingStickyId = prefill ? prefill.id : null;
  document.getElementById('stickyEditingLabel').style.display = prefill ? 'block' : 'none';
  document.getElementById('stickySaveBtn').textContent = prefill ? 'Update' : 'Save';
  document.getElementById('stickyTitle').value = prefill ? (prefill.title || '') : '';
  document.getElementById('stickyText').value = prefill ? prefill.text : '';
  document.getElementById('stickyColor').value = prefill ? prefill.color : '#e3b341';
  document.getElementById('stickyHasDay').checked = !!(prefill && prefill.day);
  document.getElementById('stickyDay').value = (prefill && prefill.day) || '';
  document.getElementById('stickyDay').style.display = (prefill && prefill.day) ? 'inline-block' : 'none';
  document.getElementById('stickyText').focus();
}

function editStickyNote(id){
  const note = state.stickyNotes.find(n => n.id === id);
  if (note) toggleStickyForm(true, note);
}

function onStickyCopyToCriticalChange(){
  document.getElementById('stickyCopySeverityRow').style.display =
    document.getElementById('stickyCopyToCritical').checked ? 'flex' : 'none';
}
let stickyCopySeverity = 'medium';
function setStickyCopySeverity(val){
  stickyCopySeverity = val;
  document.querySelectorAll('#stickyCopySeverityRow .imp-btn').forEach(b => b.classList.toggle('active', b.dataset.sev === val));
}

async function saveStickyNote(){
  const text = document.getElementById('stickyText').value.trim();
  if (!text){ toast('Note text is required'); return; }
  const hasDay = document.getElementById('stickyHasDay').checked;
  const payload = {
    title: document.getElementById('stickyTitle').value.trim(),
    text,
    day: hasDay ? document.getElementById('stickyDay').value : null,
    color: document.getElementById('stickyColor').value,
  };
  if (editingStickyId){
    payload.id = editingStickyId;
    await fetch('/api/sticky_update', {
      method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify(payload),
    });
  } else {
    await fetch('/api/sticky_create', {
      method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify(payload),
    });
  }
  if (document.getElementById('stickyCopyToCritical').checked){
    const derived = payload.title ? {title: payload.title, note: text} : deriveTitleFromText(text);
    await fetch('/api/critical_create', {
      method: 'POST', headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({title: derived.title, note: derived.note, severity: stickyCopySeverity, link: ''}),
    });
  }
  toggleStickyForm(false);
  await refreshNoteViews();
  if (state.selected) await loadDay(state.selected);
}

async function deleteStickyNote(id){
  await fetch('/api/sticky_delete', {
    method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify({id}),
  });
  await refreshNoteViews();
  if (state.selected) await loadDay(state.selected);
}

// Picks black or white text for readability against an arbitrary
// user-chosen background color (relative luminance, WCAG-style).
function pickTextColor(hex){
  const h = (hex || '#e3b341').replace('#', '');
  const r = parseInt(h.substr(0,2), 16) / 255, g = parseInt(h.substr(2,2), 16) / 255, b = parseInt(h.substr(4,2), 16) / 255;
  const lin = c => c <= 0.03928 ? c/12.92 : Math.pow((c+0.055)/1.055, 2.4);
  const lum = 0.2126*lin(r) + 0.7152*lin(g) + 0.0722*lin(b);
  return lum > 0.45 ? '#1a1a1a' : '#f5f5f5';
}

function renderStickyCard(note, index, interactive, small, draggable, origin){
  const rot = ((note.id * 37) % 7) - 3;
  const textColor = pickTextColor(note.color);
  const org = origin || 'sticky';
  const dayHtml = note.day ? `<div class="sticky-day">${esc(note.day)}</div>` : '';
  const actions = interactive === false ? '' : `
    <div class="sticky-actions">
      <button onclick="event.stopPropagation();openNoteView(${note.id}, '${org}', true)">Edit</button>
      <button onclick="event.stopPropagation();deleteStickyNote(${note.id})">Delete</button>
    </div>`;
  const dragAttrs = draggable ? `draggable="true" data-sticky-id="${note.id}"
      ondragstart="onStickyDragStart(event, ${note.id})"
      ondragend="onStickyDragEnd(event)"
      ondragover="onStickyDragOver(event, ${note.id})"
      ondragleave="onStickyDragLeave(event)"
      ondrop="onStickyDrop(event, ${note.id})"` : '';
  const openAttr = interactive === false ? '' : `onclick="openNoteView(${note.id}, '${org}')" title="Click to read the whole note"`;
  // A titled note shows its title and a short description; click opens the full note.
  const titleHtml = note.title ? `<div class="sticky-title">${esc(note.title)}</div>` : '';
  const body = note.title && interactive !== false ? snippet(note.text, '', small ? 90 : 150) : note.text;
  return `
    <div class="sticky-card${small ? ' small' : ''}" style="background:${note.color};color:${textColor};--rot:${rot}deg" ${dragAttrs} ${openAttr}>
      ${dayHtml}
      ${titleHtml}
      <div class="sticky-text${interactive === false ? '' : ' clamp'}">${esc(body)}</div>
      ${actions}
    </div>`;
}

function renderStickyWall(){
  const wrap = document.getElementById('stickyWall');
  const wall = state.stickyNotes.filter(n => n.box_id == null);   // notes in a box live in that box
  if (!wall.length){
    wrap.innerHTML = `<div class="crit-empty">No sticky notes yet.</div>`;
    return;
  }
  const term = stickySearchTerm;
  const visible = term
    ? wall.filter(n => n.text.toLowerCase().includes(term) || (n.title || '').toLowerCase().includes(term) || (n.day && n.day.includes(term)))
    : wall;
  if (!visible.length){
    wrap.innerHTML = `<div class="crit-empty">No sticky notes match "${esc(term)}".</div>`;
    return;
  }
  wrap.innerHTML = visible.map((n, i) => renderStickyCard(n, i, true, false, true, 'sticky')).join('');
}

// ── Sticky note drag-to-reorder — drop a note onto another to place it right
// there, so same-colored/related notes can be grouped together on the wall.
let draggedStickyId = null;

function onStickyDragStart(e, id){
  draggedStickyId = id;
  e.dataTransfer.effectAllowed = 'move';
  e.currentTarget.classList.add('dragging');
}
function onStickyDragEnd(e){
  e.currentTarget.classList.remove('dragging');
  document.querySelectorAll('.sticky-card.drag-over').forEach(el => el.classList.remove('drag-over'));
  draggedStickyId = null;
}
function onStickyDragOver(e, id){
  e.preventDefault();
  e.dataTransfer.dropEffect = 'move';
  if (draggedStickyId !== null && draggedStickyId !== id) e.currentTarget.classList.add('drag-over');
}
function onStickyDragLeave(e){
  e.currentTarget.classList.remove('drag-over');
}
async function onStickyDrop(e, targetId){
  e.preventDefault();
  e.stopPropagation();
  e.currentTarget.classList.remove('drag-over');
  const draggedId = draggedStickyId;
  draggedStickyId = null;
  if (draggedId === null || draggedId === targetId) return;
  const fromIdx = state.stickyNotes.findIndex(n => n.id === draggedId);
  const toIdx = state.stickyNotes.findIndex(n => n.id === targetId);
  if (fromIdx === -1 || toIdx === -1) return;
  const [moved] = state.stickyNotes.splice(fromIdx, 1);
  state.stickyNotes.splice(toIdx, 0, moved);
  renderStickyViews();
  await persistStickyOrder();
}
async function onStickyWallDrop(e){
  e.preventDefault();
  const draggedId = draggedStickyId;
  draggedStickyId = null;
  if (draggedId === null) return;
  const fromIdx = state.stickyNotes.findIndex(n => n.id === draggedId);
  if (fromIdx === -1) return;
  const [moved] = state.stickyNotes.splice(fromIdx, 1);
  state.stickyNotes.push(moved);
  renderStickyViews();
  await persistStickyOrder();
}
async function persistStickyOrder(){
  await fetch('/api/sticky_reorder', {
    method: 'POST', headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({order: state.stickyNotes.map(n => n.id)}),
  });
}

// ── Boxes (titled containers on the home page) and the full note page ──────
const FULL_PAGE_IDS = ['stickyPage', 'worklogPage', 'criticalPage', 'statementsPage', 'escalationPage', 'boxPage', 'notePage'];

function showFullPage(id){
  FULL_PAGE_IDS.forEach(p => document.getElementById(p).classList.remove('open'));
  document.getElementById('layoutView').classList.add('hidden');
  document.getElementById(id).classList.add('open');
}
function closeBoxPages(){
  ['boxPage', 'notePage'].forEach(p => document.getElementById(p).classList.remove('open'));
}
function renderStickyViews(){
  renderStickyWall();
  renderBoxNotes();
}
async function refreshNoteViews(){
  await loadStickyNotes();
  await loadBoxes();
}

async function loadBoxes(){
  const res = await fetch('/api/boxes');
  state.boxes = (await res.json()).boxes || [];
  renderBoxStrips();
}

function boxTileHtml(b, current, big){
  // Big tiles (home page) work as sections: they preview the notes inside.
  let preview = '';
  if (big){
    const notes = (state.stickyNotes || []).filter(n => n.box_id === b.id);
    preview = `<ul class="bt-preview">
      ${notes.slice(0, 5).map(n => `<li>${esc(n.title || snippet(n.text, '', 46))}</li>`).join('')}
      ${notes.length > 5 ? `<li class="more">+${notes.length - 5} more</li>` : ''}
      ${notes.length ? '' : '<li class="more">Empty — drag notes here or open the box to add one</li>'}
    </ul>`;
  }
  const colored = /^#[0-9a-fA-F]{6}$/.test(b.color || '');
  // The picker lives on the home page tiles; clicks on it must not open the box.
  const picker = big ? `
      <div class="bt-color" onclick="event.stopPropagation()">
        ${colored ? `<button class="bt-color-reset" title="Back to the default color"
                       onclick="setBoxColor(${b.id}, '')">↺</button>` : ''}
        <input type="color" title="Change this box's color" value="${colored ? b.color : '#58a6ff'}"
               onchange="setBoxColor(${b.id}, this.value)">
      </div>` : '';
  return `
    <div class="box-tile${current ? ' current' : ''}${big ? ' big' : ''}${colored ? ' colored' : ''}"
         ${colored ? `style="--box-color:${b.color}"` : ''} onclick="openBoxPage(${b.id})"
         ondragover="onBoxDragOver(event)" ondragleave="onBoxDragLeave(event)" ondrop="onBoxDrop(event, ${b.id})">
      ${picker}
      <div class="bt-title">📦 ${esc(b.title)}</div>
      <div class="bt-count">${b.count} note${b.count === 1 ? '' : 's'}</div>
      ${preview}
    </div>`;
}

function renderBoxStrips(){
  const boxes = state.boxes || [];
  const home = document.getElementById('boxStrip');
  if (home){
    home.innerHTML = `<div class="box-strip big">
      ${boxes.map(b => boxTileHtml(b, false, true)).join('')}
      <div class="box-new">
        <input type="text" id="newBoxTitle" maxlength="80" placeholder="New box title…" onkeydown="if(event.key==='Enter')createBox()">
        <button class="btn" onclick="createBox()">+ Add box</button>
      </div>
    </div>`;
  }
  const pageStrip = document.getElementById('boxStripPage');
  if (pageStrip){
    const wallCount = (state.stickyNotes || []).filter(n => n.box_id == null).length;
    pageStrip.innerHTML = `<div class="box-strip">
      <div class="box-tile" onclick="openStickyPanel()"
           ondragover="onBoxDragOver(event)" ondragleave="onBoxDragLeave(event)" ondrop="onBoxDrop(event, null)">
        <div class="bt-title">📌 Sticky Notes</div>
        <div class="bt-count">${wallCount} note${wallCount === 1 ? '' : 's'}</div>
      </div>
      ${boxes.map(b => boxTileHtml(b, b.id === currentBoxId)).join('')}
    </div>`;
  }
  const stickyStrip = document.getElementById('boxStripSticky');
  if (stickyStrip){
    stickyStrip.innerHTML = boxes.length
      ? `<div class="modal-sub" style="margin-bottom:6px">Drag a note onto a box to move it there.</div>
         <div class="box-strip">${boxes.map(b => boxTileHtml(b, false)).join('')}</div>`
      : '';
  }
}

async function setBoxColor(id, color){
  await fetch('/api/box_color', {
    method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify({id, color}),
  });
  await loadBoxes();
}

async function createBox(){
  const input = document.getElementById('newBoxTitle');
  const title = (input.value || '').trim();
  if (!title){ input.focus(); return; }
  await fetch('/api/box_create', {
    method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify({title}),
  });
  await loadBoxes();
  const again = document.getElementById('newBoxTitle');
  if (again) again.focus();
}

// Drag a note onto a box tile (or the Sticky Notes tile) to move it.
function onBoxDragOver(e){
  if (draggedStickyId === null) return;
  e.preventDefault();
  e.dataTransfer.dropEffect = 'move';
  e.currentTarget.classList.add('drag-over');
}
function onBoxDragLeave(e){
  e.currentTarget.classList.remove('drag-over');
}
async function onBoxDrop(e, boxId){
  e.preventDefault();
  e.stopPropagation();
  e.currentTarget.classList.remove('drag-over');
  const id = draggedStickyId;
  draggedStickyId = null;
  if (id === null) return;
  const note = state.stickyNotes.find(n => n.id === id);
  if (!note || (note.box_id ?? null) === boxId) return;
  await moveNoteToBox(id, boxId);
}
async function moveNoteToBox(id, boxId){
  await fetch('/api/sticky_move', {
    method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify({id, box_id: boxId}),
  });
  await refreshNoteViews();
  const box = (state.boxes || []).find(b => b.id === boxId);
  toast(boxId === null ? 'Moved to Sticky Notes' : `Moved to "${box ? box.title : 'box'}"`);
}

// ── Box page ──
let currentBoxId = null;

async function openBoxPage(id){
  currentBoxId = id;
  showFullPage('boxPage');
  document.getElementById('boxSearchBox').value = '';
  toggleBoxRename(false);
  resetBoxDeleteArm();
  await refreshNoteViews();
  renderBoxPage();
}
function closeBoxPage(){
  document.getElementById('boxPage').classList.remove('open');
  document.getElementById('layoutView').classList.remove('hidden');
  currentBoxId = null;
  if (state.selected) loadDay(state.selected);
}
function renderBoxPage(){
  const box = (state.boxes || []).find(b => b.id === currentBoxId);
  if (!box){ closeBoxPage(); return; }
  document.getElementById('boxPageTitle').textContent = '📦 ' + box.title;
  renderBoxStrips();
  renderBoxNotes();
}
function renderBoxNotes(){
  const wrap = document.getElementById('boxNotes');
  if (!wrap || currentBoxId === null) return;
  const term = (document.getElementById('boxSearchBox').value || '').trim().toLowerCase();
  const notes = state.stickyNotes.filter(n => n.box_id === currentBoxId
    && (!term || (n.title || '').toLowerCase().includes(term) || n.text.toLowerCase().includes(term)));
  wrap.innerHTML = notes.length
    ? notes.map((n, i) => renderStickyCard(n, i, true, false, true, 'box:' + currentBoxId)).join('')
    : `<div class="crit-empty">${term ? 'No notes in this box match.' : 'This box is empty. Add a note, or drag one here from Sticky Notes.'}</div>`;
}
function toggleBoxRename(show){
  const input = document.getElementById('boxRenameInput');
  document.getElementById('boxPageTitle').style.display = show ? 'none' : '';
  input.style.display = show ? '' : 'none';
  if (show){
    const box = (state.boxes || []).find(b => b.id === currentBoxId);
    input.value = box ? box.title : '';
    input.focus();
    input.select();
  }
}
async function saveBoxRename(){
  const title = document.getElementById('boxRenameInput').value.trim();
  if (!title){ toast('A box needs a title'); return; }
  await fetch('/api/box_update', {
    method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify({id: currentBoxId, title}),
  });
  await loadBoxes();
  toggleBoxRename(false);
  renderBoxPage();
}
let boxDeleteTimer = null;
function resetBoxDeleteArm(){
  clearTimeout(boxDeleteTimer);
  boxDeleteTimer = null;
  const btn = document.getElementById('boxDeleteBtn');
  if (btn) btn.textContent = '🗑 Delete box';
}
async function deleteBox(){
  const btn = document.getElementById('boxDeleteBtn');
  if (boxDeleteTimer === null){
    btn.textContent = 'Click again to delete (notes go back to Sticky Notes)';
    boxDeleteTimer = setTimeout(resetBoxDeleteArm, 4000);
    return;
  }
  resetBoxDeleteArm();
  await fetch('/api/box_delete', {
    method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify({id: currentBoxId}),
  });
  await refreshNoteViews();
  closeBoxPage();
}

// ── Full note page: read the whole note + details, edit it, move it ──
const np = {id: null, origin: 'sticky', editing: false, boxId: null};

function openNoteView(id, origin, edit){
  const note = state.stickyNotes.find(n => n.id === id);
  if (!note) return;
  Object.assign(np, {id, origin: origin || 'sticky', editing: !!edit, boxId: note.box_id ?? null});
  showFullPage('notePage');
  renderNotePage();
}
function openNewNote(boxId, origin){
  Object.assign(np, {id: null, origin: origin || 'sticky', editing: true, boxId: boxId ?? null});
  showFullPage('notePage');
  renderNotePage();
}
function boxOptionsHtml(selected){
  return `<option value="">📌 Sticky Notes (no box)</option>` +
    (state.boxes || []).map(b => `<option value="${b.id}"${b.id === selected ? ' selected' : ''}>📦 ${esc(b.title)}</option>`).join('');
}
function npDayToggle(){
  const on = document.getElementById('npHasDay').checked;
  const day = document.getElementById('npDay');
  day.style.display = on ? 'inline-block' : 'none';
  if (on && !day.value) day.value = state.selected || todayISO;
}
function renderNotePage(){
  const note = np.id ? state.stickyNotes.find(n => n.id === np.id) : null;
  const view = document.getElementById('npView');
  const form = document.getElementById('npForm');
  document.getElementById('npHeading').textContent = np.id ? ((note && note.title) || 'Note') : 'New note';
  document.getElementById('npEditBtn').style.display = (np.id && !np.editing) ? '' : 'none';
  document.getElementById('npDeleteBtn').style.display = np.id ? '' : 'none';

  if (np.editing){
    view.style.display = 'none';
    form.classList.add('open');
    document.getElementById('npTitle').value = note ? (note.title || '') : '';
    document.getElementById('npText').value = note ? note.text : '';
    document.getElementById('npHasDay').checked = !!(note && note.day);
    document.getElementById('npDay').value = (note && note.day) || '';
    document.getElementById('npDay').style.display = (note && note.day) ? 'inline-block' : 'none';
    document.getElementById('npColor').value = note ? note.color : '#e3b341';
    document.getElementById('npBox').innerHTML = boxOptionsHtml(note ? (note.box_id ?? null) : np.boxId);
    document.getElementById('npTitle').focus();
    return;
  }
  form.classList.remove('open');
  view.style.display = 'block';
  if (!note){ view.innerHTML = ''; return; }
  const box = (state.boxes || []).find(b => b.id === note.box_id);
  const when = ts => new Date(ts * 1000).toLocaleString();
  view.innerHTML = `
    <div class="np-meta">
      <span class="np-chip">${box ? '📦 ' + esc(box.title) : '📌 Sticky Notes'}</span>
      ${note.day ? `<span class="np-chip">📅 ${usDate(note.day)}</span>` : ''}
      <span class="np-chip"><span class="np-swatch" style="background:${note.color}"></span>colour</span>
      <span class="np-chip">Created ${when(note.created_at)}</span>
      <span class="np-chip">Updated ${when(note.updated_at)}</span>
    </div>
    <div class="np-text" style="border-left-color:${note.color}">${esc(note.text)}</div>
    <div class="np-move">Move to:
      <select onchange="npMove(this.value)">${boxOptionsHtml(note.box_id ?? null)}</select>
    </div>`;
}
function npStartEdit(){
  np.editing = true;
  renderNotePage();
}
function npCancel(){
  if (np.id){ np.editing = false; renderNotePage(); }
  else closeNotePage();
}
async function npMove(value){
  await moveNoteToBox(np.id, value === '' ? null : Number(value));
  renderNotePage();
}
async function npSave(){
  const text = document.getElementById('npText').value.trim();
  if (!text){ toast('Note text is required'); return; }
  const payload = {
    title: document.getElementById('npTitle').value.trim(),
    text,
    day: document.getElementById('npHasDay').checked ? document.getElementById('npDay').value : null,
    color: document.getElementById('npColor').value,
    box_id: document.getElementById('npBox').value === '' ? null : Number(document.getElementById('npBox').value),
  };
  const isNew = !np.id;
  if (isNew){
    const res = await fetch('/api/sticky_create', {
      method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify(payload),
    });
    np.id = (await res.json()).id;
  } else {
    payload.id = np.id;
    await fetch('/api/sticky_update', {
      method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify(payload),
    });
  }
  await refreshNoteViews();
  if (isNew){ closeNotePage(); return; }
  np.editing = false;
  renderNotePage();
  toast('Note saved');
}
async function npDelete(){
  if (!np.id) return;
  await fetch('/api/sticky_delete', {
    method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify({id: np.id}),
  });
  np.id = null;
  await refreshNoteViews();
  closeNotePage();
}
function closeNotePage(){
  document.getElementById('notePage').classList.remove('open');
  if (np.origin === 'sticky'){ openStickyPanel(); return; }
  if (np.origin.startsWith('box:')){ openBoxPage(Number(np.origin.slice(4))); return; }
  document.getElementById('layoutView').classList.remove('hidden');
  if (state.searchTerm.trim()) runSearch(state.searchTerm);
  else if (state.selected) loadDay(state.selected);
}

// ── Work Log ─────────────────────────────────────────────────────────────
const WL_PALETTE = ['#3987e5','#d95926','#199e70','#c98500','#d55181','#3fb950','#9085e9','#e66767'];
const WL_OTHER_COLOR = '#8b949e';
const wl = { scope: 'day', entries: [], categories: [], colors: {}, start: '', end: '', editingId: null };

async function openWorkLogPanel(){
  document.getElementById('stickyPage').classList.remove('open');
  document.getElementById('criticalPage').classList.remove('open');
  document.getElementById('statementsPage').classList.remove('open');
  document.getElementById('escalationPage').classList.remove('open');
  closeBoxPages();
  document.getElementById('layoutView').classList.add('hidden');
  document.getElementById('worklogPage').classList.add('open');
  document.getElementById('wlDate').value = state.selected || todayISO;
  wlSearchTerm = '';
  document.getElementById('wlSearchBox').value = '';
  await loadWorkLogData();
}
function closeWorkLogPanel(){
  document.getElementById('worklogPage').classList.remove('open');
  document.getElementById('layoutView').classList.remove('hidden');
  toggleWorkLogForm(false);
}

let wlSearchTerm = '';
function onWorkLogSearchInput(){
  wlSearchTerm = document.getElementById('wlSearchBox').value.trim().toLowerCase();
  renderWorkLogEntries();
}

function setWorkLogScope(scope){
  wl.scope = scope;
  document.querySelectorAll('.scope-btn').forEach(b => b.classList.toggle('active', b.dataset.scope === scope));
  loadWorkLogData();
}

function computeWorkLogRange(){
  const base = new Date((state.selected || todayISO) + 'T00:00:00');
  if (wl.scope === 'week'){
    const dow = (base.getDay() + 6) % 7;
    const monday = new Date(base); monday.setDate(base.getDate() - dow);
    const sunday = new Date(monday); sunday.setDate(monday.getDate() + 6);
    return {
      start: toISODate(monday.getFullYear(), monday.getMonth()+1, monday.getDate()),
      end: toISODate(sunday.getFullYear(), sunday.getMonth()+1, sunday.getDate()),
    };
  }
  if (wl.scope === 'month'){
    const y = state.year || today.getFullYear(), m = state.month || (today.getMonth()+1);
    return { start: toISODate(y, m, 1), end: toISODate(y, m, new Date(y, m, 0).getDate()) };
  }
  const iso = state.selected || todayISO;
  return { start: iso, end: iso };
}

function assignCategoryColors(categories){
  const map = {};
  categories.forEach((c, i) => { map[c.category.toLowerCase()] = i < WL_PALETTE.length ? WL_PALETTE[i] : WL_OTHER_COLOR; });
  return map;
}

async function loadWorkLogData(){
  const range = computeWorkLogRange();
  wl.start = range.start; wl.end = range.end;
  const res = await fetch(`/api/worklog?start=${range.start}&end=${range.end}`);
  const data = await res.json();
  wl.entries = data.entries || [];
  wl.categories = data.categories || [];
  wl.colors = assignCategoryColors(wl.categories);

  const dl = document.getElementById('wlCategoryList');
  dl.innerHTML = wl.categories.map(c => `<option value="${esc(c.category)}">`).join('');

  renderWorkLogStats();
  renderWorkLogChart();
  renderWorkLogEntries();
}

function wlDisplayName(key){
  const hit = wl.entries.find(e => e.category.trim().toLowerCase() === key);
  return hit ? hit.category.trim() : key;
}

function wlAggregateByDate(){
  const byDate = {};
  wl.entries.forEach(e => {
    const key = e.category.trim().toLowerCase();
    byDate[e.date] = byDate[e.date] || {};
    byDate[e.date][key] = (byDate[e.date][key] || 0) + e.count;
  });
  return byDate;
}

function wlAggregateByCategory(){
  const totals = {};
  wl.entries.forEach(e => {
    const key = e.category.trim().toLowerCase();
    totals[key] = (totals[key] || 0) + e.count;
  });
  return totals;
}

function renderWorkLogStats(){
  const el = document.getElementById('wlStats');
  const total = wl.entries.reduce((s, e) => s + e.count, 0);
  const byDate = wlAggregateByDate();
  const byCat = wlAggregateByCategory();
  const catKeys = Object.keys(byCat).sort((a,b) => byCat[b]-byCat[a]);
  const topCat = catKeys.length ? `${wlDisplayName(catKeys[0])} (${byCat[catKeys[0]]})` : '—';

  let cards;
  if (wl.scope === 'day'){
    cards = [
      { val: total, lbl: 'Total today' },
      { val: catKeys.length, lbl: 'Categories' },
      { val: topCat, lbl: 'Top category' },
    ];
  } else {
    const dateKeys = Object.keys(byDate);
    let busiest = '—', busiestN = 0;
    dateKeys.forEach(d => {
      const n = Object.values(byDate[d]).reduce((s,v)=>s+v,0);
      if (n > busiestN){ busiestN = n; busiest = d; }
    });
    cards = [
      { val: total, lbl: wl.scope === 'week' ? 'Total this week' : 'Total this month' },
      { val: busiestN ? `${busiest} (${busiestN})` : '—', lbl: 'Busiest day' },
      { val: topCat, lbl: 'Top category' },
    ];
  }
  el.innerHTML = cards.map(c => `<div class="stat-card"><div class="val">${esc(String(c.val))}</div><div class="lbl">${esc(c.lbl)}</div></div>`).join('');
}

function wlShowTooltip(evt, html){
  const tip = document.getElementById('wlTooltip');
  tip.innerHTML = html;
  tip.style.display = 'block';
  tip.style.left = (evt.clientX + 14) + 'px';
  tip.style.top = (evt.clientY + 14) + 'px';
}
function wlMoveTooltip(evt){
  const tip = document.getElementById('wlTooltip');
  tip.style.left = (evt.clientX + 14) + 'px';
  tip.style.top = (evt.clientY + 14) + 'px';
}
function wlHideTooltip(){
  document.getElementById('wlTooltip').style.display = 'none';
}

function renderWorkLogLegend(keys){
  const el = document.getElementById('wlLegend');
  if (!keys.length){ el.innerHTML = ''; return; }
  el.innerHTML = keys.map(k => `
    <span class="wl-legend-item">
      <span class="wl-legend-swatch" style="background:${wl.colors[k] || WL_OTHER_COLOR}"></span>
      ${esc(wlDisplayName(k))}
    </span>`).join('');
}

function renderWorkLogChart(){
  const chartEl = document.getElementById('wlChart');
  if (!wl.entries.length){
    chartEl.innerHTML = `<div class="wl-empty">Nothing logged for this ${wl.scope === 'day' ? 'day' : wl.scope}.</div>`;
    renderWorkLogLegend([]);
    return;
  }
  if (wl.scope === 'day'){
    renderWorkLogDayChart(chartEl);
  } else {
    renderWorkLogRangeChart(chartEl);
  }
}

function renderWorkLogDayChart(chartEl){
  const byCat = wlAggregateByCategory();
  const keys = Object.keys(byCat).sort((a,b) => byCat[b]-byCat[a]);
  const max = Math.max(...keys.map(k => byCat[k]), 1);
  const rows = keys.map(k => {
    const val = byCat[k];
    const pct = (val / max * 100).toFixed(1);
    const color = wl.colors[k] || WL_OTHER_COLOR;
    return `
      <div style="display:flex;align-items:center;gap:10px;margin-bottom:8px">
        <div style="width:110px;font-size:12px;color:var(--fg);overflow:hidden;text-overflow:ellipsis;white-space:nowrap">${esc(wlDisplayName(k))}</div>
        <div style="flex:1;background:var(--bg);border-radius:3px;height:16px;overflow:hidden">
          <div style="width:${pct}%;height:100%;background:${color};border-radius:3px"></div>
        </div>
        <div style="width:30px;text-align:right;font-size:12px;color:var(--muted)">${val}</div>
      </div>`;
  }).join('');
  chartEl.innerHTML = rows;
  renderWorkLogLegend(keys);
}

function wlDateRangeArray(){
  const out = [];
  let d = new Date(wl.start + 'T00:00:00');
  const end = new Date(wl.end + 'T00:00:00');
  while (d <= end){
    out.push(toISODate(d.getFullYear(), d.getMonth()+1, d.getDate()));
    d.setDate(d.getDate() + 1);
  }
  return out;
}

function renderWorkLogRangeChart(chartEl){
  const byDate = wlAggregateByDate();
  const byCat = wlAggregateByCategory();
  const catKeys = Object.keys(byCat).sort((a,b) => byCat[b]-byCat[a]);
  const dates = wlDateRangeArray();
  const n = dates.length;

  const W = 620, H = 220, padL = 8, padR = 8, padT = 22, padB = 26, gap = 3;
  const plotW = W - padL - padR, plotH = H - padT - padB;
  const barW = Math.max(4, plotW / n - gap);
  const dayMax = Math.max(...dates.map(d => Object.values(byDate[d] || {}).reduce((s,v)=>s+v,0)), 1);
  const scale = plotH / dayMax;
  const baseline = padT + plotH;

  const labelEvery = Math.max(1, Math.ceil(n / (wl.scope === 'week' ? 7 : 8)));
  const wd = ['Mon','Tue','Wed','Thu','Fri','Sat','Sun'];

  let bars = '';
  dates.forEach((d, i) => {
    const x = padL + i * (barW + gap);
    const dayVals = byDate[d] || {};
    let y = baseline;
    const segFont = barW < 14 ? 8 : 9;
    let anySegLabelSkipped = false;
    catKeys.forEach(k => {
      const v = dayVals[k];
      if (!v) return;
      let segH = v * scale;
      y -= segH;
      const segTop = y;
      const segHeight = Math.max(segH - 2, 0);
      const color = wl.colors[k] || WL_OTHER_COLOR;
      bars += `<rect x="${x.toFixed(1)}" y="${segTop.toFixed(1)}" width="${barW.toFixed(1)}" height="${segHeight.toFixed(1)}" rx="2" fill="${color}"
        onmousemove="wlMoveTooltip(event)"
        onmouseenter="wlShowTooltip(event, '${esc(d)}<br>${esc(wlDisplayName(k))}: ${v}')"
        onmouseleave="wlHideTooltip()"></rect>`;
      // Per-segment value, centered in its own colored slice — only when
      // there's room for the digits; short slices still explain themselves
      // via the hover tooltip (and fall back to the bar's total label below).
      if (segHeight >= 14){
        const segLabelY = segTop + segHeight/2 + segFont*0.35;
        bars += `<text x="${(x+barW/2).toFixed(1)}" y="${segLabelY.toFixed(1)}" text-anchor="middle" font-size="${segFont}"
          font-weight="bold" fill="#ffffff" stroke="#00000099" stroke-width="2.5" paint-order="stroke"
          style="pointer-events:none">${v}</text>`;
      } else {
        anySegLabelSkipped = true;
      }
      y -= 2;
    });
    if (!Object.keys(dayVals).length){
      bars += `<rect x="${x.toFixed(1)}" y="${(baseline-2).toFixed(1)}" width="${barW.toFixed(1)}" height="2" rx="1" fill="var(--border)"></rect>`;
    }
    const dayCatCount = Object.keys(dayVals).filter(k => dayVals[k]).length;
    const dayTotal = Object.values(dayVals).reduce((s,v)=>s+v,0);
    // A separate total is only useful when more than one category makes up
    // the bar, or when the lone segment was too short to hold its own label.
    if (dayTotal > 0 && (dayCatCount > 1 || anySegLabelSkipped)){
      const barTop = baseline - dayTotal * scale;
      const labelY = Math.max(barTop - 5, 10);
      const totalFont = barW < 14 ? 8 : 10;
      // Grand total floats just above the bar (never inside a segment) so it
      // never collides with that segment's own value label.
      bars += `<text x="${(x+barW/2).toFixed(1)}" y="${labelY.toFixed(1)}" text-anchor="middle" font-size="${totalFont}"
        font-weight="bold" fill="#ffffff" stroke="#0d1117" stroke-width="3" paint-order="stroke"
        style="pointer-events:none">${dayTotal}</text>`;
    }
    if (i % labelEvery === 0){
      const dt = new Date(d + 'T00:00:00');
      const label = wl.scope === 'week' ? wd[(dt.getDay()+6)%7] : String(dt.getDate());
      bars += `<text x="${(x+barW/2).toFixed(1)}" y="${H-8}" text-anchor="middle" font-size="9" fill="var(--muted)">${label}</text>`;
    }
  });
  bars += `<line x1="${padL}" y1="${baseline}" x2="${W-padR}" y2="${baseline}" stroke="var(--border)" stroke-width="1"></line>`;

  chartEl.innerHTML = `<svg viewBox="0 0 ${W} ${H}" style="width:100%;height:${H}px;display:block">${bars}</svg>`;
  renderWorkLogLegend(catKeys);
}

function renderWorkLogEntries(){
  const el = document.getElementById('wlEntries');
  if (!wl.entries.length){ el.innerHTML = ''; return; }
  const term = wlSearchTerm;
  const visible = term
    ? wl.entries.filter(e => e.category.toLowerCase().includes(term) || (e.note && e.note.toLowerCase().includes(term)))
    : wl.entries;
  if (!visible.length){
    el.innerHTML = `<div class="crit-empty">No entries match "${esc(term)}".</div>`;
    return;
  }
  el.innerHTML = visible.map(e => {
    const color = wl.colors[e.category.trim().toLowerCase()] || WL_OTHER_COLOR;
    return `
      <div class="wl-entry" style="border-left-color:${color}">
        <div class="wl-entry-main">
          <strong>${esc(e.category)}</strong> × ${e.count} — ${esc(e.date)}
          ${e.note ? `<span class="wl-entry-note">${esc(e.note)}</span>` : ''}
        </div>
        <div class="wl-entry-actions">
          <button onclick="editWorkLogEntry(${e.id})">Edit</button>
          <button onclick="deleteWorkLogEntry(${e.id})">Delete</button>
        </div>
      </div>`;
  }).join('');
}

function toggleWorkLogForm(show, prefill){
  const form = document.getElementById('wlForm');
  form.classList.toggle('open', !!show);
  if (!show){
    wl.editingId = null;
    document.getElementById('wlCategory').value = '';
    document.getElementById('wlCount').value = '1';
    document.getElementById('wlDate').value = state.selected || todayISO;
    document.getElementById('wlNote').value = '';
    document.getElementById('wlEditingLabel').style.display = 'none';
    document.getElementById('wlSaveBtn').textContent = 'Save';
    return;
  }
  wl.editingId = prefill ? prefill.id : null;
  document.getElementById('wlEditingLabel').style.display = prefill ? 'block' : 'none';
  document.getElementById('wlSaveBtn').textContent = prefill ? 'Update' : 'Save';
  document.getElementById('wlCategory').value = prefill ? prefill.category : '';
  document.getElementById('wlCount').value = prefill ? prefill.count : '1';
  document.getElementById('wlDate').value = prefill ? prefill.date : (state.selected || todayISO);
  document.getElementById('wlNote').value = prefill ? prefill.note : '';
  document.getElementById('wlCategory').focus();
}

function editWorkLogEntry(id){
  const entry = wl.entries.find(e => e.id === id);
  if (entry) toggleWorkLogForm(true, entry);
}

async function saveWorkLogEntry(){
  const category = document.getElementById('wlCategory').value.trim();
  if (!category){ toast('Enter what you worked on'); return; }
  const payload = {
    category,
    count: parseInt(document.getElementById('wlCount').value, 10) || 1,
    date: document.getElementById('wlDate').value || todayISO,
    note: document.getElementById('wlNote').value.trim(),
  };
  if (wl.editingId){
    payload.id = wl.editingId;
    await fetch('/api/worklog_update', {
      method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify(payload),
    });
  } else {
    await fetch('/api/worklog_create', {
      method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify(payload),
    });
  }
  toggleWorkLogForm(false);
  await loadWorkLogData();
}

async function deleteWorkLogEntry(id){
  await fetch('/api/worklog_delete', {
    method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify({id}),
  });
  await loadWorkLogData();
}

// ── Check Statements ─────────────────────────────────────────────────────
let stmtResult = null;
let stmtActiveFilter = null;
let stmtSlicerState = {vendor: '', month: '', currency: '', company_code: '', overdue_bucket: ''};

const STMT_STAT_DEFS = [
  {key: 'match', label: 'Fully Matched', icon: '🟢'},
  {key: 'amount_diff', label: 'Amount Difference', icon: '🟡'},
  {key: 'date_diff', label: 'Date Difference', icon: '🟡'},
  {key: 'missing_sap', label: 'Missing in SAP', icon: '🔴'},
  {key: 'missing_basware', label: 'Missing in Basware', icon: '🔴'},
  {key: 'missing_statement', label: 'Missing in Statement', icon: '🔴'},
  {key: 'duplicate', label: 'Duplicates', icon: '🔴'},
  {key: 'overdue', label: 'Overdue', icon: '🔴'},
  {key: 'not_overdue', label: 'Not Overdue', icon: '🟠'},
];
const STMT_BADGE_LABEL = {
  match: 'Match', amount_diff: 'Amount Diff', date_diff: 'Date Diff',
  missing_sap: 'Missing SAP', missing_basware: 'Missing Basware',
  missing_statement: 'Missing Statement', duplicate: 'Duplicate',
};
const STMT_COLUMNS = [
  {key: 'invoice', label: 'Invoice No.'},
  {key: 'vendor', label: 'Vendor'},
  {key: 'basware', label: 'Basware'},
  {key: 'sap', label: 'SAP'},
  {key: 'statement', label: 'Statement'},
  {key: 'difference', label: 'Difference'},
  {key: 'doc_type', label: 'Doc Type'},
  {key: 'net_due_date', label: 'Net Due Date'},
  {key: 'overdue', label: 'Overdue'},
  {key: 'status', label: 'Status'},
  {key: 'issue', label: 'Issue'},
];
let stmtColumnFilters = {};

async function openStatementsPanel(){
  document.getElementById('stickyPage').classList.remove('open');
  document.getElementById('worklogPage').classList.remove('open');
  document.getElementById('criticalPage').classList.remove('open');
  document.getElementById('escalationPage').classList.remove('open');
  closeBoxPages();
  document.getElementById('layoutView').classList.add('hidden');
  document.getElementById('statementsPage').classList.add('open');
  if (!stmtResult){
    const res = await fetch('/api/statements_result');
    const data = await res.json();
    if (data.summary){ stmtResult = data; renderStatementsResults(); }
  }
}
function closeStatementsPanel(){
  document.getElementById('statementsPage').classList.remove('open');
  document.getElementById('layoutView').classList.remove('hidden');
}

function arrayBufferToBase64(buffer){
  let binary = '';
  const bytes = new Uint8Array(buffer);
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize){
    binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunkSize));
  }
  return btoa(binary);
}

async function onStatementsFileChosen(evt){
  const file = evt.target.files[0];
  if (!file) return;
  toast('Comparing statements…');
  try {
    const buf = await file.arrayBuffer();
    const b64 = arrayBufferToBase64(buf);
    const res = await fetch('/api/statements_upload', {
      method: 'POST', headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({filename: file.name, data_base64: b64}),
    });
    const data = await res.json();
    if (data.error){ toast('Error: ' + data.error); return; }
    stmtResult = data;
    stmtActiveFilter = null;
    stmtSlicerState = {vendor: '', month: '', currency: '', company_code: '', overdue_bucket: ''};
    stmtColumnFilters = {};
    renderStatementsResults();
    toast('Comparison complete');
  } catch (e){
    toast('Could not read that file');
  } finally {
    evt.target.value = '';
  }
}

function renderStatementsResults(){
  document.getElementById('stmtEmpty').style.display = 'none';
  document.getElementById('stmtResults').style.display = 'block';
  document.getElementById('stmtExportBtn').style.display = 'inline-block';
  renderStmtStats();
  renderStmtFunnel();
  renderStmtLegend();
  renderStmtSlicers();
  renderStmtTableHead();
  renderStmtTable();
}

// ── Per-column header filters (click the ▾ next to a column name) ────────
function renderStmtTableHead(){
  const thead = document.getElementById('stmtTableHead');
  thead.innerHTML = '<tr>' + STMT_COLUMNS.map(c => {
    const active = stmtColumnFilters[c.key] ? ' active' : '';
    return `
    <th>
      <div class="stmt-th-inner">
        <span>${esc(c.label)}</span>
        <button type="button" class="stmt-th-filter-btn${active}" data-filter-btn="${c.key}"
          onclick="toggleStmtColFilter(event, '${c.key}')" title="Filter ${esc(c.label)}">▾</button>
      </div>
      <div class="stmt-th-filter-box" id="stmtColFilterBox-${c.key}">
        <input type="text" placeholder="Search…" value="${esc(stmtColumnFilters[c.key] || '')}"
          oninput="onStmtColFilterInput('${c.key}', this.value)" onclick="event.stopPropagation()">
      </div>
    </th>`;
  }).join('') + '</tr>';
}

function toggleStmtColFilter(evt, key){
  evt.stopPropagation();
  document.querySelectorAll('.stmt-th-filter-box').forEach(el => {
    if (el.id !== `stmtColFilterBox-${key}`) el.classList.remove('open');
  });
  const box = document.getElementById(`stmtColFilterBox-${key}`);
  box.classList.toggle('open');
  if (box.classList.contains('open')) box.querySelector('input').focus();
}

function onStmtColFilterInput(key, val){
  stmtColumnFilters[key] = val;
  const btn = document.querySelector(`[data-filter-btn="${key}"]`);
  if (btn) btn.classList.toggle('active', !!val);
  renderStmtTable();
}

function stmtColumnValue(r, key){
  switch (key){
    case 'invoice': return r.invoice || '';
    case 'vendor': return r.vendor || '';
    case 'basware': return r.basware_amount != null ? fmtStmtAmt(r.basware_amount) : '';
    case 'sap': return r.sap_amount != null ? fmtStmtAmt(r.sap_amount) : '';
    case 'statement': return r.statement_amount != null ? fmtStmtAmt(r.statement_amount) : '';
    case 'difference': return r.difference ? fmtStmtAmt(r.difference) : '0';
    case 'doc_type': return r.sap_document_type || '';
    case 'net_due_date': return r.net_due_date || '';
    case 'overdue': return r.overdue_bucket || '';
    case 'status': return STMT_BADGE_LABEL[r.status] || r.status || '';
    case 'issue': return r.issue || '';
    default: return '';
  }
}

function toggleStmtFilter(key){
  stmtActiveFilter = stmtActiveFilter === key ? null : key;
  renderStmtStats();
  renderStmtFunnel();
  renderStmtTable();
}

function renderStmtStats(){
  const s = stmtResult.summary;
  const el = document.getElementById('stmtStats');
  const rateCard = `<div class="stat-card"><div class="val">${s.match_rate}%</div><div class="lbl">Match Rate</div></div>`;
  const cards = STMT_STAT_DEFS.map(d => {
    const active = stmtActiveFilter === d.key ? ' active' : '';
    return `<div class="stat-card clickable${active}" onclick="toggleStmtFilter('${d.key}')">
      <div class="val">${d.icon} ${s[d.key]}</div><div class="lbl">${esc(d.label)}</div>
    </div>`;
  }).join('');
  el.innerHTML = rateCard + cards;
}

function renderStmtFunnel(){
  const s = stmtResult.summary;
  const el = document.getElementById('stmtFunnel');
  const cls = (key) => 'stmt-funnel-box clickable' + (stmtActiveFilter === key ? ' active' : '');
  el.innerHTML = `
    <div class="${cls(null)}" onclick="toggleStmtFilter(null)"><div class="num">${s.total}</div><div class="lbl">Total</div></div>
    <div class="stmt-funnel-arrow">→</div>
    <div class="${cls('match')} good" onclick="toggleStmtFilter('match')"><div class="num">${s.match}</div><div class="lbl">Match</div></div>
    <div class="stmt-funnel-arrow">→</div>
    <div class="${cls('__exceptions__')} bad" onclick="toggleStmtFilter('__exceptions__')"><div class="num">${s.exceptions}</div><div class="lbl">Exception</div></div>
  `;
}

function renderStmtLegend(){
  const el = document.getElementById('stmtLegend');
  el.innerHTML = [
    ['🟢', 'Match — invoice number, amount, and date all agree'],
    ['🟡', 'Amount / Date Difference — invoice exists but a value differs'],
    ['🔴', 'Missing in SAP / Basware / Statement — invoice not found in that system'],
    ['🔴', 'Duplicate — the same invoice number appears more than once in a sheet'],
  ].map(([icon, text]) => `<span class="wl-legend-item">${icon} ${esc(text)}</span>`).join('');
}

function stmtSlicerGroup(label, key, list){
  const current = stmtSlicerState[key];
  const opts = `<option value="">All</option>` + list.map(v =>
    `<option value="${esc(v)}"${v === current ? ' selected' : ''}>${esc(v)}</option>`).join('');
  return `<div style="display:flex;flex-direction:column;gap:2px">
    <span style="font-size:10px;color:var(--muted);text-transform:uppercase">${esc(label)}</span>
    <select class="stmt-slicer" onchange="onStmtSlicerChange('${key}', this.value)">${opts}</select>
  </div>`;
}

function renderStmtSlicers(){
  const f = stmtResult.facets;
  document.getElementById('stmtSlicers').innerHTML =
    stmtSlicerGroup('Vendor', 'vendor', f.vendors) +
    stmtSlicerGroup('Month', 'month', f.months) +
    stmtSlicerGroup('Currency', 'currency', f.currencies) +
    stmtSlicerGroup('Company Code', 'company_code', f.company_codes) +
    stmtSlicerGroup('Overdue', 'overdue_bucket', f.aging_buckets || []);
}

function onStmtSlicerChange(key, val){
  stmtSlicerState[key] = val;
  renderStmtTable();
}

function stmtFilteredRows(){
  return stmtResult.rows.filter(r => {
    if (stmtActiveFilter === '__exceptions__'){
      if (!r.in_statement || r.status === 'match') return false;
    } else if (stmtActiveFilter === 'overdue'){
      if (!r.overdue_bucket) return false;
    } else if (stmtActiveFilter === 'not_overdue'){
      if (r.overdue_bucket) return false;
    } else if (stmtActiveFilter && r.status !== stmtActiveFilter){
      return false;
    }
    if (stmtSlicerState.vendor && r.vendor !== stmtSlicerState.vendor) return false;
    if (stmtSlicerState.month && r.month !== stmtSlicerState.month) return false;
    if (stmtSlicerState.currency && r.currency !== stmtSlicerState.currency) return false;
    if (stmtSlicerState.company_code && r.company_code !== stmtSlicerState.company_code) return false;
    if (stmtSlicerState.overdue_bucket && r.overdue_bucket !== stmtSlicerState.overdue_bucket) return false;
    for (const col of STMT_COLUMNS){
      const term = (stmtColumnFilters[col.key] || '').trim().toLowerCase();
      if (term && !stmtColumnValue(r, col.key).toLowerCase().includes(term)) return false;
    }
    return true;
  });
}

function fmtStmtAmt(n){
  return n.toLocaleString(undefined, {minimumFractionDigits: 2, maximumFractionDigits: 2});
}

function stmtOverdueSeverity(bucket){
  if (bucket === 'Over 120 Days' || bucket === 'Over 90 Days') return 'sev-high';
  if (bucket === 'Over 60 Days' || bucket === 'Over 30 Days') return 'sev-med';
  return 'sev-low';
}

function renderStmtTable(){
  const rows = stmtFilteredRows();
  const tbody = document.getElementById('stmtTableBody');
  if (!rows.length){
    tbody.innerHTML = `<tr><td colspan="11" class="empty">No invoices match this filter.</td></tr>`;
    return;
  }
  tbody.innerHTML = rows.map(r => {
    const overdueCell = r.overdue_bucket
      ? `<span class="stmt-overdue ${stmtOverdueSeverity(r.overdue_bucket)}" title="${r.overdue_days} days overdue">${esc(r.overdue_bucket)}</span>`
      : '—';
    return `
    <tr>
      <td>${esc(r.invoice)}</td>
      <td>${esc(r.vendor)}</td>
      <td>${r.basware_amount != null ? fmtStmtAmt(r.basware_amount) : '—'}</td>
      <td>${r.sap_amount != null ? fmtStmtAmt(r.sap_amount) : '—'}</td>
      <td>${r.statement_amount != null ? fmtStmtAmt(r.statement_amount) : '—'}</td>
      <td class="${r.difference ? 'stmt-diff-nonzero' : ''}">${r.difference ? fmtStmtAmt(r.difference) : '0'}</td>
      <td>${esc(r.sap_document_type) || '—'}</td>
      <td>${esc(r.net_due_date) || '—'}</td>
      <td>${overdueCell}</td>
      <td><span class="stmt-badge ${r.status}">${esc(STMT_BADGE_LABEL[r.status] || r.status)}</span></td>
      <td>${esc(r.issue)}</td>
    </tr>`;
  }).join('');
}

function exportStatementsReport(){
  if (!stmtResult) return;
  const rows = stmtFilteredRows();
  const s = stmtResult.summary;
  const printArea = document.getElementById('printArea');
  const tableRows = rows.map(r => `
    <tr>
      <td>${esc(r.invoice)}</td><td>${esc(r.vendor)}</td>
      <td>${r.basware_amount != null ? fmtStmtAmt(r.basware_amount) : '-'}</td>
      <td>${r.sap_amount != null ? fmtStmtAmt(r.sap_amount) : '-'}</td>
      <td>${r.statement_amount != null ? fmtStmtAmt(r.statement_amount) : '-'}</td>
      <td>${r.difference ? fmtStmtAmt(r.difference) : '0'}</td>
      <td>${esc(r.sap_document_type) || '-'}</td>
      <td>${esc(r.net_due_date) || '-'}</td>
      <td>${esc(r.overdue_bucket) || '-'}</td>
      <td>${esc(STMT_BADGE_LABEL[r.status] || r.status)}</td><td>${esc(r.issue)}</td>
    </tr>`).join('');
  printArea.innerHTML = `
    <div class="print-heading">Statement Check Report — ${new Date().toLocaleDateString()}</div>
    <div style="margin-bottom:10px">Total ${s.total} &middot; Match ${s.match} (${s.match_rate}%) &middot; Exceptions ${s.exceptions}</div>
    <table><thead><tr><th>Invoice</th><th>Vendor</th><th>Basware</th><th>SAP</th><th>Statement</th><th>Diff</th><th>Doc Type</th><th>Net Due Date</th><th>Overdue</th><th>Status</th><th>Issue</th></tr></thead>
    <tbody>${tableRows}</tbody></table>`;
  document.title = `Statement-Check-${todayISO}`;
  window.print();
}

// ── Export: Day / Week / Month ─────────────────────────────────────────────
async function exportPrint(scope){
  // Flush any note the user is still typing before we pull fresh data.
  const active = document.activeElement;
  if (active && active.classList && active.classList.contains('note-input')){
    await saveNote(active.dataset.app, active.dataset.title, active.value);
  }

  const printArea = document.getElementById('printArea');
  let days = [], heading = '', fileTitle = '';

  if (scope === 'day'){
    const iso = state.selected || todayISO;
    const res = await fetch(`/api/day?date=${iso}`);
    days = [await res.json()];
    heading = `Activity Report — ${days[0].date_str}`;
    fileTitle = `Activity-Report-${iso}`;
  } else if (scope === 'week'){
    const base = new Date((state.selected || todayISO) + 'T00:00:00');
    const dow = (base.getDay() + 6) % 7;  // Monday = 0
    const monday = new Date(base); monday.setDate(base.getDate() - dow);
    const sunday = new Date(monday); sunday.setDate(monday.getDate() + 6);
    const startIso = toISODate(monday.getFullYear(), monday.getMonth()+1, monday.getDate());
    const endIso = toISODate(sunday.getFullYear(), sunday.getMonth()+1, sunday.getDate());
    const res = await fetch(`/api/range?start=${startIso}&end=${endIso}`);
    days = (await res.json()).days;
    if (!days.length){ toast('No tracked activity in that week'); return; }
    heading = `Activity Report — Week of ${startIso} to ${endIso}`;
    fileTitle = `Activity-Report-Week-${startIso}`;
  } else if (scope === 'month'){
    const y = state.year, m = state.month;
    const startIso = toISODate(y, m, 1);
    const endIso = toISODate(y, m, new Date(y, m, 0).getDate());
    const res = await fetch(`/api/range?start=${startIso}&end=${endIso}`);
    days = (await res.json()).days;
    if (!days.length){ toast('No tracked activity that month'); return; }
    const monthName = new Date(y, m-1, 1).toLocaleString('en-US', {month:'long', year:'numeric'});
    heading = `Activity Report — ${monthName}`;
    fileTitle = `Activity-Report-${y}-${String(m).padStart(2,'0')}`;
  }

  printArea.innerHTML = `<div class="print-heading">${esc(heading)}</div>` +
    days.map(d => `<div class="print-day">${buildDaySectionHTML(d, false)}</div>`).join('');
  document.title = fileTitle;
  window.print();
}

// ── Search ───────────────────────────────────────────────────────────────
// A search fills the main area with every match across all days, grouped by
// date and then application — there is no dropdown.
let searchTimer = null;
document.getElementById('searchBox').addEventListener('input', (e) => {
  clearTimeout(searchTimer);
  const q = e.target.value;
  state.searchTerm = q;
  renderGeneralNotes();
  if (!q.trim()){
    if (state.dayData) rerenderDay(); else if (state.selected) loadDay(state.selected);
    return;
  }
  searchTimer = setTimeout(() => runSearch(q), 250);
});

function clearSearch(){
  const box = document.getElementById('searchBox');
  box.value = '';
  box.dispatchEvent(new Event('input'));
}

function clock(ts){
  return new Date(ts * 1000).toTimeString().slice(0, 5);
}

// When a match was recorded: one HH:MM–HH:MM span per separate visit.
function visitTimesHtml(visits){
  if (!visits || !visits.length) return '';
  const span = ([a, b]) => clock(a) === clock(b) ? clock(a) : `${clock(a)}–${clock(b)}`;
  const shown = visits.slice(0, 4).map(span).join(', ');
  return visits.length > 4 ? `${shown} <span class="sr-meta">+${visits.length - 4} more</span>` : shown;
}

// Short, single-line excerpt of a longer text, centred on the searched word.
function snippet(text, q, max = 220){
  const flat = (text || '').replace(/\s+/g, ' ').trim();
  if (flat.length <= max) return flat;
  const at = flat.toLowerCase().indexOf((q || '').trim().toLowerCase());
  if (at < 0) return flat.slice(0, max) + '…';
  const start = Math.max(0, Math.min(at - 60, flat.length - max));
  return (start > 0 ? '…' : '') + flat.slice(start, start + max) + (start + max < flat.length ? '…' : '');
}

function usDate(iso){
  const [y, m, d] = iso.split('-');
  return `${m}.${d}.${y}`;
}

async function runSearch(q){
  const res = await fetch(`/api/search?q=${encodeURIComponent(q)}`);
  const data = await res.json();
  if (state.searchTerm !== q) return;   // typed on while this was loading
  document.getElementById('main').innerHTML = buildSearchResultsHTML(data, q);
  renderBoxStrips();
}

function buildSearchResultsHTML(data, q){
  const qAttr = JSON.stringify(q).replace(/"/g,'&quot;');

  // Title matches, plus rows found only through a note saved on them.
  const rows = new Map();
  const colorByApp = {};
  for (const r of data.results){
    rows.set(`${r.date}|${r.app}|${r.title}`, {...r, note: ''});
    colorByApp[r.app] = r.color;
  }
  for (const n of data.activity_notes){
    const key = `${n.date}|${n.app}|${n.title}`;
    if (rows.has(key)) rows.get(key).note = n.note;
    else rows.set(key, {date: n.date, app: n.app, title: n.title, duration: 0, note: n.note, visits: [],
                        color: colorByApp[n.app] || '#8b949e'});
  }

  const byDate = new Map();
  for (const r of rows.values()){
    if (!byDate.has(r.date)) byDate.set(r.date, new Map());
    const apps = byDate.get(r.date);
    if (!apps.has(r.app)) apps.set(r.app, {app: r.app, color: r.color, total: 0, items: []});
    const g = apps.get(r.app);
    g.total += r.duration;
    g.items.push(r);
  }

  let tbody = '';
  for (const date of [...byDate.keys()].sort().reverse()){
    const groups = [...byDate.get(date).values()].sort((a, b) => b.total - a.total);
    for (const g of groups){
      g.items.sort((a, b) => b.duration - a.duration);
      tbody += `
        <tr class="app-group-header-row" onclick="openSearchDay('${date}')"><td colspan="${SHOW_TIME_TRACKING ? 4 : 3}">
          <div style="display:flex;align-items:center;gap:8px">
            <span class="sx-date">${usDate(date)}</span>
            <span class="chip" style="background:${g.color}22;color:${g.color}">${esc(g.app)}</span>
            <span class="app-group-count">${g.items.length} item${g.items.length > 1 ? 's' : ''}</span>
            <span style="flex:1"></span>
            ${SHOW_TIME_TRACKING ? `<span class="app-group-time">${g.total ? fmtDur(g.total) : ''}</span>` : ''}
          </div>
        </td></tr>
        ${g.items.map(it => `
        <tr class="app-group-item sx-row" onclick="openSearchDay('${date}')">
          <td></td>
          <td class="title-cell">${hl(it.title, q)}${it.note ? `<div class="sr-meta">📝 ${hl(it.note, q)}</div>` : ''}</td>
          <td class="sx-time">${visitTimesHtml(it.visits)}</td>
          ${SHOW_TIME_TRACKING ? `<td class="dur-cell">${it.duration ? fmtDur(it.duration) : ''}</td>` : ''}
        </tr>`).join('')}`;
    }
  }

  const other = [];
  // desc = the record's description, so similar-looking items can be told apart.
  const linkLine = it => (it.link && it.link.toLowerCase().includes(q.trim().toLowerCase())) ? '🔗 ' + it.link : '';
  const descOf = (...parts) => parts.filter(Boolean).map(p => hl(snippet(p, q), q)).join('<br>');
  data.critical.forEach(it => other.push({label: '🚨 Critical Statement' + (it.resolved ? ' · resolved' : ''),
    text: hl(it.title, q), desc: descOf(it.note, linkLine(it)), click: `jumpToCriticalResult(${qAttr})`}));
  data.escalations.forEach(it => other.push({label: '📣 Escalation' + (it.resolved ? ' · resolved' : ''),
    text: hl(it.title, q), desc: descOf(it.note, linkLine(it)), click: `jumpToEscalationResult(${qAttr})`}));
  data.sticky.forEach(n => other.push({label: (n.box_title ? '📦 ' + n.box_title : '📌 Sticky Note') + (n.day ? ' · ' + usDate(n.day) : ''),
    text: hl(n.title || snippet(n.text, q), q), desc: n.title ? descOf(n.text) : '', click: `openNoteView(${n.id}, 'home')`}));
  data.worklog.forEach(e => other.push({label: '📈 Work Log · ' + usDate(e.date),
    text: hl(e.category, q), desc: descOf(e.note), click: `jumpToWorkLogResult(${qAttr})`}));
  data.notes.filter(n => n.day).forEach(n => other.push({label: '📝 Note · ' + usDate(n.day),
    text: hl(reminderLabel(n), q), desc: n.subject && n.text ? descOf(n.text) : '', click: `jumpToNoteResult(${n.id})`}));

  const otherHtml = other.length ? `
    <div class="section">
      <h2>Notes &amp; lists</h2>
      <div class="sx-other">${other.map(o => `
        <div class="sr-item" onclick="${o.click}">
          <div class="sr-date">${o.label}</div>
          <div class="sr-title">${o.text}</div>
          ${o.desc ? `<div class="sr-desc">${o.desc}</div>` : ''}
        </div>`).join('')}
      </div>
    </div>` : '';

  const activityHtml = rows.size ? `
    <div class="section">
      <h2>Activity Detail — "${esc(q.trim())}" · ${rows.size} match${rows.size > 1 ? 'es' : ''} on ${byDate.size} day${byDate.size > 1 ? 's' : ''}</h2>
      <table>
        <thead><tr><th></th><th>Window / Task</th><th>Recorded at</th>${SHOW_TIME_TRACKING ? '<th style="text-align:right">Duration</th>' : ''}</tr></thead>
        <tbody>${tbody}</tbody>
      </table>
    </div>` : '';

  return `
    <div class="day-hdr">
      <div style="display:flex;align-items:center;gap:12px;flex-wrap:wrap">
        <h1>Search results</h1>
        <button class="btn" onclick="clearSearch()">✕ Clear search</button>
      </div>
      ${toolbarButtonsHtml()}
    </div>
    <div id="boxStrip"></div>
    ${otherHtml}${activityHtml}
    ${(!other.length && !rows.size) ? `<div class="empty">No matches for "${esc(q.trim())}".</div>` : ''}`;
}

function openSearchDay(iso){
  const [y, m] = iso.split('-').map(Number);
  loadCalendar(y, m);
  selectDay(iso);
}

function jumpToNoteResult(id){
  const r = state.reminders.find(x => x.id === id);
  if (r && r.day) openSearchDay(r.day);
}

async function jumpToCriticalResult(q){
  await openCriticalPanel();
  document.getElementById('criticalSearchBox').value = q;
  criticalSearchTerm = q.trim().toLowerCase();
  renderCriticalList();
}

async function jumpToEscalationResult(q){
  await openEscalationPanel();
  document.getElementById('escSearchBox').value = q;
  escalationSearchTerm = q.trim().toLowerCase();
  renderEscalationList();
}

async function jumpToStickyResult(q){
  await openStickyPanel();
  document.getElementById('stickySearchBox').value = q;
  stickySearchTerm = q.trim().toLowerCase();
  renderStickyWall();
}

async function jumpToWorkLogResult(q){
  await openWorkLogPanel();
  document.getElementById('wlSearchBox').value = q;
  wlSearchTerm = q.trim().toLowerCase();
  renderWorkLogEntries();
}

document.addEventListener('click', (e) => {
  if (!e.target.closest('.due-wrap')) document.getElementById('dueDropdown').style.display = 'none';
  if (!e.target.closest('.stmt-th-filter-box') && !e.target.closest('.stmt-th-filter-btn')){
    document.querySelectorAll('.stmt-th-filter-box.open').forEach(el => el.classList.remove('open'));
  }
});

// ── Init ─────────────────────────────────────────────────────────────────
// The top bar can wrap onto extra lines, so the sticky day header below it
// needs the bar's real height to know where to stick.
const topbarEl = document.querySelector('.topbar');
function syncTopbarHeight(){
  document.documentElement.style.setProperty('--topbar-h', topbarEl.offsetHeight + 'px');
}
syncTopbarHeight();
new ResizeObserver(syncTopbarHeight).observe(topbarEl);

const todayISO = toISODate(today.getFullYear(), today.getMonth()+1, today.getDate());

async function init(){
  await loadReminders();
  await loadStickyNotes();
  await loadBoxes();
  await loadCalendar(today.getFullYear(), today.getMonth()+1);
  selectDay(todayISO);
}
init();
</script>
</body>
</html>"""


class _DashboardServer(ThreadingHTTPServer):
    # On Windows SO_REUSEADDR lets a second server bind a port that is already
    # being served, so a new version started beside a still-running old one
    # would share its port and the browser could land on either. Refusing the
    # bind sends the new one to the next free port instead.
    allow_reuse_address = False


def start_server(port: int = DEFAULT_PORT, tries: int = 10):
    for p in range(port, port + tries):
        try:
            httpd = _DashboardServer(("127.0.0.1", p), Handler)
            return httpd, p
        except OSError:
            continue
    raise RuntimeError(f"No free port found in range {port}-{port + tries - 1}")


# ══════════════════════════════════════════════════════════════════════════
# Quick capture: select text anywhere, Ctrl+T (or double-click) to note it
# ══════════════════════════════════════════════════════════════════════════
#
# There's no universal Windows API to read "the current text selection" from
# an arbitrary app, so this uses the same trick most quick-capture tools use:
# simulate Ctrl+C on whatever has focus, read the clipboard, then restore
# whatever was there before. Works in the large majority of apps since
# Ctrl+C-copies-the-selection is a near-universal convention, but isn't
# guaranteed for every application.

_kbd_controller = pynput_keyboard.Controller()
_popup_lock = threading.Lock()


def _send_ctrl_c():
    with _kbd_controller.pressed(pynput_keyboard.Key.ctrl):
        _kbd_controller.press("c")
        time.sleep(0.02)
        _kbd_controller.release("c")


def _clipboard_get_text() -> str:
    try:
        win32clipboard.OpenClipboard()
        try:
            return win32clipboard.GetClipboardData(win32clipboard.CF_UNICODETEXT)
        except Exception:
            return ""
        finally:
            win32clipboard.CloseClipboard()
    except Exception:
        return ""


def _clipboard_set_text(text: str):
    try:
        win32clipboard.OpenClipboard()
        win32clipboard.EmptyClipboard()
        if text:
            win32clipboard.SetClipboardData(win32clipboard.CF_UNICODETEXT, text)
        win32clipboard.CloseClipboard()
    except Exception:
        pass


def get_selected_text() -> str:
    """Best-effort capture of the current text selection, without disturbing
    whatever was already on the clipboard."""
    old_text = _clipboard_get_text()
    _clipboard_set_text("")  # sentinel so we can tell whether the copy produced anything
    _send_ctrl_c()
    time.sleep(0.15)
    new_text = _clipboard_get_text()
    _clipboard_set_text(old_text)
    return (new_text or "").strip()


# ── Double-click detection (system-wide, best-effort) ───────────────────────

_DOUBLE_CLICK_SECONDS = 0.5
_DOUBLE_CLICK_PIXELS = 4
_last_click = {"time": 0.0, "pos": (0, 0)}


def _on_mouse_click(x, y, button, pressed, tracker):
    if not pressed or button != pynput_mouse.Button.left:
        return
    now = time.monotonic()
    dx = abs(x - _last_click["pos"][0])
    dy = abs(y - _last_click["pos"][1])
    is_double = (now - _last_click["time"] <= _DOUBLE_CLICK_SECONDS
                 and dx <= _DOUBLE_CLICK_PIXELS and dy <= _DOUBLE_CLICK_PIXELS)
    if is_double:
        _last_click["time"] = 0.0
        threading.Thread(target=_handle_double_click, args=(x, y, tracker), daemon=True).start()
    else:
        _last_click["time"] = now
        _last_click["pos"] = (x, y)


def _handle_double_click(x, y, tracker):
    time.sleep(0.12)  # let the target app finish its native word-selection
    text = get_selected_text()
    if not text or len(text) > 4000:
        return  # nothing meaningful selected (or an implausibly large selection)
    _show_capture_chip(text, (x, y), tracker)


def _show_capture_chip(prefill_text: str, pos, tracker):
    """A small, transient 'Add Activity Track Note' button near the cursor —
    click it to open the full note popup, or ignore it and it fades away."""
    def _run():
        try:
            root = tk.Tk()
            root.overrideredirect(True)
            root.attributes("-topmost", True)
            x, y = pos
            root.geometry(f"+{x + 8}+{y + 8}")
            frame = tk.Frame(root, bg="#161b22", highlightbackground="#58a6ff", highlightthickness=1)
            frame.pack()

            def _open_and_close():
                root.destroy()
                _open_capture_popup(prefill_text, tracker)

            tk.Button(
                frame, text="📝 Add Activity Track Note", bg="#161b22", fg="#58a6ff",
                activebackground="#1c2333", activeforeground="#58a6ff", relief="flat",
                padx=10, pady=6, cursor="hand2", command=_open_and_close,
            ).pack()
            root.after(4000, root.destroy)
            root.mainloop()
        except Exception:
            pass
    threading.Thread(target=_run, daemon=True).start()


def _handle_hotkey_capture(tracker):
    def _run():
        text = get_selected_text()
        _open_capture_popup(text, tracker)
    threading.Thread(target=_run, daemon=True).start()


def _open_capture_popup(prefill_subject: str, tracker):
    """The 'Activity Track Note' popup — subject prefilled from whatever text
    was selected, plus optional details, importance, day-attachment, and a
    reminder. Saves straight into the same reminders the dashboard shows."""
    if not _popup_lock.acquire(blocking=False):
        return  # a capture popup is already open — avoid overlapping Tk mainloops

    def _run():
        try:
            root = tk.Tk()
            root.title("Activity Track Note")
            root.attributes("-topmost", True)
            root.resizable(False, False)
            # Tkinter's default callback-exception handler prints to stderr, which
            # doesn't exist under pythonw.exe — any error in a button callback would
            # otherwise vanish with zero visible effect. Surface it instead.
            def _report_callback_exception(exc_type, exc_value, exc_tb):
                msg = f"{exc_type.__name__}: {exc_value}"
                log_event(f"Quick Note popup error: {msg}")
                tracker.last_status = f"Quick note error: {msg}"
                try:
                    status_lbl.config(text=f"Error: {msg}"[:100])
                    status_lbl.pack(**pad)
                except Exception:
                    pass
            root.report_callback_exception = _report_callback_exception

            w, h = 380, 430
            try:
                cx, cy = win32api.GetCursorPos()
            except Exception:
                cx, cy = 200, 200
            sw = ctypes.windll.user32.GetSystemMetrics(0)
            sh = ctypes.windll.user32.GetSystemMetrics(1)
            x = min(max(cx, 0), max(sw - w, 0))
            y = min(max(cy, 0), max(sh - h, 0))
            root.geometry(f"{w}x{h}+{x}+{y}")

            pad = {"padx": 10, "pady": 4}

            tk.Label(root, text="Subject", anchor="w").pack(fill="x", **pad)
            subject_var = tk.StringVar(value=prefill_subject[:300])
            subject_entry = tk.Entry(root, textvariable=subject_var)
            subject_entry.pack(fill="x", **pad)

            tk.Label(root, text="Note details", anchor="w").pack(fill="x", **pad)
            text_box = tk.Text(root, height=6)
            text_box.pack(fill="x", **pad)

            imp_var = tk.StringVar(value="medium")
            imp_row = tk.Frame(root)
            imp_row.pack(fill="x", **pad)
            tk.Label(imp_row, text="Importance:").pack(side="left")
            for val, label in (("low", "Low"), ("medium", "Medium"), ("high", "High")):
                tk.Radiobutton(imp_row, text=label, variable=imp_var, value=val).pack(side="left")

            has_day_var = tk.BooleanVar(value=False)
            tk.Checkbutton(root, text="Attach to today's activity", variable=has_day_var).pack(anchor="w", **pad)

            has_reminder_var = tk.BooleanVar(value=False)
            remind_scope_var = tk.StringVar(value="day")
            reminder_row = tk.Frame(root)

            def _toggle_reminder_row():
                if has_reminder_var.get():
                    reminder_row.pack(fill="x", **pad)
                else:
                    reminder_row.pack_forget()

            tk.Checkbutton(root, text="Remind me (needs action)", variable=has_reminder_var,
                           command=_toggle_reminder_row).pack(anchor="w", **pad)
            tk.Label(reminder_row, text="Starting:").pack(side="left")
            for val, label in (("day", "Day"), ("week", "Week"), ("month", "Month")):
                tk.Radiobutton(reminder_row, text=label, variable=remind_scope_var, value=val).pack(side="left")

            status_lbl = tk.Label(root, fg="#c0392b")

            def on_save():
                subject = subject_var.get().strip()
                body = text_box.get("1.0", "end").strip()
                if not subject and not body:
                    status_lbl.config(text="Note is empty")
                    status_lbl.pack(**pad)
                    return
                try:
                    conn = get_conn()
                    day = date.today().isoformat() if has_day_var.get() else None
                    remind_date = date.today().isoformat() if has_reminder_var.get() else None
                    remind_scope = remind_scope_var.get() if has_reminder_var.get() else None
                    create_reminder(
                        conn, body, day, imp_var.get(), remind_date, remind_scope, subject=subject,
                    )
                    conn.close()
                except Exception as e:
                    log_event(f"Quick Note save failed: {e}")
                    status_lbl.config(text=f"Save failed: {e}"[:100])
                    status_lbl.pack(**pad)
                    return
                root.destroy()

            btn_row = tk.Frame(root)
            btn_row.pack(fill="x", side="bottom", **pad)
            tk.Button(btn_row, text="Save", command=on_save).pack(side="left")
            tk.Button(btn_row, text="Cancel", command=root.destroy).pack(side="left")

            root.lift()
            root.focus_force()
            subject_entry.focus_set()
            root.mainloop()
        except Exception as e:
            tracker.last_status = f"Quick note error: {e}"
        finally:
            _popup_lock.release()
    threading.Thread(target=_run, daemon=True).start()


# ── Settings (currently just the quick-note hotkey, saved next to activity.db) ─

SETTINGS_PATH = os.path.join(BASE_DIR, "settings.json")
DEFAULT_HOTKEY = "<ctrl>+m"


def _load_settings() -> dict:
    try:
        with open(SETTINGS_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def _save_settings():
    try:
        with open(SETTINGS_PATH, "w", encoding="utf-8") as f:
            json.dump(_settings, f)
    except Exception:
        pass


_settings = _load_settings()


def current_hotkey() -> str:
    return _settings.get("quick_note_hotkey", DEFAULT_HOTKEY)


def _hotkey_display(combo: str) -> str:
    """'<ctrl>+<shift>+m' -> 'Ctrl+Shift+M', for menu/UI text."""
    parts = [p.strip("<>").capitalize() for p in combo.split("+")]
    return "+".join(parts)


_capture_state = {"hotkey": None, "mouse": None}


def is_quick_capture_enabled() -> bool:
    return _capture_state["hotkey"] is not None or _capture_state["mouse"] is not None


def enable_quick_capture(tracker):
    """Starts the global quick-note hotkey and double-click hooks. Off by
    default — these are the parts of this app that look like a keylogger to
    antivirus heuristics (global input hooks + synthetic keystrokes +
    clipboard access), so they only run when you explicitly turn them on
    here, not at every login just because the tray icon is running."""
    if is_quick_capture_enabled():
        return

    try:
        hotkey_listener = pynput_keyboard.GlobalHotKeys(
            {current_hotkey(): lambda: _handle_hotkey_capture(tracker)}
        )
        hotkey_listener.start()
        _capture_state["hotkey"] = hotkey_listener
    except Exception as e:
        tracker.last_status = f"Quick-note hotkey unavailable: {e}"

    try:
        mouse_listener = pynput_mouse.Listener(
            on_click=lambda x, y, button, pressed: _on_mouse_click(x, y, button, pressed, tracker)
        )
        mouse_listener.start()
        _capture_state["mouse"] = mouse_listener
    except Exception as e:
        tracker.last_status = f"Double-click capture unavailable: {e}"


def disable_quick_capture():
    for key in ("hotkey", "mouse"):
        listener = _capture_state[key]
        if listener is not None:
            try:
                listener.stop()
            except Exception:
                pass
            _capture_state[key] = None


def toggle_quick_capture(tracker):
    if is_quick_capture_enabled():
        disable_quick_capture()
    else:
        enable_quick_capture(tracker)


def _set_quick_note_hotkey(combo: str, tracker):
    was_enabled = is_quick_capture_enabled()
    if was_enabled:
        disable_quick_capture()
    _settings["quick_note_hotkey"] = combo
    _save_settings()
    if was_enabled:
        enable_quick_capture(tracker)
    tracker.last_status = f"Quick Note hotkey set to {_hotkey_display(combo)}"


_MODIFIER_NAMES = {
    pynput_keyboard.Key.ctrl: "ctrl", pynput_keyboard.Key.ctrl_l: "ctrl", pynput_keyboard.Key.ctrl_r: "ctrl",
    pynput_keyboard.Key.alt: "alt", pynput_keyboard.Key.alt_l: "alt", pynput_keyboard.Key.alt_r: "alt",
    pynput_keyboard.Key.shift: "shift", pynput_keyboard.Key.shift_l: "shift", pynput_keyboard.Key.shift_r: "shift",
    pynput_keyboard.Key.cmd: "cmd", pynput_keyboard.Key.cmd_l: "cmd", pynput_keyboard.Key.cmd_r: "cmd",
}
_MODIFIER_ORDER = ("ctrl", "alt", "shift", "cmd")


def _open_hotkey_capture_popup(tracker):
    """'Press your new shortcut now' popup — records the next modifier(s) +
    key combo pressed and saves it as the quick-note hotkey."""
    if not _popup_lock.acquire(blocking=False):
        return  # a capture/hotkey popup is already open

    def _run():
        try:
            root = tk.Tk()
            root.title("Change Quick Note Hotkey")
            root.attributes("-topmost", True)
            root.resizable(False, False)
            def _report_callback_exception(exc_type, exc_value, exc_tb):
                msg = f"{exc_type.__name__}: {exc_value}"
                log_event(f"Hotkey popup error: {msg}")
                tracker.last_status = f"Hotkey change error: {msg}"
                try:
                    combo_lbl.config(text=f"Error: {msg}"[:60], fg="#f85149")
                except Exception:
                    pass
            root.report_callback_exception = _report_callback_exception

            w, h = 360, 190
            sw = ctypes.windll.user32.GetSystemMetrics(0)
            sh = ctypes.windll.user32.GetSystemMetrics(1)
            root.geometry(f"{w}x{h}+{(sw - w)//2}+{(sh - h)//2}")

            tk.Label(root, text="Press your new shortcut now…", font=("Segoe UI", 11)).pack(pady=(18, 6))
            combo_lbl = tk.Label(root, text="(waiting for keys)", font=("Segoe UI", 15, "bold"), fg="#58a6ff")
            combo_lbl.pack(pady=6)
            tk.Label(
                root, fg="#888",
                text="Needs at least one of Ctrl / Alt / Shift, plus a key.\n"
                     "Pick something uncommon — this doesn't block the\n"
                     "shortcut from also reaching whatever app has focus.",
                justify="center",
            ).pack()

            held = set()
            result = {"combo": None}

            def _held_prefix():
                parts = [f"<{m}>" for m in _MODIFIER_ORDER if m in held]
                return "+".join(parts)

            # pynput invokes these callbacks on its own listener thread, not the
            # Tk thread — widget updates must be marshaled via root.after(),
            # never touched directly here, or Tcl throws cross-thread errors.
            def on_press(key):
                mod = _MODIFIER_NAMES.get(key)
                if mod:
                    held.add(mod)
                    text = _held_prefix() + "+…"
                    root.after(0, lambda: combo_lbl.config(text=text, fg="#58a6ff"))
                    return
                if not held:
                    root.after(0, lambda: combo_lbl.config(text="Add Ctrl / Alt / Shift first", fg="#e3b341"))
                    return
                char = getattr(key, "char", None)
                if char:
                    main = char.lower()
                else:
                    main = f"<{str(key).split('.')[-1]}>"
                combo = _held_prefix() + "+" + main
                result["combo"] = combo
                root.after(0, lambda: combo_lbl.config(text=_hotkey_display(combo), fg="#3fb950"))
                listener.stop()

            def on_release(key):
                mod = _MODIFIER_NAMES.get(key)
                if mod and mod in held and result["combo"] is None:
                    held.discard(mod)
                    text = (_held_prefix() + "+…") if held else "(waiting for keys)"
                    root.after(0, lambda: combo_lbl.config(text=text))

            listener = pynput_keyboard.Listener(on_press=on_press, on_release=on_release)
            listener.start()

            def on_save():
                if not result["combo"]:
                    combo_lbl.config(text="Press a combo first", fg="#f85149")
                    return
                try:
                    _set_quick_note_hotkey(result["combo"], tracker)
                except Exception as e:
                    log_event(f"Hotkey save failed: {e}")
                    combo_lbl.config(text=f"Save failed: {e}"[:60], fg="#f85149")
                    return
                root.destroy()

            def on_cancel():
                listener.stop()
                root.destroy()

            btn_row = tk.Frame(root)
            btn_row.pack(side="bottom", pady=14)
            tk.Button(btn_row, text="Save", command=on_save).pack(side="left", padx=6)
            tk.Button(btn_row, text="Cancel", command=on_cancel).pack(side="left", padx=6)

            root.protocol("WM_DELETE_WINDOW", on_cancel)
            root.lift()
            root.focus_force()
            root.mainloop()
        except Exception as e:
            tracker.last_status = f"Hotkey change error: {e}"
        finally:
            _popup_lock.release()
    threading.Thread(target=_run, daemon=True).start()


# ══════════════════════════════════════════════════════════════════════════
# Tracker daemon + system tray (entry point)
# ══════════════════════════════════════════════════════════════════════════

class _LASTINPUTINFO(ctypes.Structure):
    _fields_ = [("cbSize", ctypes.c_uint), ("dwTime", ctypes.c_uint)]


def get_idle_seconds() -> float:
    lii = _LASTINPUTINFO()
    lii.cbSize = ctypes.sizeof(_LASTINPUTINFO)
    if not ctypes.windll.user32.GetLastInputInfo(ctypes.byref(lii)):
        return 0.0
    millis = ctypes.windll.kernel32.GetTickCount() - lii.dwTime
    return max(0.0, millis / 1000.0)


def get_active_window_info():
    hwnd = win32gui.GetForegroundWindow()
    if not hwnd:
        return None, None
    title = win32gui.GetWindowText(hwnd) or "(no title)"
    process = "Unknown"
    try:
        _, pid = win32process.GetWindowThreadProcessId(hwnd)
        process = psutil.Process(pid).name()
    except Exception:
        pass
    return process, title


def _make_icon_image(color="#58a6ff") -> Image.Image:
    img = Image.new("RGBA", (64, 64), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.ellipse((4, 4, 60, 60), fill=color)
    d.ellipse((22, 14, 34, 26), fill="white")   # simple clock hands mark
    d.line((28, 20, 28, 32), fill=color, width=3)
    d.line((28, 32, 38, 32), fill=color, width=3)
    return img


BACKUP_INTERVAL_SEC = 6 * 3600   # historical snapshots, spaced hours apart
LIVE_MIRROR_INTERVAL_SEC = 60    # near-current rolling mirror, refreshed about once a minute


class Tracker:
    def __init__(self):
        self.conn = None   # created inside loop() — must live on the thread that uses it
        self.paused = False
        self.running = True
        self.last_status = "Starting…"
        self._lock = threading.Lock()
        self._last_backup_time = 0
        self._last_mirror_time = 0
        self._escalation_capture = EscalationCapture()

    def loop(self):
        self.conn = self._start_healthy_connection()
        self._log_startup_gap()
        self._maybe_backup(force=True)
        self._maybe_mirror(force=True)

        while self.running:
            try:
                if self.paused:
                    self.last_status = "Paused"
                else:
                    self._sample_once()
                    self._maybe_backup()
                    self._maybe_mirror()
            except Exception as e:
                self.last_status = f"Error: {e}"
                log_event(f"Sampling error: {e}")
            time.sleep(POLL_INTERVAL_SEC)

    @staticmethod
    def _try_open():
        """get_conn() itself can throw if the file is corrupted badly enough
        that even the opening PRAGMAs fail — never let that crash the caller."""
        try:
            return get_conn()
        except Exception as e:
            log_event(f"Could not open database: {e}")
            return None

    def _start_healthy_connection(self):
        """Verifies the database is actually intact (and not suspiciously
        empty when a backup/mirror says it shouldn't be) before sampling
        begins — auto-restoring from the best available candidate (the live
        mirror first, since it's freshest, then the timestamped snapshots)
        rather than silently tracking into a broken or half-empty file."""
        conn = self._try_open()
        healthy = conn is not None and check_integrity(conn)
        sample_count = 0
        if healthy:
            try:
                sample_count = conn.execute("SELECT count(*) FROM samples").fetchone()[0]
            except Exception:
                healthy = False

        candidates = restore_candidates()
        suspiciously_empty = healthy and sample_count == 0 and bool(candidates)

        if healthy and not suspiciously_empty:
            return conn

        if not healthy:
            log_event("Database failed integrity check (or could not be opened) at startup.")
        elif suspiciously_empty:
            log_event(f"Database is empty but {len(candidates)} backup/mirror candidate(s) exist — "
                      f"the live file was likely deleted or replaced.")

        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass

        for candidate in candidates:
            try:
                restore_from_backup(candidate)
            except Exception as e:
                log_event(f"Restore attempt failed for {candidate}: {e}")
                continue
            restored_conn = self._try_open()
            if restored_conn is not None and check_integrity(restored_conn):
                log_event(f"Restored from: {candidate}")
                self.last_status = "Restored from backup — see tracker_events.log"
                return restored_conn
            if restored_conn is not None:
                restored_conn.close()
            log_event(f"Restore candidate failed integrity check: {candidate}")

        if not candidates:
            log_event("No backup or mirror available to restore from.")
        else:
            log_event("All restore candidates failed.")

        # Nothing usable — quarantine whatever's left (never delete it) and
        # start fresh rather than crash the whole tracker.
        quarantine_unusable_database()
        log_event("Unusable database quarantined — starting fresh, empty database.")
        self.last_status = "Database was unusable, started fresh — see tracker_events.log"
        fresh_conn = self._try_open()
        if fresh_conn is None:
            # get_conn() itself failing even against a brand-new file means
            # something is wrong beyond this app's control (disk full, the
            # folder isn't writable, etc.) — nothing more we can safely do.
            raise RuntimeError("Could not create a fresh database after quarantining the unusable one.")
        return fresh_conn

    def _log_startup_gap(self):
        try:
            last_ts = self.conn.execute("SELECT max(ts) FROM samples").fetchone()[0]
        except Exception:
            last_ts = None
        if not last_ts:
            log_event("Tracker starting — no prior samples.")
            return
        gap = time.time() - last_ts
        if gap > POLL_INTERVAL_SEC * 3:
            h, rem = divmod(int(gap), 3600)
            m = rem // 60
            log_event(f"Tracker starting — gap since last sample: {h}h {m}m "
                      f"(computer was likely off/asleep, or the tracker wasn't running).")
        else:
            log_event("Tracker starting.")

    def _maybe_backup(self, force: bool = False):
        now = time.time()
        if force or (now - self._last_backup_time >= BACKUP_INTERVAL_SEC):
            try:
                backup_now(self.conn)
                self._last_backup_time = now
            except Exception as e:
                log_event(f"Backup failed: {e}")

    def _maybe_mirror(self, force: bool = False):
        now = time.time()
        if force or (now - self._last_mirror_time >= LIVE_MIRROR_INTERVAL_SEC):
            try:
                backup_live_mirror(self.conn)
                self._last_mirror_time = now
            except Exception as e:
                log_event(f"Live mirror update failed: {e}")

    def _sample_once(self):
        idle_sec = get_idle_seconds()
        is_idle = idle_sec >= IDLE_THRESHOLD_SEC
        process, title = get_active_window_info()
        if process is None:
            return
        ts = int(time.time())
        with self._lock:
            self.conn.execute(
                "INSERT INTO samples (ts, process, title, idle) VALUES (?, ?, ?, ?)",
                (ts, process, title[:300], int(is_idle)),
            )
            self.conn.commit()
            try:
                self._escalation_capture.observe(self.conn, process, title)
            except Exception as e:
                log_event(f"Escalation auto-capture error: {e}")
        self.last_status = ("Idle" if is_idle else f"{process} — {title}")[:80]

    def toggle_pause(self):
        self.paused = not self.paused


_dashboard_state = {"httpd": None, "port": None}


def _open_dashboard(tracker: Tracker):
    def _work():
        try:
            if _dashboard_state["httpd"] is None:
                httpd, port = start_server()
                _dashboard_state["httpd"] = httpd
                _dashboard_state["port"] = port
                threading.Thread(target=httpd.serve_forever, daemon=True).start()
            webbrowser.open(f"http://127.0.0.1:{_dashboard_state['port']}/")
        except Exception as e:
            tracker.last_status = f"Dashboard error: {e}"
    threading.Thread(target=_work, daemon=True).start()


def _open_data_folder():
    os.startfile(BASE_DIR)


def _startup_shortcut_path():
    startup_dir = os.path.join(os.environ["APPDATA"], "Microsoft", "Windows", "Start Menu", "Programs", "Startup")
    return os.path.join(startup_dir, "Activity Tracker.lnk")


def _is_autostart_enabled():
    return os.path.exists(_startup_shortcut_path())


def _set_autostart(enabled: bool):
    shortcut_path = _startup_shortcut_path()
    if not enabled:
        if os.path.exists(shortcut_path):
            os.remove(shortcut_path)
        return
    import win32com.client
    pythonw_path = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
    if not os.path.exists(pythonw_path):
        pythonw_path = sys.executable
    shell = win32com.client.Dispatch("WScript.Shell")
    shortcut = shell.CreateShortcut(shortcut_path)
    shortcut.TargetPath = pythonw_path
    shortcut.Arguments = f'"{os.path.abspath(__file__)}"'
    shortcut.WorkingDirectory = BASE_DIR
    shortcut.Description = "Activity Tracker - auto-start at login"
    shortcut.Save()


# ── Self-update from GitHub ──────────────────────────────────────────────────
# Only ActivityTracker.py is ever downloaded; activity.db, settings and
# backups are never touched or uploaded.

UPDATE_REPO = "MajdB2025/activitytracker"
UPDATE_BRANCH = "main"
UPDATE_FILE = "ActivityTracker.py"
UPDATE_RESTART_DELAY_SEC = 30
UPDATE_FIRST_CHECK_DELAY_SEC = 60          # quiet background check after start…
UPDATE_CHECK_INTERVAL_SEC = 6 * 3600       # …and every 6 hours after that
UPDATE_TOKEN_PATH = os.path.join(BASE_DIR, "github_token.txt")
APP_VERSIONS_DIR = os.path.join(BACKUP_DIR, "app-versions")

_VERSION_RE = re.compile(rb'^APP_VERSION\s*=\s*["\']([^"\']+)["\']', re.M)
_update_state = {"available": None, "busy": False, "notified": None}

_MB_YESNO = 0x04
_MB_ICONWARNING = 0x30
_MB_ICONQUESTION = 0x20
_MB_ICONINFORMATION = 0x40
_MB_SETFOREGROUND = 0x10000
_MB_TOPMOST = 0x40000
_IDYES = 6


def _message_box(text: str, flags: int = _MB_ICONINFORMATION) -> int:
    """A plain Windows dialog, safe to show from any thread."""
    return ctypes.windll.user32.MessageBoxW(
        None, text, "Activity Tracker", flags | _MB_TOPMOST | _MB_SETFOREGROUND)


def _parse_version(v: str) -> tuple:
    return tuple(int(x) for x in re.findall(r"\d+", v))


def _read_update_token() -> str:
    token = os.environ.get("ACTIVITY_TRACKER_GITHUB_TOKEN", "").strip()
    if token:
        return token
    try:
        with open(UPDATE_TOKEN_PATH, "r", encoding="utf-8") as f:
            return f.read().strip()
    except OSError:
        return ""


def _fetch_latest_source() -> bytes:
    # The contents API (not raw.githubusercontent.com) so a fresh push is seen
    # at once rather than after the CDN cache expires, and so a token works
    # for a private repository.
    url = f"https://api.github.com/repos/{UPDATE_REPO}/contents/{UPDATE_FILE}?ref={UPDATE_BRANCH}"
    headers = {
        "Accept": "application/vnd.github.raw",
        "User-Agent": "ActivityTracker-Updater",
        "Cache-Control": "no-cache",
    }
    token = _read_update_token()
    if token:
        headers["Authorization"] = f"Bearer {token}"
    try:
        with urllib.request.urlopen(urllib.request.Request(url, headers=headers), timeout=30) as r:
            return r.read()
    except urllib.error.HTTPError as e:
        if e.code in (401, 403, 404):
            hint = ("the access token in github_token.txt was refused" if token else
                    "if the repository is private, put a read-only access token in "
                    "github_token.txt next to ActivityTracker.py")
            raise RuntimeError(f"GitHub answered HTTP {e.code} — {hint}.") from e
        raise RuntimeError(f"GitHub answered HTTP {e.code}.") from e
    except urllib.error.URLError as e:
        raise RuntimeError(f"Could not reach GitHub ({e.reason}). Check the internet connection.") from e


def check_for_update():
    """Returns (version_on_github, new_source_or_None). The source is only
    returned when GitHub has a higher APP_VERSION than this file."""
    src = _fetch_latest_source()
    m = _VERSION_RE.search(src)
    if not m:
        raise RuntimeError("The file on GitHub has no APP_VERSION line, so it was not installed.")
    remote = m.group(1).decode("ascii", "replace")
    if _parse_version(remote) > _parse_version(APP_VERSION):
        return remote, src
    return remote, None


def _install_update(src: bytes, new_version: str) -> str:
    """Checks the download is complete, valid Python, keeps a copy of the
    running file, then swaps the new one in. Returns the backup path."""
    compile(src, UPDATE_FILE, "exec")     # raises on a truncated/broken download
    target = os.path.abspath(__file__)
    os.makedirs(APP_VERSIONS_DIR, exist_ok=True)
    backup = os.path.join(
        APP_VERSIONS_DIR,
        f"ActivityTracker-v{APP_VERSION}-{datetime.now().strftime('%Y%m%d-%H%M%S')}.py")
    shutil.copy2(target, backup)
    tmp = target + ".new"
    with open(tmp, "wb") as f:
        f.write(src)
    os.replace(tmp, target)
    log_event(f"Updated ActivityTracker.py v{APP_VERSION} -> v{new_version} (old copy: {backup})")
    return backup


def _relaunch_self():
    pythonw = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
    exe = pythonw if os.path.exists(pythonw) else sys.executable
    flags = subprocess.DETACHED_PROCESS | subprocess.CREATE_NEW_PROCESS_GROUP
    subprocess.Popen([exe, os.path.abspath(__file__), "--restarted"],
                     cwd=BASE_DIR, close_fds=True, creationflags=flags)


def _update_menu_text(item) -> str:
    if _update_state["available"]:
        return f"⬆ Install update v{_update_state['available']}…"
    return "Check for updates…"


def _user_check_for_update(tracker, icon, request_restart):
    """Tray "Check for updates…": asks before installing, then restarts the
    tracker UPDATE_RESTART_DELAY_SEC seconds later."""
    if _update_state["busy"]:
        return
    _update_state["busy"] = True
    try:
        tracker.last_status = "Checking for updates…"
        try:
            remote, src = check_for_update()
        except Exception as e:
            log_event(f"Update check failed: {e}")
            tracker.last_status = "Update check failed"
            _message_box(f"Could not check for updates.\n\n{e}", _MB_ICONWARNING)
            return
        if src is None:
            _update_state["available"] = None
            icon.update_menu()
            tracker.last_status = f"Up to date (v{APP_VERSION})"
            _message_box(f"You already have the latest version (v{APP_VERSION}).")
            return
        _update_state["available"] = remote
        icon.update_menu()
        answer = _message_box(
            f"A new version is available.\n\n"
            f"Installed:  v{APP_VERSION}\nNew:          v{remote}\n\n"
            f"Install it now? Your data is not affected. The tracker will restart "
            f"by itself {UPDATE_RESTART_DELAY_SEC} seconds after installing.",
            _MB_YESNO | _MB_ICONQUESTION)
        if answer != _IDYES:
            tracker.last_status = f"Update v{remote} available"
            return
        try:
            _install_update(src, remote)
        except Exception as e:
            log_event(f"Update install failed: {e}")
            tracker.last_status = "Update install failed"
            _message_box(f"The update could not be installed; nothing was changed.\n\n{e}",
                         _MB_ICONWARNING)
            return
    finally:
        _update_state["busy"] = False

    try:
        icon.notify(f"Version {remote} installed. The tracker restarts in "
                    f"{UPDATE_RESTART_DELAY_SEC} seconds.", "Activity Tracker update")
    except Exception:
        pass
    for left in range(UPDATE_RESTART_DELAY_SEC, 0, -1):
        tracker.last_status = f"Updated to v{remote} — restarting in {left}s"
        time.sleep(1)
    request_restart()


def _background_update_checker(tracker, icon):
    """Quietly looks for a new version; only changes the menu text and shows
    one tray notification per new version. Never installs on its own."""
    time.sleep(UPDATE_FIRST_CHECK_DELAY_SEC)
    while tracker.running:
        if not _update_state["busy"]:
            try:
                remote, src = check_for_update()
                _update_state["available"] = remote if src is not None else None
                icon.update_menu()
                if src is not None and _update_state["notified"] != remote:
                    _update_state["notified"] = remote
                    icon.notify(f"Version {remote} is available. Right-click the tray icon → "
                                f"Install update.", "Activity Tracker update")
            except Exception as e:
                log_event(f"Background update check failed: {e}")
        time.sleep(UPDATE_CHECK_INTERVAL_SEC)


def main():
    if "--restarted" in sys.argv:
        time.sleep(3)   # let the previous copy finish exiting and free its port
    tracker = Tracker()
    t = threading.Thread(target=tracker.loop, daemon=True)
    t.start()
    # Quick-capture (global Ctrl+T hotkey + double-click hook) starts OFF —
    # it's the part of this app that looks like a keylogger to antivirus
    # heuristics, so it only runs once you turn it on from the tray menu.

    def on_pause(icon, item):
        tracker.toggle_pause()

    def on_autostart(icon, item):
        _set_autostart(not _is_autostart_enabled())

    def on_toggle_capture(icon, item):
        toggle_quick_capture(tracker)

    def on_change_hotkey(icon, item):
        _open_hotkey_capture_popup(tracker)

    def on_quick_note(icon, item):
        _open_capture_popup("", tracker)

    def on_toggle_open_on_start(icon, item):
        _settings["open_dashboard_on_start"] = not _settings.get("open_dashboard_on_start", True)
        _save_settings()

    def on_dashboard(icon, item):
        _open_dashboard(tracker)

    def on_folder(icon, item):
        _open_data_folder()

    def on_backup_now(icon, item):
        def _work():
            try:
                # No conn passed — backup_now() opens its own connection on
                # this thread. tracker.conn belongs to the loop() thread and
                # SQLite connections can't be shared across threads.
                path = backup_now()
                log_event(f"Manual backup: {path}")
                tracker.last_status = "Backup created"
            except Exception as e:
                tracker.last_status = f"Backup failed: {e}"
        threading.Thread(target=_work, daemon=True).start()

    def on_quit(icon, item):
        # Verify the live mirror actually matches the live data before we
        # let the process exit — sync it first if it doesn't. Uses its own
        # connection (not tracker.conn) since this runs on the tray's own
        # thread, not the one that owns tracker.conn.
        log_event("Tracker stopping via Quit — verifying backup sync…")
        try:
            check_conn = get_conn()
            if mirror_matches(check_conn):
                log_event("Backup mirror already in sync — safe to close.")
            else:
                log_event("Backup mirror out of sync — syncing before exit.")
                backup_live_mirror(check_conn)
                if mirror_matches(check_conn):
                    log_event("Backup mirror synced successfully — safe to close.")
                else:
                    log_event("WARNING: backup mirror still out of sync after re-sync attempt.")
            check_conn.close()
        except Exception as e:
            log_event(f"Pre-quit sync check failed: {e}")
        tracker.running = False
        icon.stop()

    restart = {"requested": False}

    def request_restart():
        log_event("Restarting after update…")
        restart["requested"] = True
        on_quit(icon, None)

    def on_check_update(icon, item):
        threading.Thread(target=_user_check_for_update,
                         args=(tracker, icon, request_restart), daemon=True).start()

    icon = pystray.Icon(
        "activity-tracker",
        _make_icon_image(),
        "Activity Tracker — starting…",
        menu=pystray.Menu(
            pystray.MenuItem(lambda item: f"Now: {tracker.last_status}", None, enabled=False),
            pystray.Menu.SEPARATOR,
            pystray.MenuItem("Pause / Resume tracking", on_pause,
                              checked=lambda item: tracker.paused),
            pystray.MenuItem("Start automatically at login", on_autostart,
                              checked=lambda item: _is_autostart_enabled()),
            pystray.MenuItem("Open dashboard when the tracker starts", on_toggle_open_on_start,
                              checked=lambda item: _settings.get("open_dashboard_on_start", True)),
            pystray.MenuItem(
                lambda item: f"Enable Quick Note Capture ({_hotkey_display(current_hotkey())} / double-click)",
                on_toggle_capture, checked=lambda item: is_quick_capture_enabled()),
            pystray.MenuItem("Change Quick Note Hotkey…", on_change_hotkey),
            pystray.MenuItem("📝 Add Quick Note  (works even when capture is off)", on_quick_note),
            pystray.MenuItem("📅 Open Dashboard", on_dashboard),
            pystray.MenuItem("💾 Backup Now", on_backup_now),
            pystray.MenuItem("Open Data Folder", on_folder),
            pystray.Menu.SEPARATOR,
            pystray.MenuItem(_update_menu_text, on_check_update),
            pystray.MenuItem(f"Version {APP_VERSION}", None, enabled=False),
            pystray.Menu.SEPARATOR,
            pystray.MenuItem("Quit", on_quit),
        ),
    )

    def _tooltip_updater():
        while tracker.running:
            try:
                icon.title = f"Activity Tracker — {tracker.last_status}"[:127]
            except Exception:
                pass
            time.sleep(3)

    threading.Thread(target=_tooltip_updater, daemon=True).start()
    threading.Thread(target=_background_update_checker, args=(tracker, icon), daemon=True).start()
    # Saves right-clicking the tray icon after every restart or new version.
    if _settings.get("open_dashboard_on_start", True):
        _open_dashboard(tracker)
    icon.run()
    if restart["requested"]:
        _relaunch_self()


if __name__ == "__main__":
    main()
