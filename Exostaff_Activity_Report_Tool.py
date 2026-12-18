"""
Activity Report Tool

-----------------------
Changes vs v3:
  - [NEW] Real-time date field validation (red border on invalid format)
  - [NEW] Unsaved-changes guard on window close
  - [NEW] Undo stack for last action (Delete / Save / Import / Reset)
  - [NEW] Live search/filter bar above Treeview
  - [NEW] Dynamic template discovery via glob (no hardcoded filename)
  - [NEW] Auto-backup every 10 saves to backups/ folder
  - [NEW] Stale lock detection via PID (auto-clears orphan locks)
  - [NEW] Help → View Log window
  - [NEW] Dark-mode aware colours (follows system theme on Windows/macOS)
  - [NEW] Keyboard shortcuts: Ctrl+S save, Ctrl+Z undo, Del delete row, F5 refresh
  - [NEW] Monthly statistics panel (person-days per user/task)
  - [NEW] Export to .xlsx with formatting and totals
  - [NEW] Next-week planned activities editor (separate window, saved to next_week_plan.json)
  - [NEW] Weekly email includes next-week plan when available
"""

import io
import importlib
import json
import re
import math
import csv
import os
import sys
import socket
import time
import logging
import traceback
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path
import zipfile
import shutil
from lxml import etree
import tkinter as tk
from tkinter import ttk, messagebox, filedialog, scrolledtext

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

# ---------------------------------------------------------------------------
# Logging
# ---------------------------------------------------------------------------
# Logging: basic setup without file handler (added when IO folder is set)
logging.basicConfig(
    level=logging.WARNING,
    format="%(asctime)s %(levelname)s %(funcName)s: %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
log = logging.getLogger(__name__)
_log_file_handler: logging.FileHandler | None = None

def setup_log_file() -> None:
    """Add file handler once IO folder is known."""
    global _log_file_handler
    if _log_file_handler:
        log.removeHandler(_log_file_handler)
    try:
        _log_file_handler = logging.FileHandler(log_file(), encoding="utf-8")
        _log_file_handler.setFormatter(logging.Formatter(
            "%(asctime)s %(levelname)s %(funcName)s: %(message)s",
            datefmt="%Y-%m-%d %H:%M:%S",
        ))
        log.addHandler(_log_file_handler)
    except Exception:
        pass

# ---------------------------------------------------------------------------
# Configuration / constants
# ---------------------------------------------------------------------------
APP_TITLE         = "Activity Report Tool"


def _build_info() -> dict:
    """build_info.json, written by build.bat (update_version.py) and bundled into
    the exe: version and release folder of the build. Not in git, so a build
    never modifies this file. Running from source without it: the defaults."""
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    try:
        return json.loads((base / "build_info.json").read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


_BUILD = _build_info()
APP_VERSION       = _BUILD.get("version", "1.2.6")
# Release folder (VERSION.txt, EXE_LOCATION.txt, exe), set by build.bat.
# "~" = the user's home, so a OneDrive folder resolves on every PC.
RELEASE_DIR       = _BUILD.get("release_dir", "~/OneDrive - eumetsat.int/Exostaff Report Generator")
UPDATE_CHECK_MS   = 4 * 60 * 60 * 1000   # re-check for a new release while open
SAVE_BACKUP_EVERY = 10

# ---------------------------------------------------------------------------
# All data files live in the user-selected IO folder.
# app_state.json and activity_report.lock stay next to the exe (always local).
# ---------------------------------------------------------------------------

def _exe_dir() -> Path:
    """Folder containing the executable (or script during dev)."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).parent
    return Path(__file__).parent

# app_state.json stays local — per-user preferences (last user, io folder path)
APP_STATE_FILE = _exe_dir() / "app_state.json"

# LOCK_FILE lives in the IO folder — shared across users on the network
def lock_file() -> Path:
    return (_io_root / "activity_report.lock") if _io_root else _exe_dir() / "activity_report.lock"

# These live in the IO folder — set via set_io_dir()
_io_root: Path | None = None


def get_io_root() -> Path | None:
    return _io_root


def set_io_dir(io_dir: str) -> None:
    """Set the working IO folder. All data files will be stored here."""
    global _io_root
    if io_dir:
        p = Path(io_dir)
        if p.name.lower() == "weekly_reports":
            p = p.parent
        _io_root = p
        _io_root.mkdir(parents=True, exist_ok=True)
        # Create default config files if missing
        create_default_config()
        reload_holidays()


def require_io_dir() -> bool:
    """Return True if IO folder is set, otherwise show error dialog."""
    if _io_root:
        return True
    from tkinter import messagebox
    messagebox.showerror(
        "No folder selected",
        "Please set the Working folder first.\n\n"
        "Use File → Working folder… in the menu.",
    )
    return False


def data_file() -> Path:
    return (_io_root / "activities_current.json") if _io_root else _exe_dir() / "activities_current.json"


def weekly_dir() -> Path:
    d = (_io_root / "weekly_reports") if _io_root else _exe_dir() / "weekly_reports"
    d.mkdir(exist_ok=True)
    return d


def backups_dir() -> Path:
    d = (_io_root / "backups") if _io_root else _exe_dir() / "backups"
    d.mkdir(exist_ok=True)
    return d


def next_week_file() -> Path:
    return (_io_root / "next_week_plan.json") if _io_root else _exe_dir() / "next_week_plan.json"


def log_file() -> Path:
    """Log file goes in logs/ subfolder of io_root."""
    if _io_root:
        logs_dir = _io_root / "logs"
        logs_dir.mkdir(exist_ok=True)
        return logs_dir / "activity_report.log"
    return _exe_dir() / "activity_report.log"


def _release_dirs() -> list[Path]:
    """Where to look for a published release: the folder baked in at build
    time first, then the user's working folder (old behaviour)."""
    dirs: list[Path] = []
    if RELEASE_DIR:
        dirs.append(Path(os.path.expanduser(RELEASE_DIR)))
    if _io_root:
        dirs.append(_io_root)
    return dirs


def release_dir() -> Path | None:
    """First candidate folder that actually contains VERSION.txt."""
    for d in _release_dirs():
        try:
            if (d / "VERSION.txt").is_file():
                return d
        except OSError:
            continue
    return None


def _parse_version(v: str) -> tuple:
    try:
        return tuple(int(x) for x in v.strip().lstrip("vV").split("."))
    except ValueError:
        return (0,)


def check_version() -> tuple[str, bool]:
    """Read the published VERSION.txt. Returns (latest_version, update_available).
    Never writes VERSION.txt — that is the build script's job.
    """
    try:
        d = release_dir()
        if d is None:
            log.warning("check_version: VERSION.txt not found in %s", _release_dirs())
            return APP_VERSION, False
        latest = (d / "VERSION.txt").read_text(encoding="utf-8-sig").strip()
        if not latest:
            log.warning("check_version: VERSION.txt is empty in %s", d)
            return APP_VERSION, False
        update_available = _parse_version(latest) > _parse_version(APP_VERSION)
        log.warning("check_version: release=%s (%s) local=%s update=%s",
                    latest, d, APP_VERSION, update_available)
        return latest, update_available
    except Exception as exc:
        log.warning("check_version failed: %s", exc)
        return APP_VERSION, False


def get_latest_exe_path() -> tuple[Path | None, str]:
    """Locate the published exe. Returns (path, error message).
    EXE_LOCATION.txt may hold an absolute path from the build PC
    (C:\\Users\\<builder>\\...), so only its FILE NAME is trusted and it is
    looked up next to EXE_LOCATION.txt, wherever the folder is synced."""
    d = release_dir()
    if d is None:
        return None, "Release folder not found (VERSION.txt missing)."
    loc = d / "EXE_LOCATION.txt"
    try:
        # written by build.bat in the console code page: only the (ASCII)
        # file name is used, so undecodable folder names don't matter
        text = loc.read_bytes().decode("utf-8", errors="replace")
        name = Path(text.strip().replace("\\", "/")).name
    except OSError:
        return None, f"EXE_LOCATION.txt not found in:\n{d}"
    # The exe may live in the exe folder while VERSION.txt is in the data folder
    exe = next((c / name for c in [d] + _release_dirs() if (c / name).is_file()), d / name)
    if not exe.is_file():
        return None, (f"{name} is not (yet) available in:\n{d}\n\n"
                      "If the folder is synced by OneDrive, the new version may still "
                      "be downloading — try again in a few minutes.")
    # EXE_SHA256.txt (written by build.bat): the exe must be the new one, not the
    # old one still there because OneDrive synced VERSION.txt first
    for folder in dict.fromkeys([d, exe.parent]):
        try:
            expected = (folder / "EXE_SHA256.txt").read_text(encoding="utf-8-sig").split()[0].lower()
        except (OSError, IndexError):
            continue
        if file_sha256(exe) != expected:
            return None, (f"{name} in:\n{exe.parent}\nis not the new version yet.\n\n"
                          "If the folder is synced by OneDrive, the new version may still "
                          "be downloading — try again in a few minutes.")
        break
    return exe, ""


def file_sha256(path: Path) -> str:
    import hashlib
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for block in iter(lambda: f.read(1 << 20), b""):
            h.update(block)
    return h.hexdigest()


_VERSION_SUFFIX = re.compile(r"_(\d+\.\d+\.\d+)$")


def updated_exe_path(current: Path, published: str) -> Path:
    """Where the new exe goes: in place of the running one. A name that carries
    a version (ActivityReportTool_1.2.2.exe, copied by hand from an older
    release) takes the name of the published exe (ActivityReportTool.exe), so
    that it does not keep saying an old version; any other name stays."""
    if _VERSION_SUFFIX.search(current.stem):
        return current.with_name(published)
    return current


def update_launcher_script(tmp: Path, dst: Path, target: Path) -> str:
    """Batch file run after the tool closes: puts the new exe (tmp) at target,
    removing the old one (dst) when the name changes. Retries for up to ~60 s:
    a --onefile exe can stay locked for a while after the window closes
    (temp-dir cleanup, antivirus scan). Does NOT restart the tool (avoids the
    DLL-in-use error of --onefile): the user reopens it."""
    if target == dst:
        steps = (f'move /y "{tmp}" "{dst}" >nul 2>&1\r\n'
                 'if not errorlevel 1 goto done\r\n')
    else:
        steps = (f'if exist "{tmp}" move /y "{tmp}" "{target}" >nul 2>&1\r\n'
                 f'if exist "{dst}" del /f "{dst}" >nul 2>&1\r\n'
                 f'if not exist "{tmp}" if not exist "{dst}" goto done\r\n')
    return ('@echo off\r\n'
            'chcp 65001 >nul\r\n'
            'set /a n=0\r\n'
            ':retry\r\n'
            'timeout /t 2 /nobreak >nul\r\n'
            + steps +
            'set /a n+=1\r\n'
            'if %n% lss 30 goto retry\r\n'
            'exit /b 1\r\n'
            ':done\r\n'
            'del "%~f0"\r\n')


def auto_update(on_progress=None) -> tuple[bool, str]:
    """Copy the latest exe from share to local, replacing current exe.
    Returns (success, message).
    on_progress(msg) called with status updates.
    """
    import shutil

    def progress(msg):
        if on_progress:
            on_progress(msg)

    # Find latest exe on share
    progress("Locating new version…")
    src, err = get_latest_exe_path()
    if not src:
        return False, err

    # Only works as compiled exe
    if not getattr(sys, "frozen", False):
        return False, "Auto-update only works when running as compiled exe."

    dst = Path(sys.executable)
    try:
        same = src.resolve() == dst.resolve() or os.path.samefile(src, dst)
    except OSError:
        same = False
    if same:
        return False, ("You are running the exe directly from the shared folder.\n"
                       "Copy it to your PC (e.g. Desktop) and start it from there.")
    progress("Copying from share…")

    # Copy new exe to a temp file next to current exe
    tmp = dst.with_name(dst.stem + "_new.exe")
    try:
        shutil.copy2(str(src), str(tmp))
    except Exception as exc:
        return False, f"Failed to copy new exe:\n{exc}"

    # Launcher bat: waits for this process to exit, then puts the new exe in place
    target = updated_exe_path(dst, src.name)
    launcher = dst.parent / "_update_launcher.bat"
    bat = update_launcher_script(tmp, dst, target)
    import subprocess
    try:
        launcher.write_bytes(bat.encode("utf-8"))
        subprocess.Popen(
            ["cmd", "/c", str(launcher)],
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
    except Exception as exc:
        tmp.unlink(missing_ok=True)
        return False, (f"Could not prepare the update in:\n{dst.parent}\n\n{exc}\n\n"
                       "Copy the new exe by hand from the shared folder.")
    return True, f"ok_close:{target}"


def config_dir() -> Path:
    d = (_io_root / "config") if _io_root else _exe_dir() / "config"
    d.mkdir(exist_ok=True)
    return d


def users_file() -> Path:
    return config_dir() / "users.txt"


def tasks_file() -> Path:
    return config_dir() / "tasks.txt"


def holidays_file() -> Path:
    return config_dir() / "holidays.txt"


def report_params_file() -> Path:
    return config_dir() / "report_params.txt"


HOLIDAYS_TEMPLATE = """# EUMETSAT Public Holidays
# Format: YYYY-MM-DD | Description
# Lines starting with # are comments

# 2026
2026-01-01 | New Years Day
2026-02-16 | Rosenmontag
2026-04-03 | Good Friday
2026-04-06 | Easter Monday
2026-05-01 | Labour Day
2026-05-14 | Ascension Day
2026-05-15 | Ascension Day Extension
2026-05-25 | Whit Monday
2026-06-04 | Corpus Christi
2026-06-05 | Corpus Christi Extension
2026-10-05 | Republic Day Portugal
2026-10-26 | National Day Austria
2026-12-24 | Christmas Eve
2026-12-25 | Christmas Day
2026-12-31 | New Year\'s Eve

# 2027
2027-01-01 | New Year\'s Day
2027-02-08 | Rosenmontag
2027-03-26 | Good Friday
2027-03-29 | Easter Monday
2027-05-06 | Ascension Day
2027-05-07 | Ascension Day Extension
2027-05-17 | Whit Monday
2027-05-27 | Corpus Christi
2027-05-28 | Corpus Christi Extension
2027-09-06 | Unification Day Bulgaria
2027-10-29 | Republic Day Türkiye
2027-12-24 | Christmas Eve (pm, 1/2 day)
2027-12-27 | Christmas Day Extension
2027-12-28 | Christmas 2nd Day Extension
2027-12-31 | New Year\'s Eve
"""


# ---------------------------------------------------------------------------
# OneDrive: a shared file "online only" that OneDrive cannot download on this
# PC (paused, not running, low resources) fails with errno 22 / a cloud-file
# Windows error. Noted here and shown once to the user with what to do.
# ---------------------------------------------------------------------------

ONEDRIVE_HELP = ("OneDrive could not provide these shared files on this PC (they are \"online only\" and "
                 "could not be downloaded):\n\n{files}\n\nWhat to do:\n"
                 "1. Restart OneDrive: cloud icon at the bottom right → Settings → Quit OneDrive, then "
                 "start OneDrive again from the Start menu.\n"
                 "2. Check that there is free space on C:.\n"
                 "3. Right-click the working folder → \"Always keep on this device\".\n"
                 "Then close and reopen the tool.")
cloud_errors: list[str] = []   # names of the shared files OneDrive could not provide


def is_cloud_error(exc: BaseException) -> bool:
    if not isinstance(exc, OSError):
        return False
    winerror = getattr(exc, "winerror", None)
    return exc.errno == 22 or (winerror is not None and 358 <= winerror <= 410)


def note_cloud_error(path, exc: BaseException) -> bool:
    """Record a OneDrive failure on a shared file; True if it was one."""
    if not is_cloud_error(exc):
        return False
    name = Path(path).name
    if name not in cloud_errors:
        cloud_errors.append(name)
    log.warning("OneDrive could not provide %s: %s", path, exc)
    return True


def read_config_text(path: Path) -> str:
    """Read a hand-edited config file: UTF-8 with or without BOM (Notepad),
    falling back to Windows ANSI. A BOM would otherwise turn the first
    comment line into a user, and ANSI accents (e.g. "Nicolò") crashed
    the tool at startup."""
    try:
        data = path.read_bytes()
    except OSError as exc:
        note_cloud_error(path, exc)
        raise
    try:
        return data.decode("utf-8-sig")
    except UnicodeDecodeError:
        return data.decode("cp1252", errors="replace")


_YEAR_LINE = re.compile(r"^#?\s*(\d{4})\b")
# The EUMETSAT list as sent around: "Friday, 24 December pm (1/2 day)<TAB>Christmas Eve"
_LISTED_DAY = re.compile(r"^(?:[A-Za-z]+,?\s+)?(\d{1,2})\s+([A-Za-z]+)(?:\s+(\d{4}))?\s*(.*?)"
                         r"(?:\s*\|\s*|\t+|\s{2,})(.+)$")

# Lines of holidays.txt the last load could not read (shown when it is saved)
holiday_lines_ignored: list[str] = []


def parse_holiday_line(line: str, year: int | None) -> tuple[date, str] | None:
    """(date, description) of one line of holidays.txt, or None.

    "2026-12-25 | Xmas", "2026-12-25<TAB>Xmas", "25/12/2026 Xmas", or as in the
    EUMETSAT list "Friday, 25 December<TAB>Christmas Day" with the year of the
    last year line above ("# 2027" or "2027")."""
    parts = re.split(r"\s*\|\s*|\t+|\s+", line, maxsplit=1)
    try:
        return safe_date(parts[0]), parts[1].strip() if len(parts) > 1 else ""
    except ValueError:
        pass
    m = _LISTED_DAY.match(line)
    if not m:
        return None
    day, month, own_year, extra, desc = m.groups()
    try:
        month_no = datetime.strptime(month[:3].title(), "%b").month
        d = date(int(own_year or year), month_no, int(day))
    except (TypeError, ValueError):
        return None
    desc = " ".join(desc.split())
    extra = " ".join(extra.split())
    return d, f"{desc}, {extra}" if extra else desc   # "Christmas Eve, pm (1/2 day)"


def load_holidays() -> dict[date, str]:
    """Load holidays from config/holidays.txt. Returns {date: description}."""
    global holiday_lines_ignored
    holiday_lines_ignored = []
    hf = holidays_file()
    if not hf.exists():
        return {}
    result: dict[date, str] = {}
    year = None
    for line in read_config_text(hf).splitlines():
        line = line.replace("\u00a0", " ").strip()
        if not line:
            continue
        m = _YEAR_LINE.match(line)
        if m and (line.startswith("#") or line == m.group(1)):
            year = int(m.group(1))   # "# 2027" / "2027": year of the lines below
            continue
        if line.startswith("#"):
            continue
        found = parse_holiday_line(line, year)
        if found is None:
            log.warning("holidays.txt: line not understood, ignored: %r", line)
            holiday_lines_ignored.append(line)
            continue
        result[found[0]] = found[1]
    return result


# Global holiday cache — reloaded when IO folder changes
_holidays: dict[date, str] = {}


def reload_holidays() -> None:
    global _holidays
    _holidays = load_holidays()


# ---------------------------------------------------------------------------
# Config file templates
# ---------------------------------------------------------------------------

USERS_TEMPLATE = """# List of users — one per line
# Format: First LASTNAME
# Lines starting with # are comments
Bruno MORABITO
Fabio CIALFI
"""

TASKS_TEMPLATE = """
# Task list — one per line
# Format: task_no | Task description | Project | WP | Initials (space-separated)
# Project must be: EPS-Sterna, EPS-Aeolus, Common, or SLM
# WP: WP6, WP7, or SLM (SLM tasks use SLM as both Project and WP)
# Lines starting with # are comments
#
# ── WP6 / EPS-Sterna ────────────────────────────────────────────────────────
1  | Contribution to the closure of any follow-on actions triggered by the EPS-Sterna Ground Segment PDR | EPS-Sterna | WP6 | BrM FaC
2  | Support refining/maintaining the EPS-Sterna MSRD and GSRD VCDs and harmonisation of the lower level VCDs | EPS-Sterna | WP6 | BrM FaC
3  | Support advancing and completion of EPS-Sterna interface or any other documents during detailed design required for GS or System CDR | EPS-Sterna | WP6 | BrM FaC
4  | Contribute to EPS-Sterna RF Suitcase and NDIU documentation and refine the existing ones as necessary | EPS-Sterna | WP6 | BrM FaC
5  | Contribution to EPS-Sterna RF compatibility verification activities and documentation | EPS-Sterna | WP6 | BrM FaC
6  | Complete RF characterisation/compatibility testing based on Arctic Weather Satellite signal recording and replaying and generate all test documentation needed | EPS-Sterna | WP6 | BrM FaC
7  | Contribute to the preparation of test plans and test specifications for EPS-Sterna System Verification activities involving RF suitcase and NDIU | EPS-Sterna | WP6 | BrM FaC
8  | Contribution to EPS-Sterna IV&V campaigns planning and related documentation | EPS-Sterna | WP6 | BrM FaC
#
# ── WP6 / EPS-Aeolus ────────────────────────────────────────────────────────
9  | Maintenance of EPS-Aeolus System and Ground Segment VCDs exported from DOORS/VERDI | EPS-Aeolus | WP6 | BrM FaC
10 | Maintenance of EPS-Aeolus System and GS IV&V Plan, Space-to-Ground IRD and RF Suitcases Requirements Document | EPS-Aeolus | WP6 | BrM FaC
11 | Support the maintenance and update of the EPS-Aeolus ESA SSRD DOORS module | EPS-Aeolus | WP6 | BrM FaC MaB
12 | Support the maintenance and update of the EPS-Aeolus SRD DOORS module including generation of Trace document | EPS-Aeolus | WP6 | BrM FaC
#
# ── WP6 / Common ────────────────────────────────────────────────────────────
13 | Contribution to design activities linked to system modelling and architecture | Common | WP6 | BrM FaC
14 | Contribution to the requirement traceability and maintenance | Common | WP6 | BrM FaC
15 | Contribute to the update and maintenance of system and/or ground segment technical budgets | Common | WP6 | BrM FaC
16 | Participation in any necessary meeting to progress on the design/definition of EPS-Aeolus and EPS-Sterna ground segment, system and/or IV&V activities | Common | WP6 | BrM FaC
17 | Preparation of presentations summarizing outcome of discussions and analysis on the work being done | Common | WP6 | BrM FaC MaB
18 | Support preparation activities for the future project reviews (e.g. SRR-2 of EPS-Aeolus, GS-CDR, System CDR of EPS-Sterna or similar) | Common | WP6 | BrM FaC
19 | Provide Systems Engineering support to the EPS-Aeolus Ground Segment System Engineer in other areas as required | Common | WP6 | BrM FaC
#
# ── WP7 / EPS-Sterna ────────────────────────────────────────────────────────
1  | Contribution to the development and verification of the EPS-Sterna SATSIM and exploitation of the SATSIM prototype as a pre-available tool for the operations preparation activities | EPS-Sterna | WP7 | MaB
2  | Contribution to the preparation of the EPS-Sterna operations preparation documentation as needed (e.g. Flight Operations Procedures (FOP), populating the operation static data (OSD), the operation baseline documentation (OBD) database) | EPS-Sterna | WP7 | MaB
3  | Contribution to the preparation of the EPS-Sterna operational validation documentation as needed (e.g. pre-SVT, SVT, OSV test documentation (specification, procedure, report) | EPS-Sterna | WP7 | MaB
4  | Contribution to the EPS-Sterna LEOP & SIOV planning as necessary | EPS-Sterna | WP7 | MaB
5  | Preparation of presentations summarizing outcome of discussions and analyses on the work being done | EPS-Sterna | WP7 | MaB
6  | Support/Contribute preparation activities for the EPS-Sterna project reviews from operations preparation point of view (e.g. GS-CDR, System CDR or similar) | EPS-Sterna | WP7 | MaB
#
# ── SLM ─────────────────────────────────────────────────────────────────────
1  | Weekly report identifying the progress and status of the activities carried out | SLM | SLM | BrM FaC MaB
2  | Work package report to be submitted together with any invoice | SLM | SLM | BrM FaC MaB
"""


def create_default_config() -> None:
    """Create default config files if they don't exist."""
    uf = users_file()
    if not uf.exists():
        uf.write_text(USERS_TEMPLATE, encoding="utf-8")
    tf = tasks_file()
    if not tf.exists():
        tf.write_text(TASKS_TEMPLATE, encoding="utf-8")
    hf = holidays_file()
    if not hf.exists():
        hf.write_text(HOLIDAYS_TEMPLATE, encoding="utf-8")


def load_users_from_config() -> list[str]:
    """Load user list from config/users.txt."""
    uf = users_file()
    if not uf.exists():
        return []
    users, seen = [], set()
    for line in read_config_text(uf).splitlines():
        line = line.strip()
        key = " ".join(line.split()).casefold()
        # the same person written twice ("fabio cialfi"): first spelling wins
        if line and not line.startswith("#") and key not in seen:
            seen.add(key)
            users.append(line)
    return users


def _looks_like_initials(text: str) -> bool:
    import re
    tokens = text.split()
    return bool(tokens) and all(re.fullmatch(r"[A-Z][a-z][A-Z]", t) for t in tokens)


def normalise_wp(text: str) -> str:
    """"wp6", "WP06", "WP-06" -> "WP6"; "slm" -> "SLM"; "" stays ""."""
    t = " ".join(str(text or "").split()).upper()
    m = re.fullmatch(r"WP[-\s]?0*(\d+)", t)
    return f"WP{int(m.group(1))}" if m else t


def load_tasks_from_config() -> tuple[list[tuple], dict[tuple, str], dict[tuple, list[str]], dict[tuple, str]]:
    """Load tasks from config/tasks.txt.
    Format: task_no | description | Project | [WP] | Initials
    WP is optional (e.g. WP6, WP7, SLM). Task numbers can repeat across WPs.
    Returns:
        tasks:        list of (task_no, task_title, wp)
        project_map:  {(task_no, wp): project}
        initials_map: {(task_no, wp): [initials]}
        wp_map:       {(task_no, wp): wp}
    """
    tf = tasks_file()
    if not tf.exists():
        return [], {}, {}, {}
    tasks        = []
    project_map  = {}
    initials_map = {}
    wp_map       = {}
    for line in read_config_text(tf).splitlines():
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        parts = [p.strip() for p in line.split("|")]
        if len(parts) < 2:
            continue
        try:
            task_no = int(parts[0])
        except ValueError:
            continue
        title   = parts[1] if len(parts) > 1 else ""
        project = parts[2] if len(parts) > 2 else "Common"
        # "N | title | BrM FaC" (project column missing) — don't take initials as project
        if len(parts) == 3 and _looks_like_initials(project):
            parts.append(project)
            project = "Common"
        # parts[3] is WP if it looks like "WP6", "WP7", "SLM" etc.
        # otherwise it is initials
        wp    = ""
        inits = []
        if len(parts) >= 4:
            p3 = parts[3].strip()
            upper = p3.upper()
            if upper.startswith("WP") or upper in ("SLM", "SLM2"):
                wp    = normalise_wp(p3)
                inits = parts[4].split() if len(parts) > 4 else []
            else:
                # No WP field — parts[3] are initials
                inits = p3.split()
        # Avoid duplicate project field (e.g. "EPS-Sterna | WP6 | BrM" where project==parts[2])
        # already handled above
        key = (task_no, wp)
        tasks.append((task_no, title, wp))
        project_map[key]  = project
        initials_map[key] = inits
        wp_map[key]       = wp
    # Sort: WP first, then task_no
    tasks.sort(key=lambda x: (x[2], x[0]))
    return tasks, project_map, initials_map, wp_map


# Global config state — loaded once IO folder is set
_canonical_users: dict[str, str]        = {}   # casefolded name -> users.txt spelling
_project_map:    dict[tuple, str]       = {}
_initials_map:   dict[tuple, list[str]] = {}
_wp_map:         dict[tuple, str]       = {}
_users_initials: dict[str, str]         = {}   # user full name -> initials
_task_titles:    dict[tuple, str]       = {}   # (task_no, wp) -> title


def reload_config() -> tuple[list[str], list[tuple]]:
    """Reload users and tasks from config files. Updates global maps."""
    global _project_map, _initials_map, _wp_map, _users_initials, _task_titles, _canonical_users
    create_default_config()
    users = load_users_from_config()
    _canonical_users = {" ".join(u.split()).casefold(): u for u in users}
    tasks, _project_map, _initials_map, _wp_map = load_tasks_from_config()
    _task_titles = {(n, wp): t for n, t, wp in tasks}
    # Build user->initials map from users.txt names
    # Format: first 2 chars of first name + first char of last name, capitalised
    _users_initials = {}
    for u in users:
        parts = u.replace("\t", " ").split()
        if len(parts) >= 2:
            _users_initials[u] = (parts[0][:2] + parts[-1][:1]).title()
        else:
            _users_initials[u] = u[:3]
    return users, tasks



ENTRY_TYPES = ["Activity", "Holiday", "Sick Leave"]
NO_WP = "(no WP)"   # WP dropdown choice for tasks.txt lines without a WP

TEMPLATE_REPLACEMENTS: list[tuple[str, str]] = [
    ("Monthly activity report for April 2026", "title"),
    ("for the month of 30/04/2026",            "for_month"),
    ("EXO_EUM_EPS-Sterna_MAR_04-2026",         "ref"),
    ("EXO_EUM_EPS-Sterna_MAR_03-2026",         "ref"),
    ("April 2026",                             "month_full"),
    ("Apr 26",                                 "month_short"),
    ("30/04/2026",                             "month_end_date"),
]

# ---------------------------------------------------------------------------
# Dark-mode detection
# ---------------------------------------------------------------------------

def _system_is_dark() -> bool:
    try:
        if sys.platform == "win32":
            import winreg
            key = winreg.OpenKey(
                winreg.HKEY_CURRENT_USER,
                r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize",
            )
            val, _ = winreg.QueryValueEx(key, "AppsUseLightTheme")
            return val == 0
        if sys.platform == "darwin":
            import subprocess
            out = subprocess.check_output(
                ["defaults", "read", "-g", "AppleInterfaceStyle"],
                stderr=subprocess.DEVNULL,
            ).decode().strip()
            return out.lower() == "dark"
    except Exception:
        pass
    return False

DARK = _system_is_dark()

# ---------------------------------------------------------------------------
# Design system — "Aerospace Professional" theme
# Deep navy background, cyan accents, clean typography
# ---------------------------------------------------------------------------

# Core palette (used regardless of OS dark/light setting)
# We enforce our own theme for consistency across all machines
ACCENT       = "#00b4d8"   # cyan accent
ACCENT_DARK  = "#0077a8"   # darker cyan for hover
DANGER       = "#e63946"   # red for destructive actions
DANGER_DARK  = "#c1121f"

if DARK:
    # Dark: deep space navy
    BG_ROOT      = "#0d1117"
    BG_FRAME     = "#161b22"
    BG_PANEL     = "#1c2333"
    BG_ENTRY     = "#21262d"
    BG_HEADER    = "#0d1117"
    FG_MAIN      = "#e6edf3"
    FG_DIM       = "#7d8590"
    FG_ACCENT    = "#00b4d8"
    BORDER       = "#30363d"
    ROW_ODD        = "#161b22"
    ROW_EVEN       = "#1c2333"
    ROW_HOLIDAY    = "#1a2a1a"
    ROW_OTHER_WEEK = "#2a1f0a"
    ROW_SICK     = "#2a1a1e"
    ROW_SEL      = "#1f3a4f"
    SPLASH_BG    = "#0d1117"
    SPLASH_FG    = "#e6edf3"
    SPLASH_DIM   = "#7d8590"
else:
    # Light: cool slate
    BG_ROOT      = "#f4f6f9"
    BG_FRAME     = "#f4f6f9"
    BG_PANEL     = "#ffffff"
    BG_ENTRY     = "#ffffff"
    BG_HEADER    = "#1c2b3a"
    FG_MAIN      = "#1a2332"
    FG_DIM       = "#5a6a7a"
    FG_ACCENT    = "#0077a8"
    BORDER       = "#dce1e8"
    ROW_ODD        = "#f8fafc"
    ROW_EVEN       = "#ffffff"
    ROW_HOLIDAY    = "#fef9e7"
    ROW_SICK       = "#fdf0f2"
    ROW_OTHER_WEEK = "#fff3cd"
    ROW_SEL      = "#e8f4fd"
    SPLASH_BG    = "#1c2b3a"
    SPLASH_FG    = "#e6edf3"
    SPLASH_DIM   = "#7d9db5"

# ---------------------------------------------------------------------------
# Lock file (with PID-based stale detection)
# ---------------------------------------------------------------------------

LOCK_STALE_SECONDS  = 15 * 60          # lock without heartbeat for this long = orphan
LOCK_HEARTBEAT_MS   = 5 * 60 * 1000    # how often a running instance refreshes its lock
_HOST = socket.gethostname()
_TS_FMT = "%Y-%m-%d %H:%M:%S"


def _pid_is_running(pid: int) -> bool:
    """Return True if the given PID is an active process ON THIS MACHINE."""
    try:
        if sys.platform == "win32":
            import ctypes
            PROCESS_QUERY_LIMITED_INFORMATION = 0x1000   # required by GetExitCodeProcess
            ERROR_ACCESS_DENIED = 5
            STILL_ACTIVE = 259
            k32 = ctypes.windll.kernel32
            handle = k32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
            if not handle:
                # Access denied means the process exists (e.g. another user's)
                return k32.GetLastError() == ERROR_ACCESS_DENIED
            try:
                code = ctypes.c_ulong(0)
                if not k32.GetExitCodeProcess(handle, ctypes.byref(code)):
                    return True   # cannot tell — assume alive (safer)
                return code.value == STILL_ACTIVE
            finally:
                k32.CloseHandle(handle)
        os.kill(pid, 0)
        return True
    except PermissionError:
        return True
    except (OSError, ProcessLookupError):
        return False
    except Exception:
        return False


def _read_lock(attempts: int = 5) -> dict | None:
    """The lock (None: no lock; {}: a lock file that cannot be read). OneDrive
    holds the file for a moment while it syncs it, or it is half downloaded:
    a few attempts before giving up."""
    for attempt in range(attempts):
        try:
            return json.loads(lock_file().read_text(encoding="utf-8"))
        except FileNotFoundError:
            return None
        except Exception as exc:
            if attempt == attempts - 1:
                log.warning("lock file unreadable: %s", exc)
                note_cloud_error(lock_file(), exc)
                return {}
            time.sleep(0.3)
    return {}


def _lock_is_ours(info: dict | None) -> bool:
    return bool(info) and info.get("host") == _HOST and info.get("pid") == os.getpid()


def _lock_is_stale(info: dict) -> bool:
    """Same machine: check the PID. Other machine: a PID means nothing here,
    so rely on the heartbeat timestamp the owner refreshes periodically."""
    pid = info.get("pid")
    if info.get("host") == _HOST and pid:
        return not _pid_is_running(int(pid))
    try:
        if isinstance(info.get("heartbeat_epoch"), (int, float)):
            # epoch seconds: not shifted by daylight-saving changes
            age = time.time() - info["heartbeat_epoch"]
        else:   # lock written by an older version: local time
            ts = info.get("heartbeat") or info.get("since")
            age = (datetime.now() - datetime.strptime(ts, _TS_FMT)).total_seconds()
    except Exception:
        return True   # malformed lock
    return age > LOCK_STALE_SECONDS


def _write_lock(since: str | None = None) -> None:
    now = datetime.now().strftime(_TS_FMT)
    info = {
        "user":      os.environ.get("USERNAME") or os.environ.get("USER") or "unknown",
        "host":      _HOST,
        "pid":       os.getpid(),
        "since":     since or now,
        "heartbeat": now,
        "heartbeat_epoch": time.time(),
    }
    # temp + replace: another PC never reads a half-written (empty) lock
    tmp = lock_file().with_name(lock_file().name + ".tmp")
    tmp.write_text(json.dumps(info), encoding="utf-8")
    try:
        os.replace(tmp, lock_file())
    except OSError:
        lock_file().write_text(json.dumps(info), encoding="utf-8")
        tmp.unlink(missing_ok=True)


def _unreadable_lock_is_stale() -> bool:
    """An empty/half-synced lock file: treat it as held unless it has not
    changed for LOCK_STALE_SECONDS."""
    try:
        return time.time() - lock_file().stat().st_mtime > LOCK_STALE_SECONDS
    except OSError:
        return True


def acquire_lock() -> bool:
    # Can only lock once IO folder is set (lock lives on the share)
    if not _io_root:
        return True  # no IO folder yet — let the user through
    info = _read_lock()
    if info is not None and not _lock_is_ours(info):
        if info and not _lock_is_stale(info):
            return False   # held by a live instance
        if not info and not _unreadable_lock_is_stale():
            return False   # unreadable (e.g. still syncing): assume held
        log.warning("Stale lock detected (%s) — auto-clearing.", info)
    try:
        _write_lock()
    except Exception as exc:
        log.warning("acquire_lock write failed: %s", exc)
        return True   # on error, let the user through
    # Two PCs starting together both write: the last writer wins, so check.
    # A lock we just wrote and cannot read back (OneDrive syncing it) is ours:
    # without this the user was locked out by their own lock ("another user").
    time.sleep(1.0)
    info = _read_lock()
    return info is None or not info or _lock_is_ours(info)


def refresh_lock() -> bool:
    """Heartbeat: rewrite our lock timestamp. Returns False if someone else
    took the lock over (e.g. Force Unlock from another PC)."""
    if not _io_root:
        return True
    info = _read_lock()
    if info is not None and info and not _lock_is_ours(info):
        return False
    try:
        _write_lock(since=(info or {}).get("since"))
    except Exception as exc:
        log.warning("refresh_lock failed: %s", exc)
    return True


def read_lock_info() -> str:
    info = _read_lock()
    if info is None:
        return "nobody any more (the lock is gone: start the tool again)"
    if not info:
        if lock_file().name in cloud_errors:
            return ("a lock file that OneDrive cannot download on this PC — restart OneDrive (see the "
                    "user guide) or click Force Unlock to replace it")
        try:
            changed = datetime.fromtimestamp(lock_file().stat().st_mtime).strftime(_TS_FMT)
        except OSError:
            changed = "?"
        return (f"an unreadable lock file (last changed {changed}) — probably still syncing "
                "with OneDrive: wait a few seconds and start the tool again")
    return (f"{info.get('user', '?')} on {info.get('host', '?')} "
            f"(since {info.get('since', '?')}, last seen {info.get('heartbeat', '?')})")


def release_lock(force: bool = False) -> None:
    """Remove the lock — only if it is ours, unless force=True (Force Unlock)."""
    try:
        if force or _lock_is_ours(_read_lock()):
            lock_file().unlink(missing_ok=True)
    except Exception as exc:
        log.warning("release_lock failed: %s", exc)

# ---------------------------------------------------------------------------
# App state persistence
# ---------------------------------------------------------------------------

def _read_app_state() -> dict:
    try:
        state = json.loads(APP_STATE_FILE.read_text(encoding="utf-8"))
        return state if isinstance(state, dict) else {}
    except (OSError, ValueError):
        return {}


def load_pref(key: str, default=None):
    """One per-user preference stored in app_state.json."""
    return _read_app_state().get(key, default)


def save_pref(key: str, value) -> None:
    try:
        state = _read_app_state()
        state[key] = value
        APP_STATE_FILE.write_text(json.dumps(state, indent=2, ensure_ascii=False), encoding="utf-8")
    except OSError as exc:
        log.warning("save_pref %s failed: %s", key, exc)


def save_app_state(template_path: Path | None, users: list[str], tasks: list[tuple],
                   last_user: str = "",
                   last_io_dir: str = "") -> None:
    try:
        state = _read_app_state()   # keep other preferences (e.g. hide_empty_tasks)
        state.update({
            "template_path": str(template_path) if template_path else None,
            "last_user":     last_user,
            "last_io_dir":   last_io_dir,
        })
        APP_STATE_FILE.write_text(json.dumps(state, indent=2, ensure_ascii=False), encoding="utf-8")
    except Exception as exc:
        log.warning("save_app_state failed: %s", exc)


def load_app_state() -> tuple[Path | None, list[str], list[tuple], str, str]:
    if not APP_STATE_FILE.exists():
        return None, [], [], "", ""
    try:
        state = json.loads(APP_STATE_FILE.read_text(encoding="utf-8"))
        raw_path = state.get("template_path")
        template_path = Path(raw_path) if raw_path else None
        if template_path and not template_path.exists():
            log.warning("Saved template no longer exists: %s", template_path)
            template_path = None
        last_user   = state.get("last_user", "")
        last_io_dir = state.get("last_io_dir", state.get("last_export_dir", ""))
        return template_path, [], [], last_user, last_io_dir
    except Exception as exc:
        log.warning("load_app_state failed: %s", exc)
        return None, [], [], "", ""

# ---------------------------------------------------------------------------
# Dynamic template discovery
# ---------------------------------------------------------------------------

# ---------------------------------------------------------------------------
# Exostaff logo / icon (assets/ next to the script, or bundled in the exe)
# ---------------------------------------------------------------------------

_ASSETS_DIR = Path(getattr(sys, "_MEIPASS", Path(__file__).parent)) / "assets"
LOGO_HEADER_FILE = "exostaff_logo_header.png"   # 44 px high, window header
LOGO_SPLASH_FILE = "exostaff_logo_splash.png"   # 60 px high, startup splash
ICON_FILE        = "exostaff_icon.ico"
ICON_PNG_FILE    = "exostaff_icon_64.png"


def _asset_path(name: str) -> Path | None:
    path = _ASSETS_DIR / name
    return path if path.is_file() else None


def _load_image(name: str, master=None):
    """An assets/ PNG as a Tk image, or None when missing/unreadable.
    The caller must keep a reference to it, or Tk discards the image."""
    path = _asset_path(name)
    if path is None:
        return None
    try:
        return tk.PhotoImage(file=str(path), master=master)
    except tk.TclError:
        return None


def _template_label(path) -> str:
    """Return header label for the loaded template."""
    if path is None:
        return "\u26a0  No template loaded"
    return "\u2714  Template loaded"


def _find_default_template() -> Path | None:
    """Find the most recent activity-report .docx near the executable."""
    patterns = [
        "EPS-Sterna and EPS-Aeolus System Engineering Service Template.docx",
    ]
    candidates: list[Path] = []
    search_dirs = [Path(sys.executable).parent, Path(".")]
    for d in search_dirs:
        for pat in patterns:
            candidates.extend(d.glob(pat))
    if not candidates:
        return None
    return max(candidates, key=lambda p: p.stat().st_mtime)


DEFAULT_TEMPLATE = _find_default_template()

# ---------------------------------------------------------------------------
# Date / file helpers
# ---------------------------------------------------------------------------

def safe_date(s: str) -> date:
    """Parse DD/MM/YY, DD/MM/YYYY or YYYY-MM-DD (and common Excel variants)."""
    for fmt in ("%d/%m/%y", "%d/%m/%Y", "%Y-%m-%d", "%Y/%m/%d", "%d.%m.%Y", "%d-%m-%Y",
                "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime(s.strip(), fmt).date()
        except ValueError:
            pass
    raise ValueError(f"Cannot parse date: {s!r}")


def _try_format_date(s: str) -> str:
    """Try to format a stored ISO date as DD/MM/YY for filter matching. Returns '' on error."""
    try:
        return datetime.strptime(s.strip(), "%Y-%m-%d").strftime("%d/%m/%y")
    except Exception:
        return ""

def month_label(d: date) -> str:
    return d.strftime("%b %y")

def full_month_label(d: date) -> str:
    return d.strftime("%B %Y")

def default_report_month(today: date) -> str:
    """"YYYY-MM" proposed for the monthly report: in the first 10 days of a
    month the previous one (the report still to be done), then the current."""
    d = today.replace(day=1) - timedelta(days=1) if today.day <= 10 else today
    return d.strftime("%Y-%m")


def month_label_of(ym: str) -> str:
    """"2026-10" -> "October 2026" (the text as it is when it is not a month)."""
    try:
        y, m = map(int, ym.strip().split("-"))
        return date(y, m, 1).strftime("%B %Y")
    except ValueError:
        return ym


def month_from_label(label: str) -> str:
    """"October 2026" -> "2026-10"."""
    try:
        return datetime.strptime(label.strip(), "%B %Y").strftime("%Y-%m")
    except ValueError:
        return label


def recent_month_labels(today: date, count: int = 12) -> list[str]:
    """The current month and the ``count`` - 1 before it, most recent first."""
    y, m, out = today.year, today.month, []
    for _ in range(count):
        out.append(date(y, m, 1).strftime("%B %Y"))
        y, m = (y, m - 1) if m > 1 else (y - 1, 12)
    return out


def last_day_of_month(year: int, month: int) -> date:
    if month == 12:
        return date(year, 12, 31)
    return date(year, month + 1, 1) - timedelta(days=1)

def iso_week_monday(year: int, cw: int) -> date:
    return date.fromisocalendar(int(year), int(cw), 1)

def cw_range(year: int, cw: int) -> tuple[date, date]:
    start = iso_week_monday(year, cw)
    return start, start + timedelta(days=4)

def iso_year_week_for_date(d: date) -> tuple[int, int]:
    iso = d.isocalendar()
    return iso.year, iso.week

def current_week_file_for_date(d: date) -> Path:
    y, cw = iso_year_week_for_date(d)
    d = weekly_dir(); d.mkdir(exist_ok=True)
    return d / f"week_{y}_CW{cw:02d}.json"

def _stable_key_fn(a: dict) -> tuple:
    """Identify an entry by date + user + type + WP + task_no.
    Used for merge/delete tracking — ignores editable fields like description/effort.
    WP is part of the key because task numbers can repeat across WPs."""
    return (
        str(a.get("date", "")),
        str(a.get("user", "")),
        str(a.get("entry_type", "")),
        str(a.get("task_wp", "") or ""),
        str(a.get("task_no", "")),
    )


def merge_entries(base: list, overrides: list) -> list:
    """Return base + overrides, where overrides REPLACE base entries with the same
    stable key (so an edited entry never coexists with its old version)."""
    keys = {_stable_key_fn(a) for a in overrides}
    return [a for a in base if _stable_key_fn(a) not in keys] + list(overrides)


def activity_key(a: dict) -> tuple:
    a = normalise_activity(a)
    return (
        str(a.get("date", "")),
        str(a.get("user", "")),
        str(a.get("entry_type", "")),
        str(a.get("task_no", "")),
        str(a.get("task_title", "")),
        format_effort(a.get("effort", 0)),   # "1" == "1.0"
        str(a.get("description", "")).strip(),
    )

# ---------------------------------------------------------------------------
# Data normalisation / persistence
# ---------------------------------------------------------------------------

_CTRL_CHARS = {c: None for c in range(32) if chr(c) not in "\t\n\r"}
_CTRL_CHARS.update({0x0b: "\n", 0x0c: "\n"})   # Word manual line/page break
_CTRL_CHARS.update({0xfffe: None, 0xffff: None})


def clean_text(text: str) -> str:
    """Remove characters Word/XML cannot store (pasted from Word, Outlook,
    PDFs): one of them in a description made the monthly report fail."""
    return str(text).translate(_CTRL_CHARS)


def normalise_activity(a: dict) -> dict:
    item = dict(a)
    if "description" not in item and "desc" in item:
        item["description"] = item.get("desc", "")
    # null / missing text fields (hand-edited JSON) would crash the table
    # refresh — at startup too, making the tool unusable for everybody
    for f in ("date", "user", "task_title", "description", "task_wp"):
        if item.get(f) is None:
            item[f] = ""
        else:
            item[f] = clean_text(item[f])
    item["task_wp"] = normalise_wp(item["task_wp"])
    # "fabio  cialfi" (import, hand edit) is the users.txt "Fabio CIALFI"
    user = " ".join(item["user"].split())
    item["user"] = _canonical_users.get(user.casefold(), user)
    if item.get("entry_type") is None:
        item.pop("entry_type", None)
    if "effort" not in item:
        item["effort"] = 1      # old files without effort: one day
    elif item["effort"] is None:
        item["effort"] = 0
    # Same formats everywhere: ISO date and numeric effort (files edited in
    # Excel come back as "01/09/2026" and "0,5")
    try:
        item["date"] = safe_date(str(item.get("date", ""))).isoformat()
    except ValueError:
        pass   # left as is; flagged on import
    if isinstance(item["effort"], str):
        try:
            item["effort"] = float(item["effort"].replace(",", "."))
        except ValueError:
            pass
    elif isinstance(item["effort"], int) and not isinstance(item["effort"], bool):
        item["effort"] = float(item["effort"])   # 1 and 1.0 must compare equal
    if "entry_type" not in item:
        item["entry_type"] = item.get("type", "Activity")
    # Normalise entry_type — case-insensitive match against known types
    et = item["entry_type"]
    if et not in ENTRY_TYPES:
        et_lower = et.lower()
        if "holiday" in et_lower or "vacation" in et_lower:
            item["entry_type"] = "Holiday"
        elif "sick" in et_lower or "illness" in et_lower:
            item["entry_type"] = "Sick Leave"
        else:
            item["entry_type"] = "Activity"   # default fallback
    if item["entry_type"] == "Activity":
        if "task_no" not in item or "task_title" not in item:
            task = str(item.get("task", "")).strip()
            if " - " in task:
                no_s, title = task.split(" - ", 1)
                try:
                    item["task_no"] = int(no_s.strip())
                except Exception:
                    item["task_no"] = 0
                item["task_title"] = title.strip()
            else:
                try:
                    item["task_no"] = int(item.get("task_no", 0) or 0)
                except Exception:
                    item["task_no"] = 0
                item["task_title"] = item.get("task_title", task)
    else:
        item["task_no"]    = 0
        item["task_title"] = item["entry_type"]
        if not item.get("description"):
            item["description"] = item["entry_type"]
    return item

def normalise_data(data: list) -> list:
    return [normalise_activity(a) for a in data]

# Set when another user forced the lock away from us: from then on nothing
# is written to the shared folder (viewing and reports still work).
read_only: bool = False
READ_ONLY_MSG = ("The tool is READ-ONLY: another user has taken over the lock.\n"
                 "Close and reopen it when they are done.")


def atomic_write_json(path: Path, obj) -> None:
    """Write JSON via temp file + rename, so a network drop or crash mid-write
    never leaves a truncated file on the share."""
    if read_only:
        raise PermissionError(READ_ONLY_MSG)
    text = json.dumps(obj, indent=2, ensure_ascii=False)
    tmp  = path.with_name(path.name + ".tmp")
    try:
        tmp.write_text(text, encoding="utf-8")
        # OneDrive / antivirus may hold the target for a moment: retry
        for attempt in range(6):
            try:
                os.replace(tmp, path)
                return
            except PermissionError as exc:
                if attempt == 5:
                    log.warning("atomic write failed for %s (%s) — writing directly", path, exc)
                time.sleep(0.3)
        path.write_text(text, encoding="utf-8")   # last resort; raises if still locked
    finally:
        tmp.unlink(missing_ok=True)


def write_json(data: list) -> None:
    atomic_write_json(data_file(), normalise_data(data))

# ---------------------------------------------------------------------------
# Table state: which entries were loaded into the table. Persisted next to
# activities_current.json so that deletions and edits are applied to the
# weekly archive even if the user closes without "Save week".
# ---------------------------------------------------------------------------

def table_state_file() -> Path:
    return data_file().with_name("activities_current.state.json")


def save_table_state(loaded_keys) -> None:
    """loaded_keys: Counter (or set) of loaded entries; one item per copy."""
    try:
        atomic_write_json(table_state_file(),
                          {"loaded_keys": sorted(list(k) for k in Counter(loaded_keys).elements())})
    except Exception as exc:
        log.warning("save_table_state failed: %s", exc)


def loaded_key(a: dict) -> tuple:
    """Identity of a loaded entry: the whole entry (activity_key) plus its WP,
    so that two activities on the same day, user and task are told apart."""
    return activity_key(a) + (normalise_wp(a.get("task_wp") or entry_wp(a)),)


def _canonical_state_key(k: tuple) -> tuple:
    """Keys stored by older versions use the user spelling of that time and,
    if they have 5 fields, are stable keys (date, user, type, WP, task)."""
    if len(k) < 2:
        return k
    user = " ".join(k[1].split())
    k = (k[0], _canonical_users.get(user.casefold(), user)) + tuple(k[2:])
    try:
        k = (safe_date(k[0]).isoformat(),) + k[1:]
    except ValueError:
        pass
    return k


def _is_loaded(a: dict, loaded_keys) -> bool:
    # 8-field keys: the entry itself; 7-field (previous version): the entry
    # without WP; 5-field (older state files): any entry with that date,
    # user, type, WP and task
    return (loaded_key(a) in loaded_keys or activity_key(a) in loaded_keys
            or _stable_key_fn(a) in loaded_keys)


def loaded_counter(entries) -> Counter:
    """Loaded keys of these entries, one count per copy (two identical
    0.5 PD "Meetings" are two loaded entries)."""
    return Counter(loaded_key(a) for a in entries)


def load_table_state() -> Counter:
    try:
        raw = json.loads(table_state_file().read_text(encoding="utf-8"))
        return Counter(_canonical_state_key(tuple(str(x) for x in k)) for k in raw.get("loaded_keys", []))
    except FileNotFoundError:
        return Counter()
    except Exception as exc:
        log.warning("load_table_state failed: %s", exc)
        return Counter()


def startup_loaded_keys(data: list) -> Counter:
    """Loaded entries at start: the saved state; without one (very old
    versions) every table entry counts as loaded."""
    if table_state_file().exists():
        return load_table_state() | archived_in_table(data)
    return loaded_counter(data)


def archived_in_table(data: list) -> Counter:
    """Table entries already in their weekly archive, one count per copy found
    in both. The state file can be older than the table (OneDrive synced one
    file and not yet the other, or its write failed): without this, Save week
    and the week-change archive wrote every archived entry a second time."""
    groups: dict[tuple, list] = {}
    for a in data:
        try:
            groups.setdefault(iso_year_week_for_date(safe_date(a["date"])), []).append(a)
        except (ValueError, KeyError):
            pass
    found = Counter()
    for (y, cw), entries in groups.items():
        found |= loaded_counter(entries) & loaded_counter(load_week_entries(y, cw))
    return found


def forget_week(loaded_keys, week: tuple[int, int]) -> Counter:
    """loaded_keys without the keys of one week."""
    return Counter({k: n for k, n in Counter(loaded_keys).items() if _week_of_key(k) != week})


def _week_of_key(key: tuple) -> tuple[int, int] | None:
    try:
        return iso_year_week_for_date(safe_date(key[0]))
    except (ValueError, IndexError):
        return None


def merge_week(existing: list, entries: list, loaded_keys: set | frozenset = frozenset()) -> list:
    """Archive content of one week after saving the table's entries for it:
    - archived entries that were loaded into the table are replaced by the
      table's versions (or dropped: deleted, or edited into another date);
    - everything else (other users' entries, entries never loaded) is kept."""
    # An archived entry that was never loaded is a different activity, even
    # when identical to a table entry (a second 0.5 PD "Meetings" the same
    # day): it is kept. Re-imported copies are filtered out by import_table.
    remaining = Counter(loaded_keys)
    kept = []
    for a in existing:
        k = loaded_key(a)
        if remaining[k] > 0:
            remaining[k] -= 1             # this copy was loaded: the table has it
            continue
        # keys of older versions (no WP / stable 5-field): every match
        if activity_key(a) in loaded_keys or _stable_key_fn(a) in loaded_keys:
            continue
        kept.append(a)
    return kept + list(entries)


def write_week_archive(year: int, cw: int, entries: list,
                       loaded_keys: set | frozenset = frozenset()) -> tuple[Path, int]:
    """Merge entries into week_<year>_CW<cw>.json. Returns (file, entry count)."""
    week_file = weekly_dir() / f"week_{year}_CW{cw:02d}.json"
    existing: list = []
    if week_file.exists():
        try:
            existing = normalise_data(json.loads(week_file.read_text(encoding="utf-8")))
        except Exception as exc:
            # Do not overwrite an unreadable archive — that would lose its content
            log.error("Could not read existing weekly archive %s: %s", week_file, exc)
            raise RuntimeError(f"Weekly archive {week_file.name} is unreadable; "
                               f"not overwritten. Check the file.") from exc
    merged = normalise_data(merge_week(existing, normalise_data(entries), loaded_keys))
    merged.sort(key=lambda a: (str(a.get("date", "")), str(a.get("user", ""))))
    atomic_write_json(week_file, merged)
    return week_file, len(merged)


def load_week_entries(year: int, cw: int) -> list:
    """Entries archived for one week ([] if none or unreadable)."""
    wf = weekly_dir() / f"week_{year}_CW{cw:02d}.json"
    if not wf.exists():
        return []
    try:
        return normalise_data(json.loads(wf.read_text(encoding="utf-8")))
    except Exception as exc:
        log.warning("load_week_entries %s: %s", wf, exc)
        note_cloud_error(wf, exc)
        skipped_archives.append(wf.name)
        return []


def pending_archive_changes(data: list, loaded_keys) -> int:
    """Entries that "Save week" would add, remove or change in the weekly
    archives (an edited entry counts once)."""
    groups: dict[tuple, list] = {}
    for a in normalise_data(data):
        try:
            groups.setdefault(iso_year_week_for_date(safe_date(a["date"])), []).append(a)
        except ValueError:
            pass
    weeks = set(groups) | {w for w in map(_week_of_key, loaded_keys) if w}
    changes = 0
    for y, cw in weeks:
        existing = Counter(map(activity_key, load_week_entries(y, cw)))
        merged = Counter(map(activity_key, merge_week(load_week_entries(y, cw), groups.get((y, cw), []),
                                                      loaded_keys)))
        added, removed = merged - existing, existing - merged
        # the old and new version of an edited entry: same date, user, type and task
        edited = (Counter(k[:4] for k in added.elements()) & Counter(k[:4] for k in removed.elements()))
        changes += sum(added.values()) + sum(removed.values()) - sum(edited.values())
    return changes


def unsaved_entries(data: list) -> set[int]:
    """Indices of the table entries not (yet) in their weekly archive: new,
    imported or edited since the last Save week. One archived copy covers one
    table entry (two identical 0.5 PD entries need two copies)."""
    groups: dict[tuple, list[int]] = {}
    for i, a in enumerate(data):
        try:
            groups.setdefault(iso_year_week_for_date(safe_date(a["date"])), []).append(i)
        except (ValueError, KeyError):
            pass
    out: set[int] = set()
    for (y, cw), indices in groups.items():
        archived = Counter(map(loaded_key, load_week_entries(y, cw)))
        for i in indices:
            k = loaded_key(data[i])
            if archived[k] > 0:
                archived[k] -= 1
            else:
                out.add(i)
    return out


def archive_is_up_to_date(data: list, loaded_keys: set) -> bool:
    """True if "Save week" would not change any weekly archive file."""
    groups: dict[tuple, list] = {}
    for a in normalise_data(data):
        try:
            groups.setdefault(iso_year_week_for_date(safe_date(a["date"])), []).append(a)
        except ValueError:
            pass
    weeks = set(groups) | {w for w in map(_week_of_key, loaded_keys) if w}
    for y, cw in weeks:
        existing = load_week_entries(y, cw)
        merged = merge_week(existing, groups.get((y, cw), []), loaded_keys)
        if sorted(map(activity_key, merged)) != sorted(map(activity_key, existing)):
            return False
    return True


def save_weekly_archive(data: list, ref_date: date | None = None,
                        loaded_keys: set | frozenset = frozenset()) -> Path | None:
    if ref_date is None:
        ref_date = date.today()
    if not data:
        return None
    return write_week_archive(*iso_year_week_for_date(ref_date), data, loaded_keys)[0]

def reset_if_new_week(data: list) -> tuple[list, bool, Path | None]:
    """Auto-archive past weeks. Groups by week so each lands in its own file."""
    data = normalise_data(data)
    loaded = startup_loaded_keys(data)
    today = date.today()
    current_yw = iso_year_week_for_date(today)

    # Group all entries by calendar week
    groups: dict[tuple, list] = {}
    undated: list = []
    for a in data:
        try:
            key = iso_year_week_for_date(safe_date(a["date"]))
            groups.setdefault(key, []).append(a)
        except Exception:
            undated.append(a)   # kept in the table, never silently dropped

    # Past weeks with entries in the table, or with deletions still to apply
    past_weeks = {k for k in groups if k != current_yw}
    past_weeks |= {w for w in map(_week_of_key, loaded) if w and w != current_yw}
    if not past_weeks:
        return data, False, None

    # Only auto-archive if current week has NO entries in the file.
    # If current week already has entries, the user is working on mixed weeks
    # intentionally — do not auto-archive silently.
    if groups.get(current_yw):
        return data, False, None

    # Genuine week change: archive past weeks (additions, edits and deletions)
    last_saved = None
    for yw_y, yw_cw in sorted(past_weeks):
        week_entries = groups.get((yw_y, yw_cw), [])
        last_saved, _ = write_week_archive(yw_y, yw_cw, week_entries, loaded)
        # recorded at once: if a later week fails, the next start must not
        # archive this one again (duplicates)
        loaded = forget_week(loaded, (yw_y, yw_cw)) + loaded_counter(week_entries)
        save_table_state(loaded)

    # Load current week from archive (may already have entries saved earlier)
    y, cw = current_yw
    week_file = weekly_dir() / f"week_{y}_CW{cw:02d}.json"
    current_from_archive: list = []
    if week_file.exists():
        try:
            current_from_archive = normalise_data(
                json.loads(week_file.read_text(encoding="utf-8"))
            )
        except Exception:
            pass
    # Current-week entries deleted from the table but not yet saved
    if any(_week_of_key(k) == current_yw for k in loaded):
        write_week_archive(y, cw, [], loaded)
        current_from_archive = merge_week(current_from_archive, [], loaded)

    current_from_archive += undated
    write_json(current_from_archive)
    save_table_state(loaded_counter(current_from_archive))
    return current_from_archive, True, last_saved

# Set when the data file could not be read — shown to the user by the App
data_load_warning: str | None = None


def read_json() -> tuple[list, bool, Path | None]:
    global data_load_warning, read_only
    data_load_warning = None
    if data_file().exists():
        try:
            data = normalise_data(json.loads(data_file().read_text(encoding="utf-8")))
        except Exception as exc:
            log.error("read_json failed: %s", exc)
            if note_cloud_error(data_file(), exc):
                # Not a damaged file: OneDrive did not give it. Read-only, or the
                # first change would overwrite the real table with an empty one.
                read_only = True
                data_load_warning = (
                    f"The table ({data_file().name}) could not be read: OneDrive did not provide it.\n\n"
                    "The tool is READ-ONLY until it is reopened, so that the real table is not "
                    "overwritten with an empty one.")
                return [], False, None
            # Keep a copy before the next save overwrites the damaged file
            dest = backups_dir() / f"corrupt_{datetime.now():%Y%m%d_%H%M%S}_{data_file().name}"
            try:
                shutil.copy2(data_file(), dest)
            except Exception as copy_exc:
                log.error("could not back up corrupt data file: %s", copy_exc)
                dest = None
            data_load_warning = (
                f"The current activity file could not be read:\n{exc}\n\n"
                + (f"A copy was saved to:\n{dest}\n\n" if dest else "")
                + "Weekly archives are not affected. Use 'Load CW' to reload a week."
            )
            return [], False, None
        try:
            data, reset_done, saved_file = reset_if_new_week(data)
        except Exception as exc:
            log.error("auto-archive failed: %s", exc)
            data_load_warning = f"Automatic weekly archive failed:\n{exc}"
            return data, False, None
        return data, reset_done, saved_file
    return [], False, None

# Weekly files that could not be read by the last monthly load (shown to the user)
skipped_archives: list[str] = []


_ARCHIVE_NAME = re.compile(r"week_\d{4}_CW\d{2}\.json")


def weekly_archive_files() -> list[Path]:
    """The weekly archives. Other files matching week_*_CW*.json, such as
    OneDrive conflict copies (week_2026_CW43-PCNAME.json), are not read
    (they would count entries twice) but reported in skipped_archives."""
    files = []
    for path in sorted(weekly_dir().glob("week_*_CW*.json")):
        if _ARCHIVE_NAME.fullmatch(path.name):
            files.append(path)
        else:
            skipped_archives.append(f"{path.name} (not an archive name: conflict copy? "
                                    f"merge it by hand, then delete it)")
    return files


def load_monthly_data_from_weekly_reports(year: int, month: int) -> list:
    return load_archived_entries(date(year, month, 1), last_day_of_month(year, month))


def load_archived_entries(month_start: date, month_end: date) -> list:
    """Archived entries dated month_start..month_end (inclusive), each entry
    once even if it was archived in more than one weekly file."""
    global skipped_archives
    skipped_archives = []
    wd = weekly_dir(); wd.mkdir(exist_ok=True)
    monthly_data: list = []
    seen: set = set()
    for path in weekly_archive_files():
        try:
            items = normalise_data(json.loads(path.read_text(encoding="utf-8")))
        except Exception as exc:
            log.warning("Skipping unreadable weekly file %s: %s", path, exc)
            skipped_archives.append(path.name)
            continue
        in_file: set = set()
        for a in items:
            try:
                d = safe_date(a["date"])
            except Exception:
                continue
            if month_start <= d <= month_end:
                # Skip the same entry found again in ANOTHER weekly file, but
                # keep identical entries within one week (e.g. 2 x 0.5 PD "Meetings")
                key = activity_key(a)
                if key in seen and key not in in_file:
                    continue
                monthly_data.append(a)
                in_file.add(key)
        seen |= in_file
    return normalise_data(monthly_data)

# ---------------------------------------------------------------------------
# Effort per task over several months (statistics "Task trend")
# ---------------------------------------------------------------------------

def month_span(start: tuple[int, int], end: tuple[int, int]) -> list[tuple[int, int]]:
    """[(year, month), ...] from start to end inclusive."""
    out = []
    y, m = start
    while (y, m) <= tuple(end):
        out.append((y, m))
        y, m = (y + 1, 1) if m == 12 else (y, m + 1)
    return out


def trim_empty_months(rows: list[dict], months: list[tuple[int, int]]) -> list[tuple[int, int]]:
    """`months` without the leading and trailing months that have no effort
    (empty months in between stay: they show a gap)."""
    used = [i for i, ym in enumerate(months) if any(r["months"].get(ym) for r in rows)]
    return months[used[0]:used[-1] + 1] if used else []


def trend_label(row: dict) -> str:
    return f"{row['wp'] or '?'} T{row['task_no']}"


def is_slm_wp(wp: str) -> bool:
    return str(wp or "").strip().upper().startswith("SLM")


def task_trend(entries: list, months: list[tuple[int, int]],
               user: str = "", wp: str = "") -> list[dict]:
    """Effort (PD) of each task per month: [{"wp", "task_no", "title",
    "months": {(y, m): pd}, "total"}], sorted by WP then task number.
    Activities only; SLM excluded; optional user / WP filter."""
    wanted = set(months)
    rows: dict[tuple, dict] = {}
    for a in normalise_data(entries):
        if a.get("entry_type") != "Activity" or (user and a.get("user") != user):
            continue
        try:
            n = int(a.get("task_no", 0) or 0)
            d = safe_date(a["date"])
            pd = float(a.get("effort", 0) or 0)
        except (TypeError, ValueError):
            continue
        a_wp = entry_wp(a)
        ym = (d.year, d.month)
        if n <= 0 or pd <= 0 or ym not in wanted or is_slm_wp(a_wp) or (wp and a_wp != wp):
            continue
        row = rows.setdefault((a_wp, n), {
            "wp": a_wp, "task_no": n,
            "title": _task_titles.get((n, a_wp)) or a.get("task_title", ""),
            "months": defaultdict(float), "total": 0.0,
        })
        row["months"][ym] += pd
        row["total"] += pd
    return [rows[k] for k in sorted(rows, key=lambda k: (k[0] == "", k[0], k[1]))]


def export_trend_xlsx(rows: list[dict], months: list[tuple[int, int]], out_path: str,
                      title: str = "") -> None:
    """Task x month table (PD) with totals and a stacked column chart."""
    if not HAS_OPENPYXL:
        raise RuntimeError("openpyxl is not installed. Run: pip install openpyxl")
    from openpyxl.chart import BarChart, Reference
    from openpyxl.chart.series import SeriesLabel
    from openpyxl.chart.data_source import StrRef
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Task trend"
    bold = Font(bold=True, name="Calibri", size=10)
    head_fill = PatternFill("solid", fgColor="1E3A5F")
    ws.append([title] if title else [])
    ws["A1"].font = Font(bold=True, name="Calibri", size=12)
    # the short "WP6 T9" label names each chart series; the title stays readable
    header = ["Task", "Title"] + [month_label(date(y, m, 1)) for y, m in months] + ["Total"]
    ws.append(header)
    for c in ws[2]:
        c.font = Font(bold=True, color="FFFFFF", name="Calibri", size=10)
        c.fill = head_fill
    for r in rows:
        ws.append([trend_label(r), r["title"]]
                  + [round(r["months"].get(ym, 0.0), 2) or None for ym in months]
                  + [round(r["total"], 2)])
    last = ws.max_row
    ws.append(["TOTAL", ""]
              + [round(sum(r["months"].get(ym, 0.0) for r in rows), 2) for ym in months]
              + [round(sum(r["total"] for r in rows), 2)])
    for c in ws[ws.max_row]:
        c.font = bold
    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 50
    ws.freeze_panes = "C3"
    if rows and months:
        chart = BarChart()
        chart.type, chart.grouping, chart.overlap = "col", "stacked", 100
        chart.title = "Effort per task (PD)"
        chart.y_axis.title = "PD"
        chart.height, chart.width = 10, max(16, 2 * len(months))
        # one series per task (row), months on the category axis
        # series names come from column A, so the titles in B are skipped
        for row in range(3, last + 1):
            chart.add_data(Reference(ws, min_col=3, max_col=2 + len(months), min_row=row),
                           from_rows=True, titles_from_data=False)
            chart.series[-1].tx = SeriesLabel(strRef=StrRef(f"'Task trend'!$A${row}"))
        chart.set_categories(Reference(ws, min_col=3, max_col=2 + len(months), min_row=2))
        ws.add_chart(chart, f"A{ws.max_row + 3}")
    wb.save(out_path)


# ---------------------------------------------------------------------------
# Auto-backup
# ---------------------------------------------------------------------------

_save_counter = 0

def auto_backup(data: list, force: bool = False) -> None:
    """Create a backup of current data.
    Triggers every SAVE_BACKUP_EVERY saves, on first save of session, or when forced.
    """
    global _save_counter
    if read_only:
        return
    _save_counter += 1
    # Always backup on first save of session or when forced
    if not force and _save_counter > 1 and _save_counter % SAVE_BACKUP_EVERY != 0:
        return
    try:
        backups_dir().mkdir(exist_ok=True)
        ts   = datetime.now().strftime("%Y%m%d_%H%M%S")
        dest = backups_dir() / f"auto_backup_{ts}.json"
        dest.write_text(json.dumps(normalise_data(data), indent=2, ensure_ascii=False), encoding="utf-8")
        # keep only last 20 backups
        backups = sorted(backups_dir().glob("auto_backup_*.json"))
        for old in backups[:-20]:
            old.unlink(missing_ok=True)
        log.warning("Auto-backup created: %s", dest)
    except Exception as exc:
        log.warning("auto_backup failed: %s", exc)

# ---------------------------------------------------------------------------
# Build replacements
# ---------------------------------------------------------------------------

def build_replacements(year: int, month: int) -> dict[str, str]:
    month_start    = date(year, month, 1)
    month_end      = last_day_of_month(year, month)
    month_full     = full_month_label(month_start)
    month_short    = month_label(month_start)
    month_end_date = month_end.strftime("%d/%m/%Y")
    month_no       = f"{month:02d}"
    ref            = f"EXO_EUM_EPS-Sterna_MAR_{month_no}-{year}"
    return {
        "title":          f"Monthly activity report for {month_full}",
        "for_month":      f"for the month of {month_end_date}",
        "ref":            ref,
        "month_full":     month_full,
        "month_short":    month_short,
        "month_end_date": month_end_date,
    }

# ---------------------------------------------------------------------------
# Word formatting helpers
# ---------------------------------------------------------------------------

def _set_paragraph_center(paragraph) -> None:
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_pr = paragraph._p.get_or_add_pPr()
    jc   = p_pr.find(qn("w:jc"))
    if jc is None:
        jc = OxmlElement("w:jc")
        p_pr.append(jc)
    jc.set(qn("w:val"), "center")

def center_cell_content(cell) -> None:
    try:
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    except Exception:
        pass
    try:
        tc_pr   = cell._tc.get_or_add_tcPr()
        v_align = tc_pr.find(qn("w:vAlign"))
        if v_align is None:
            v_align = OxmlElement("w:vAlign")
            tc_pr.append(v_align)
        v_align.set(qn("w:val"), "center")
    except Exception:
        pass
    for paragraph in cell.paragraphs:
        try:
            _set_paragraph_center(paragraph)
        except Exception:
            pass

def set_cell_text(cell, text: str, align_center: bool = True) -> None:
    """Set cell text, always using Calibri 11pt for consistency."""
    from docx.oxml.ns import qn as _qn
    from docx.oxml   import OxmlElement as _OxmlElement
    text = clean_text(text)

    def _apply_calibri(run):
        run.font.name = "Calibri"
        rPr = run._r.get_or_add_rPr()
        for e in rPr.findall(_qn('w:rFonts')):
            rPr.remove(e)
        rf = _OxmlElement('w:rFonts')
        for attr in ('w:ascii', 'w:hAnsi', 'w:cs', 'w:eastAsia'):
            rf.set(_qn(attr), "Calibri")
        rPr.insert(0, rf)
        for e in rPr.findall(_qn('w:sz')):
            rPr.remove(e)
        for e in rPr.findall(_qn('w:szCs')):
            rPr.remove(e)
        sz = _OxmlElement('w:sz'); sz.set(_qn('w:val'), '22'); rPr.append(sz)
        sc = _OxmlElement('w:szCs'); sc.set(_qn('w:val'), '22'); rPr.append(sc)

    if cell.paragraphs:
        para = cell.paragraphs[0]
        if para.runs:
            for run in para.runs[1:]:
                run.text = ""
            para.runs[0].text = text
            _apply_calibri(para.runs[0])
        else:
            run = para.add_run(text)
            _apply_calibri(run)
        for extra_para in cell.paragraphs[1:]:
            p = extra_para._element
            p.getparent().remove(p)
    else:
        run = cell.add_paragraph(text).add_run()
        run.text = text
        _apply_calibri(run)
    if align_center:
        center_cell_content(cell)

def _effort_text(value) -> str:
    """Effort for the edit form: "1" not "1.0", but never rounded."""
    try:
        return f"{float(value):g}"
    except (TypeError, ValueError):
        return str(value)


def valid_effort(v: float) -> bool:
    """A real person-day value: finite, > 0 and not absurd ("nan", "inf"
    and "1e3" are accepted by float())."""
    return math.isfinite(v) and 0 < v <= 100


def round_pd(value: float) -> float:
    """Effort rounded to 0.01 PD the way format_effort displays it (half up)."""
    from decimal import Decimal, ROUND_HALF_UP
    return float(Decimal(str(round(float(value), 10))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def format_effort(value) -> str:
    """Format effort with 2 decimal places max, no trailing zeros.
    Uses Decimal for precision to avoid float rounding artifacts.
    Examples: 1.0->1, 0.5->0.5, 1.25->1.25, 3.30->3.3"""
    from decimal import Decimal, ROUND_HALF_UP
    try:
        v = float(value)
    except Exception:
        return "0"
    if not math.isfinite(v):
        return str(v)   # "nan"/"inf" from a damaged file: show it, don't crash
    d = Decimal(str(round(v, 10))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    if d == d.to_integral_value():
        return str(int(d))
    return format(d, "f").rstrip("0")

# ---------------------------------------------------------------------------
# Template extraction / iteration
# ---------------------------------------------------------------------------

def iter_all_paragraphs(doc):
    for p in doc.paragraphs:
        yield p
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    yield p
    for section in doc.sections:
        for container in (section.header, section.footer):
            for p in container.paragraphs:
                yield p
            for table in container.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for p in cell.paragraphs:
                            yield p

def iter_all_tables(doc):
    for table in doc.tables:
        yield table
    for section in doc.sections:
        for container in (section.header, section.footer):
            for table in container.tables:
                yield table

def extract_template_data(template_path) -> tuple[list, list]:
    doc   = Document(template_path)
    users: list[str] = []
    for p in iter_all_paragraphs(doc):
        txt = p.text.strip()
        if txt.startswith("Key person:"):
            name = txt.replace("Key person:", "").strip()
            if name and name not in users:
                users.append(name)
    task_map: dict[int, str] = {}
    for table in doc.tables:
        rows = table.rows
        if len(rows) < 5 or len(table.columns) < 3:
            continue
        if any("Tasks Performed" in c.text for r in rows for c in r.cells):
            for r in rows:
                c0 = r.cells[0].text.strip()
                c1 = " ".join(r.cells[1].text.split())
                if c0.isdigit() and c1:
                    task_map[int(c0)] = c1
    tasks = [(n, task_map[n]) for n in sorted(task_map)]
    return users, tasks

def get_user_tables(doc) -> list[tuple]:
    """Return [(user_name, table), ...].
    Strategy 1: look for 'Key person:' paragraphs before each task table (old template).
    Strategy 2: match task tables positionally to users from config (new template).
    """
    # Find all task tables (have "Tasks Performed" row)
    task_tables = [
        t for t in doc.tables
        if any("Tasks Performed" in c.text for r in t.rows for c in r.cells)
    ]
    if not task_tables:
        return []

    # Strategy 1: Key person paragraphs
    user_names: list[str] = []
    for p in iter_all_paragraphs(doc):
        txt = p.text.strip()
        if txt.startswith("Key person:"):
            name = txt.replace("Key person:", "").strip()
            if name:
                user_names.append(name)

    if user_names and len(user_names) == len(task_tables):
        return list(zip(user_names, task_tables))

    # Strategy 2: positional — use users from config in order
    config_users = load_users_from_config()
    if config_users:
        # Match as many as we have tables
        paired = list(zip(config_users[:len(task_tables)], task_tables))
        return paired

    return []

def replace_text_keep_simple(paragraph, replacements: dict) -> None:
    if not paragraph.text:
        return
    new = paragraph.text
    for old, repl in replacements.items():
        new = new.replace(old, repl)
    if new != paragraph.text:
        paragraph.text = new

# ---------------------------------------------------------------------------
# Word month/date patching
# ---------------------------------------------------------------------------

def _template_month(docx_path: Path) -> tuple[int, int] | None:
    """Month the template was made for, from "Monthly activity report for <Month> <Year>".
    Tags are stripped first, so text split across Word runs is still found."""
    import re
    with zipfile.ZipFile(docx_path) as z:
        for name in z.namelist():
            if not (name.startswith("word/") and name.endswith(".xml")):
                continue
            text = re.sub(r"<[^>]+>", "", z.read(name).decode("utf-8", "ignore"))
            m = re.search(r"Monthly activity report for ([A-Za-z]+) (\d{4})", text)
            if m:
                try:
                    return int(m.group(2)), datetime.strptime(m.group(1), "%B").month
                except ValueError:
                    continue
    return None


def patch_month_and_date_in_docx_file(docx_path, year: int, month: int) -> None:
    docx_path = Path(docx_path)
    repl_map  = build_replacements(year, month)
    replacements = {old: repl_map[key] for old, key in TEMPLATE_REPLACEMENTS}
    # The template may come from any month (e.g. a previous report reused as
    # template): replace THAT month's texts too, not only the April ones.
    tpl_month = _template_month(docx_path)
    if tpl_month and tpl_month != (year, month):
        old_map = build_replacements(*tpl_month)
        for key in ("title", "for_month", "ref", "month_full", "month_short", "month_end_date"):
            replacements.setdefault(old_map[key], repl_map[key])
    new_ref   = repl_map["ref"]
    new_title = repl_map["title"]
    month_end = last_day_of_month(year, month)
    generation_date_obj = date.today()
    generation_date = generation_date_obj.strftime("%d/%m/%Y")
    generation_iso  = generation_date_obj.strftime("%Y-%m-%dT00:00:00Z")
    month_end_iso   = month_end.strftime("%Y-%m-%dT00:00:00")
    month_end_date  = repl_map["month_end_date"]
    ns = {
        "w":     "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        "cp":    "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
        "dc":    "http://purl.org/dc/elements/1.1/",
        "vt":    "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes",
        "cust":  "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties",
        "cover": "http://schemas.microsoft.com/office/2006/coverPageProps",
    }

    def replace_text(text: str | None) -> str | None:
        if text is None:
            return text
        out = text
        for old, new in replacements.items():
            out = out.replace(old, new)
        if out.startswith("EXO_EUM_EPS-Sterna_MAR_"):
            out = new_ref
        return out

    def patch_xml(name: str, data: bytes) -> bytes:
        try:
            parser = etree.XMLParser(remove_blank_text=False, recover=True)
            root   = etree.fromstring(data, parser=parser)
        except Exception as exc:
            log.warning("XML parse failed for %s, falling back to text replace: %s", name, exc)
            txt = data.decode("utf-8", errors="ignore")
            for old, new in replacements.items():
                txt = txt.replace(old, new)
            return txt.encode("utf-8")
        for elem in root.iter():
            if isinstance(elem.tag, str) and elem.text:
                elem.text = replace_text(elem.text)
        for elem in root.xpath("//*[local-name()='title' or local-name()='lpstr']"):
            if elem.text and "Monthly activity report" in elem.text:
                elem.text = new_title
        for prop in root.xpath("//cust:property", namespaces=ns):
            prop_name = prop.get("name")
            vals = prop.xpath(".//vt:lpwstr | .//vt:lpstr", namespaces=ns)
            if prop_name == "Reference":
                for v in vals: v.text = new_ref
            elif prop_name == "Date completed":
                for v in vals: v.text = month_end_date
        for elem in root.xpath("//cover:PublishDate", namespaces=ns):
            elem.text = month_end_iso
        for sdt in root.xpath("//w:sdt", namespaces=ns):
            alias = sdt.xpath("./w:sdtPr/w:alias/@w:val", namespaces=ns)
            if alias and alias[0] == "Date de publication":
                for d in sdt.xpath("./w:sdtPr/w:date", namespaces=ns):
                    d.set(qn("w:fullDate"), generation_iso)
                texts = sdt.xpath(".//w:sdtContent//w:t", namespaces=ns)
                if texts:
                    texts[0].text = generation_date
                    for t in texts[1:]: t.text = ""
        for fld in root.xpath("//w:fldSimple[contains(@w:instr, 'Date completed')]", namespaces=ns):
            texts = fld.xpath(".//w:t", namespaces=ns)
            if texts:
                texts[0].text = month_end_date
                for t in texts[1:]: t.text = ""
        for fld in root.xpath("//w:fldSimple[contains(@w:instr, 'Reference')]", namespaces=ns):
            texts = fld.xpath(".//w:t", namespaces=ns)
            if texts:
                texts[0].text = new_ref
                for t in texts[1:]: t.text = ""
        return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=False)

    tmp = docx_path.with_suffix(".tmp.docx")
    with zipfile.ZipFile(docx_path, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.endswith(".xml") and (
                item.filename.startswith("word/")
                or item.filename.startswith("docProps/")
                or item.filename.startswith("customXml/")
            ):
                data = patch_xml(item.filename, data)
            zout.writestr(item, data)
    shutil.move(str(tmp), str(docx_path))

# ---------------------------------------------------------------------------
# Monthly report parameters (config/report_params.txt): cover-page values
# that change over the contract, e.g. a new EUM Technical Officer
# ---------------------------------------------------------------------------

# (name in report_params.txt, label of its cover-table row, document property)
REPORT_PARAMS: list[tuple[str, str, str]] = [
    ("Contract",              "Contract number:",       "Contract"),
    ("Purchase Order",        "Purchase Order:",        "PO"),
    ("WP",                    "WP:",                    "WP"),
    ("Service Level Manager", "Service Level Manager:", ""),
    ("EUM Technical Officer", "EUM Technical Officer:", ""),
]

REPORT_PARAMS_HEADER = """# Monthly report parameters (Edit > Report parameters...)
# Format: Name = value
# An empty value keeps the text of the Word template.
"""


def load_report_params() -> dict[str, str]:
    """The non-empty values of report_params.txt, by parameter name."""
    path = report_params_file()
    if not path.exists():
        return {}
    names = {n.casefold(): n for n, _, _ in REPORT_PARAMS}
    params = {}
    for line in read_config_text(path).splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = (x.strip() for x in line.split("=", 1))
        if key.casefold() in names and value:
            params[names[key.casefold()]] = clean_text(value)
    return params


def save_report_params(params: dict[str, str]) -> None:
    if read_only:
        raise PermissionError(READ_ONLY_MSG)
    lines = [f"{n} = {' '.join(params.get(n, '').split())}" for n, _, _ in REPORT_PARAMS]
    config_dir().mkdir(exist_ok=True)
    report_params_file().write_text(REPORT_PARAMS_HEADER + "\n".join(lines) + "\n", encoding="utf-8")


def _doc_properties(docx_path) -> dict[str, str]:
    """Custom document properties of a .docx (Contract, PO, WP, ...)."""
    with zipfile.ZipFile(docx_path) as z:
        if "docProps/custom.xml" not in z.namelist():
            return {}
        root = etree.fromstring(z.read("docProps/custom.xml"))
    out = {}
    for prop in root:
        vals = [v.text or "" for v in prop if isinstance(v.tag, str)]
        out[prop.get("name", "")] = vals[0] if vals else ""
    return out


def _label_cells(doc, label: str) -> list:
    """Value cells of the cover-table rows whose first cell is `label`."""
    cells = []
    for table in iter_all_tables(doc):
        for row in table.rows:
            first, last = row.cells[0], row.cells[-1]
            if first.text.strip() == label and last._tc is not first._tc:
                cells.append(last)
    return cells


def template_report_params(template_path) -> dict[str, str]:
    """Values the template has now, shown as hints in the parameters dialog."""
    out = {}
    try:
        props = _doc_properties(template_path)
        doc = Document(str(template_path))
    except Exception as exc:
        log.warning("template_report_params: %s", exc)
        return out
    for name, label, prop in REPORT_PARAMS:
        if prop:
            out[name] = props.get(prop, "")
        else:
            cells = _label_cells(doc, label)
            out[name] = cells[0].text.strip() if cells else ""
    return out


def patch_report_params_in_docx_file(docx_path, params: dict[str, str]) -> None:
    """Values held in document properties (Contract, PO, WP): the property,
    the DOCPROPERTY fields showing it, and its old text where it is long
    enough to be unambiguous (a contract number, not "06")."""
    docx_path = Path(docx_path)
    by_prop = {prop: params[name] for name, _, prop in REPORT_PARAMS if prop and params.get(name)}
    if not by_prop:
        return
    old_props = _doc_properties(docx_path)
    replacements = {old_props[p]: v for p, v in by_prop.items()
                    if len(old_props.get(p, "")) >= 6 and old_props[p] != v}
    field = re.compile(r"DOCPROPERTY\s+\"?([^\"\\]+?)\"?\s")
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}

    def patch_xml(data: bytes) -> bytes:
        root = etree.fromstring(data, parser=etree.XMLParser(remove_blank_text=False, recover=True))
        for elem in root.iter():
            if isinstance(elem.tag, str) and elem.text:
                for old, new in replacements.items():
                    elem.text = elem.text.replace(old, new)
        for prop in root.xpath("//*[local-name()='property']"):
            if prop.get("name") in by_prop:
                for v in prop:
                    if isinstance(v.tag, str):
                        v.text = by_prop[prop.get("name")]
        for fld in root.xpath("//w:fldSimple", namespaces=ns):
            m = field.search(fld.get(qn("w:instr"), "") + " ")
            if m and m.group(1).strip() in by_prop:
                texts = fld.xpath(".//w:t", namespaces=ns)
                if texts:
                    texts[0].text = by_prop[m.group(1).strip()]
                    for t in texts[1:]: t.text = ""
        return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=False)

    tmp = docx_path.with_suffix(".tmp.docx")
    with zipfile.ZipFile(docx_path, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.endswith(".xml") and item.filename.startswith(("word/", "docProps/")):
                data = patch_xml(data)
            zout.writestr(item, data)
    shutil.move(str(tmp), str(docx_path))


def apply_report_params_to_doc(doc, params: dict[str, str]) -> None:
    """Values typed in cover-table cells (EUM Technical Officer, Service Level
    Manager): the cell keeps its font, only the text changes."""
    import copy
    for name, label, prop in REPORT_PARAMS:
        if prop or not params.get(name):
            continue
        for cell in _label_cells(doc, label):
            para = cell.paragraphs[0]
            if para.runs:
                para.runs[0].text = params[name]
                for run in para.runs[1:]:
                    run.text = ""
            else:
                run = para.add_run(params[name])
                mark = para._p.find(qn("w:pPr") + "/" + qn("w:rPr"))
                if mark is not None:   # font of the empty cell's paragraph mark
                    run._r.insert(0, copy.deepcopy(mark))
            for extra in cell.paragraphs[1:]:
                extra._p.getparent().remove(extra._p)

# ---------------------------------------------------------------------------
# Report generation helpers
# ---------------------------------------------------------------------------

def user_wps(name: str) -> list[str]:
    """WPs of a user, from the initials column of tasks.txt: the WP with most
    of their tasks first, SLM last (Marco BRUNO -> MaB -> WP7)."""
    initials = initials_for_user(name).casefold() if name else ""   # "Mab" here, "MaB" in tasks.txt
    count = Counter(wp for (_, wp), people in _initials_map.items()
                    if wp and initials in (p.casefold() for p in people))
    return sorted(count, key=lambda w: (w.upper().startswith("SLM"), -count[w], w))


def user_main_wp(name: str) -> str:
    """The WP a user works on (not SLM), or "" if tasks.txt does not say."""
    wps = [w for w in user_wps(name) if not w.upper().startswith("SLM")]
    return wps[0] if wps else ""


def initials_for_user(name: str) -> str:
    """Return initials for a user — from config if available, else auto-generated."""
    if name in _users_initials:
        return _users_initials[name]
    # Fallback: auto-generate
    parts = name.replace("\t", " ").split()
    if len(parts) >= 2:
        return (parts[0][:2] + parts[-1][:1]).title()
    return name[:3]

def configured_groups() -> list[str]:
    """Weekly summary sections: the WPs of tasks.txt, or its projects if it has no WPs."""
    wps = {wp for (_, wp) in _project_map if wp}
    return sorted(wps) if wps else sorted(set(_project_map.values()))


def entry_wp(a: dict) -> str:
    """WP of an entry. Entries created before the WP column existed, or
    imported from CSV, have no task_wp: recover it from config/tasks.txt
    (exact title first, then task number if it is unique across WPs)."""
    wp = a.get("task_wp", "") or ""
    if wp or a.get("entry_type", "Activity") != "Activity":
        return wp
    title = _norm_title(a.get("task_title", ""))
    if title:
        by_title = {k[1] for k in _project_map if _norm_title(_task_titles.get(k, "")) == title}
        if len(by_title) == 1:
            return by_title.pop()
    try:
        n = int(a.get("task_no", 0) or 0)
    except Exception:
        return ""
    by_no = {k[1] for k in _project_map if k[0] == n}
    return by_no.pop() if len(by_no) == 1 else ""


def project_for_task(task_no, wp: str = "") -> str:
    try:
        n = int(task_no)
    except Exception:
        return "Common"
    return _project_map.get((n, wp), _project_map.get((n, ""), "Common"))

# ---------------------------------------------------------------------------
# Description suggestions: the descriptions already used for a task, so that
# the same activity keeps the same words (one bullet in the monthly report)
# ---------------------------------------------------------------------------

SUGGESTION_WEEKS = 26   # archives read for the suggestions: about six months


def recent_archived_entries(weeks: int = SUGGESTION_WEEKS) -> list:
    """Entries of the weekly archives of the last ``weeks`` weeks (unreadable files skipped)."""
    first = date.today() - timedelta(weeks=weeks)
    out = []
    for path in weekly_archive_files():
        try:
            y, cw = (int(x) for x in re.findall(r"\d+", path.stem))
            if iso_week_monday(y, cw) + timedelta(days=6) < first:
                continue
            out += normalise_data(json.loads(path.read_text(encoding="utf-8")))
        except Exception as exc:
            log.warning("suggestions: skipping %s: %s", path.name, exc)
    return out


def _description_key(text: str) -> str:
    """Descriptions that differ only in case, spaces or a final full stop are one suggestion."""
    return " ".join(str(text).split()).rstrip(".;").casefold()


def description_suggestions(entries, task_no, wp: str, typed: str = "", limit: int = 8) -> list[str]:
    """Descriptions already used for this task (any user), most used and most recent first.

    ``typed``: only those containing every word typed (anywhere, any case); the text already typed
    in full is not suggested again. Each description is given in its most used spelling."""
    try:
        task_no = int(task_no)
    except (TypeError, ValueError):
        return []
    wp = normalise_wp(wp or "")
    groups: dict[str, dict] = {}
    for a in entries:
        if a.get("entry_type", "Activity") != "Activity" or int(a.get("task_no", 0) or 0) != task_no:
            continue
        if normalise_wp(entry_wp(a)) != wp:
            continue
        text = " ".join(str(a.get("description", "")).split())
        key = _description_key(text)
        if not key:
            continue
        g = groups.setdefault(key, {"count": 0, "last": "", "spellings": Counter()})
        g["count"] += 1
        g["last"] = max(g["last"], str(a.get("date", "")))
        g["spellings"][text] += 1
    words = _description_key(typed).split()
    typed_key = _description_key(typed)
    found = [(g["count"], g["last"], g["spellings"].most_common(1)[0][0]) for key, g in groups.items()
             if key != typed_key and all(w in key for w in words)]
    found.sort(key=lambda x: (x[0], x[1]), reverse=True)
    return [text for _, _, text in found[:limit]]


def _clean_bullet(text: str) -> str:
    text = " ".join(str(text or "").split())
    return text.rstrip(".;") + "." if text else ""

def _weekly_items_for_period(data: list, start: date, end: date) -> dict[str, list]:
    """Group activity descriptions by WP (or project if no WP).
    Returns {wp_or_project: [description, ...]} deduplicated."""
    grouped: dict[str, list] = {}
    for a in normalise_data(data):
        if a.get("entry_type") != "Activity":
            continue
        try:
            d = safe_date(a["date"])
        except Exception:
            continue
        if not (start <= d <= end):
            continue
        # No description: fall back to the task title rather than dropping the entry
        desc = _clean_bullet(a.get("description", "") or a.get("task_title", ""))
        if not desc:
            continue
        wp      = entry_wp(a)
        project = project_for_task(int(a.get("task_no", 0) or 0), wp)
        # Group key: WP if present, else project
        group_key = wp if wp else project
        grouped.setdefault(group_key, []).append(desc)
    out: dict[str, list] = {}
    for key, items in grouped.items():
        seen:   set  = set()
        unique: list = []
        for desc in items:
            k = desc.lower()
            if k not in seen:
                seen.add(k)
                unique.append(desc)
        out[key] = unique
    return out

# ---------------------------------------------------------------------------
# Next-week plan persistence
# ---------------------------------------------------------------------------

def week_after(year: int, cw: int) -> tuple[int, int]:
    return iso_year_week_for_date(iso_week_monday(year, cw) + timedelta(days=7))


def load_next_week_plan(target: tuple[int, int] | None = None) -> dict[str, list[str]]:
    """Returns {group: [bullet, ...]} or empty dict.
    The file records the week it plans for; with `target`, a plan written
    for another week is ignored so an old plan never reappears as "Next week".
    Files from older versions have no week and are returned as they are."""
    if not next_week_file().exists():
        return {}
    try:
        raw = json.loads(next_week_file().read_text(encoding="utf-8"))
    except Exception as exc:
        log.warning("load_next_week_plan failed: %s", exc)
        return {}
    if isinstance(raw, dict) and "plan" in raw and "target_week" in raw:
        if target is not None and tuple(raw["target_week"]) != tuple(target):
            return {}
        return raw["plan"]
    return raw


def regroup_plan(plan: dict[str, list[str]], groups: list[str],
                 mark: bool = False) -> dict[str, list[str]]:
    """Move plan sections that are not among `groups` (e.g. "EPS-Sterna",
    saved by a version that grouped by project) into a group: the project's
    WP if it has only one, otherwise the first group. With `mark`, a comment
    line says where moved lines came from (the editor ignores # lines)."""
    if not groups:
        return dict(plan)
    out = {g: list(plan.get(g, [])) for g in groups if g in plan}
    for key, items in plan.items():
        if key in groups or not items:
            continue
        wps = {wp for (_, wp), proj in _project_map.items() if proj == key and wp in groups}
        fallback = next((g for g in groups if not is_slm_wp(g)), groups[0])
        target = wps.pop() if len(wps) == 1 else fallback
        moved = ([f"# from {key} (older plan): check the WP"] if mark else []) + list(items)
        out.setdefault(target, []).extend(moved)
    return out


def save_next_week_plan(plan: dict[str, list[str]], target: tuple[int, int]) -> None:
    """Raises on failure: the caller tells the user."""
    atomic_write_json(next_week_file(), {"target_week": list(target), "plan": plan})

# ---------------------------------------------------------------------------
# Weekly text generation (with optional next-week plan override)
# ---------------------------------------------------------------------------

def generate_weekly_text(
    data: list,
    start_s: str,
    end_s: str,
    cw=None,
    year=None,
    next_week_plan: dict | None = None,
) -> str:
    start        = safe_date(start_s)
    end          = safe_date(end_s)
    achievements = _weekly_items_for_period(data, start, end)

    # Next-week items: prefer explicit plan, fall back to data
    if next_week_plan:
        plan = regroup_plan(next_week_plan, configured_groups())
        next_steps = {k: [_clean_bullet(b) for b in v if b.strip() and not b.strip().startswith("#")]
                      for k, v in plan.items()}
    else:
        next_start = start + timedelta(days=7)
        next_end   = end   + timedelta(days=7)
        next_steps = _weekly_items_for_period(data, next_start, next_end)

    def add_section(lines, key, items, empty_label):
        # Skip empty Common sections
        if not items and "common" in key.lower():
            return
        lines.append(f"{key}:")
        if items:
            # plain lines: the mail client adds its own bullets on paste
            lines.extend(items)
        else:
            lines.append(empty_label)
        lines.append("")

    lines: list[str] = []
    if year and cw:
        lines.append(f"CW{int(cw):02d} / {year}")
        lines.append("")
    lines.append("Current Week")
    lines.append("")
    # Every configured group is listed (an empty WP says "No activities this
    # week" instead of disappearing), plus any group found in the data.
    order = lambda k: (0 if k.upper().startswith("WP") else 1 if k.upper() == "SLM" else 2, k)
    all_keys = sorted(set(configured_groups()) | set(achievements), key=order)
    if not all_keys:
        all_keys = ["EPS-Sterna", "EPS-Aeolus", "Common"]
    for key in all_keys:
        add_section(lines, key, achievements.get(key, []), "No activities this week.")
    lines.append("Next week")
    lines.append("")
    next_keys = sorted(set(configured_groups()) | set(next_steps), key=order) or all_keys
    for key in next_keys:
        add_section(lines, key, next_steps.get(key, []), "To be defined.")
    return "\n".join(lines).strip()

# ---------------------------------------------------------------------------
# Monthly Word generation
# ---------------------------------------------------------------------------

def _norm_title(text: str) -> str:
    """Lower-case, collapse whitespace and drop trailing punctuation for title matching."""
    return " ".join(str(text or "").lower().split()).rstrip(" .;:")


def _match_template_row(entry: dict, task_rows: list[tuple], table_wp: str) -> int | None:
    """Return the row index of the template task row an entry belongs to.
    task_rows: [(row_idx, task_no, normalised_title), ...]
    Title match wins over number match, because task numbers in tasks.txt
    (which may restart per WP) do not have to follow the template numbering.
    """
    title = _norm_title(entry.get("task_title", ""))
    n     = int(entry.get("task_no", 0) or 0)
    wp    = entry.get("task_wp", "")
    if title:
        exact = [r for r in task_rows if r[2] == title]
        cont  = [r for r in task_rows if r[2] and (title in r[2] or r[2] in title)]
        for cands in (exact, cont):
            if len(cands) == 1:
                return cands[0][0]
            same_no = [r for r in cands if r[1] == n]
            if same_no:
                return same_no[0][0]
        # Near-identical wording (e.g. template adds "(e.g. ...)")
        import difflib
        scored = sorted(((difflib.SequenceMatcher(None, title, r[2]).ratio(), r[0])
                         for r in task_rows if r[2]), reverse=True)
        if scored and scored[0][0] >= 0.85 and (len(scored) == 1 or scored[1][0] < scored[0][0] - 0.05):
            return scored[0][1]
    # Number fallback only when the numbering scheme can be trusted
    if not wp or not table_wp or wp == table_wp:
        for r in task_rows:
            if r[1] == n:
                return r[0]
    return None


def generate_monthly_docx(template_path, data: list, year: int, month: int, out_path: str,
                          hide_empty: bool = False) -> list[str]:
    """Fill the Word template. Returns warnings for entries that could not be placed.
    hide_empty: drop the task rows (and their description rows) without effort."""
    # Update month/date text on a copy of the TEMPLATE first: patching the
    # finished document would also rewrite users' descriptions
    # (e.g. "the April 2026 review" -> "the September 2026 review").
    import tempfile
    with tempfile.TemporaryDirectory() as td:
        patched = Path(td) / "template.docx"
        shutil.copy2(template_path, patched)
        patch_month_and_date_in_docx_file(patched, year, month)
        params = load_report_params()
        patch_report_params_in_docx_file(patched, params)
        doc = Document(str(patched))
        apply_report_params_to_doc(doc, params)
    month_start = date(year, month, 1)
    month_end   = last_day_of_month(year, month)
    user_tables = get_user_tables(doc)

    # Verify names in template match users in config
    template_users = [u for u, _ in user_tables]
    config_users   = list(_users_initials.keys()) if _users_initials else []
    if config_users:
        missing_in_template = [u for u in config_users if u not in template_users]
        missing_in_config   = [u for u in template_users if u not in config_users]
        warnings = []
        if missing_in_template:
            warnings.append(f"In config but NOT in template: {', '.join(missing_in_template)}")
        if missing_in_config:
            warnings.append(f"In template but NOT in config: {', '.join(missing_in_config)}")
        if warnings:
            log.warning("User mismatch between config and template: %s", "; ".join(warnings))
            # Non-blocking — continue with what the template has

    activities_by_user_task: dict = defaultdict(list)
    leave_by_user: dict = defaultdict(float)
    unmapped: list[str] = []
    # Match entry users to template names ignoring case and spacing
    # ("Fabio Cialfi" in users.txt vs "Fabio CIALFI" in the template)
    _norm_user = lambda u: " ".join(str(u).split()).casefold()
    tpl_name = {_norm_user(u): u for u in template_users}
    canon = lambda u: tpl_name.get(_norm_user(u), u)
    for a in normalise_data(data):
        a = dict(a, user=canon(a.get("user", "")))
        try:
            d = safe_date(a["date"])
        except Exception:
            continue
        if not (month_start <= d <= month_end):
            continue
        et = a.get("entry_type", "Activity")
        if et == "Activity":
            task_no = int(a.get("task_no", 0) or 0)
            # WP recovered for entries archived before the WP column existed,
            # so WP6 T1 and SLM T1 of the same user are not lumped together
            task_wp = entry_wp(a)
            a["task_wp"] = task_wp
            if task_no > 0:
                key = (a.get("user", ""), task_no, task_wp, _norm_title(a.get("task_title", "")))
                activities_by_user_task[key].append(a)
            else:
                unmapped.append(f"{a.get('user', '')}: {a.get('date', '')} activity without task "
                                f"({format_effort(a.get('effort', 0))} PD)")
        elif et in ("Holiday", "Sick Leave"):
            # FIX C: only count genuine leave entries (not malformed Activities)
            leave_by_user[a.get("user", "")] += float(a.get("effort", 0) or 0)
        # Other entry_types silently ignored
    # Users with activity but no table in the template: their effort would vanish
    for u in sorted({k[0] for k in activities_by_user_task} - set(template_users)):
        pd = sum(float(a.get("effort", 0) or 0)
                 for (uu, *_), acts in activities_by_user_task.items() if uu == u for a in acts)
        unmapped.append(f"{u or '(no user)'}: {format_effort(pd)} PD — user not in template")
    for u in sorted(set(leave_by_user) - set(template_users)):
        if leave_by_user[u]:
            unmapped.append(f"{u or '(no user)'}: {format_effort(leave_by_user[u])} days of leave "
                            "— user not in template")
    # Pre-compute total effort per user (summing across all tasks and WPs)
    effort_by_user: dict[str, float] = {}
    for (u, *_), acts in activities_by_user_task.items():
        effort_by_user[u] = effort_by_user.get(u, 0.0) + sum(
            float(a.get("effort", 0) or 0) for a in acts
        )

    user_efforts: dict[str, float] = {}
    for user, table in user_tables:
        total_effort = 0.0
        # Detect which WP this table belongs to from header row
        table_wp = ""
        for r in table.rows[:3]:
            for c in r.cells:
                txt = c.text.strip()
                if txt.upper().startswith("WP-") or txt.upper().startswith("WP"):
                    table_wp = txt.replace("-", "")  # "WP-06" -> "WP06", "WP6"
                    # Normalise: "WP06" -> "WP6"
                    try:
                        table_wp = "WP" + str(int(table_wp[2:]))
                    except Exception:
                        pass
                    break
            if table_wp:
                break

        rows = list(table.rows)
        task_rows = [
            (idx, int(r.cells[0].text.strip()), _norm_title(r.cells[1].text))
            for idx, r in enumerate(rows) if r.cells[0].text.strip().isdigit()
        ]
        # Assign every entry of this user to exactly ONE template row, so that
        # effort can never be counted twice (or silently dropped).
        acts_by_row: dict[int, list] = defaultdict(list)
        for (u, n, wp, _), entries in activities_by_user_task.items():
            if u != user:
                continue
            row_idx = _match_template_row(entries[0], task_rows, table_wp)
            if row_idx is None:
                pd = sum(float(a.get("effort", 0) or 0) for a in entries)
                unmapped.append(f"{user}: {wp + ' ' if wp else ''}task {n} "
                                f"({format_effort(pd)} PD) — not found in template")
                continue
            acts_by_row[row_idx].extend(entries)

        empty_rows: list = []   # task + description rows of tasks without effort
        for idx, r in enumerate(rows):
            c0 = r.cells[0].text.strip()
            if c0.isdigit():
                acts    = acts_by_row.get(idx, [])
                # rounded as displayed, so the rows add up to the totals
                effort  = round_pd(sum(float(a.get("effort", 0) or 0) for a in acts))
                total_effort += effort
                set_cell_text(r.cells[2], format_effort(effort))
                if idx + 1 < len(rows):
                    desc_cell = rows[idx + 1].cells[1]
                    if effort > 0 and acts:
                        # Deduplicate descriptions preserving order
                        seen_desc: set = set()
                        unique_descs: list = []
                        for a in acts:
                            d = (a.get("description") or "").strip()
                            if d and d.lower() not in seen_desc:
                                seen_desc.add(d.lower())
                                unique_descs.append(d)
                        text = "\n".join(f"• {d}" for d in unique_descs) if unique_descs else "No activity in the reporting period"
                    else:
                        text = "No activity in the reporting period"
                    set_cell_text(desc_cell, text)
                if effort <= 0:
                    empty_rows.append(r)
                    if idx + 1 < len(rows) and not rows[idx + 1].cells[0].text.strip().isdigit():
                        empty_rows.append(rows[idx + 1])
        if hide_empty:
            n_task_rows = len(task_rows)
            n_empty = sum(1 for r in empty_rows if r.cells[0].text.strip().isdigit())
            # a user with no activity at all keeps the first task row, so the
            # table still says "No activity in the reporting period"
            if n_empty == n_task_rows:
                empty_rows = empty_rows[2:] if len(empty_rows) > 1 and \
                    not empty_rows[1].cells[0].text.strip().isdigit() else empty_rows[1:]
            for r in empty_rows:
                r._tr.getparent().remove(r._tr)
        user_efforts[user] = total_effort
        for r in table.rows:
            label = r.cells[1].text.strip()
            if label == "MONTH":
                set_cell_text(r.cells[2], month_label(month_start))
            if "EFFORTS ALLOCATED" in label:
                set_cell_text(r.cells[2], format_effort(total_effort))
    for table in doc.tables:
        if not table.rows:
            continue
        first_text = " ".join(cell.text for cell in table.rows[0].cells)
        def _match_user_by_initials(code: str) -> str | None:
            """Find user whose initials match code (case-insensitive)."""
            code_lower = code.lower()
            # Try exact match first
            for u in user_efforts:
                if initials_for_user(u) == code:
                    return u
            # Case-insensitive fallback
            for u in user_efforts:
                if initials_for_user(u).lower() == code_lower:
                    return u
            # Try matching against full name fragments
            for u in user_efforts:
                parts = u.split()
                if len(parts) >= 2:
                    auto = (parts[0][:2] + parts[-1][:1]).title()
                    if auto.lower() == code_lower:
                        return u
            return None

        if "Total effort" in first_text:
            total = 0.0
            for row in table.rows[1:]:
                code = row.cells[0].text.strip()
                if not code or code.upper() == "TOTAL":
                    continue
                matched = _match_user_by_initials(code)
                if matched:
                    val = round_pd(user_efforts[matched]); total += val
                    set_cell_text(row.cells[2], format_effort(val))
                else:
                    log.warning("No user match for initials code: %r — available: %s",
                                code, [initials_for_user(u) for u in user_efforts])
                    set_cell_text(row.cells[2], "0")   # never leave the template's number
                    unmapped.append(f"Effort summary: code {code!r} matches no user — set to 0")
            for row in table.rows:
                if row.cells[0].text.strip().upper() == "TOTAL":
                    set_cell_text(row.cells[2], format_effort(total))

        if "Total absence" in first_text:
            total_abs = 0.0
            for row in table.rows[1:]:
                code = row.cells[0].text.strip()
                if not code or code.upper() == "TOTAL":
                    continue
                matched = _match_user_by_initials(code)
                if matched:
                    val = round_pd(leave_by_user.get(matched, 0.0)); total_abs += val
                    set_cell_text(row.cells[2], format_effort(val))
                else:
                    set_cell_text(row.cells[2], "0")
                    unmapped.append(f"Absence summary: code {code!r} matches no user — set to 0")
            for row in table.rows:
                if row.cells[0].text.strip().upper() == "TOTAL":
                    set_cell_text(row.cells[2], format_effort(total_abs))
    for table in iter_all_tables(doc):
        for row in table.rows:
            for cell in row.cells:
                center_cell_content(cell)
    doc.save(out_path)
    for msg in unmapped:
        log.warning("monthly: %s", msg)
    return unmapped

# ---------------------------------------------------------------------------
# Excel export
# ---------------------------------------------------------------------------

def export_to_xlsx(data: list, out_path: str) -> None:
    if not HAS_OPENPYXL:
        raise RuntimeError("openpyxl is not installed. Run: pip install openpyxl")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Activities"

    header_fill = PatternFill("solid", fgColor="1E3A5F")
    header_font = Font(bold=True, color="FFFFFF", name="Calibri", size=10)
    thin = Side(style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    alt_fill = PatternFill("solid", fgColor="F0F4FA")

    headers = ["Date", "User", "Type", "Task No", "Task Title", "Effort (PD)", "Description"]
    col_widths = [13, 22, 14, 9, 40, 12, 60]
    ws.row_dimensions[1].height = 18
    for col_idx, (h, w) in enumerate(zip(headers, col_widths), 1):
        cell = ws.cell(row=1, column=col_idx, value=h)
        cell.font   = header_font
        cell.fill   = header_fill
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[get_column_letter(col_idx)].width = w

    data_norm = normalise_data(data)
    for row_idx, a in enumerate(data_norm, 2):
        fill = alt_fill if row_idx % 2 == 0 else PatternFill()
        values = [
            a.get("date", ""),
            a.get("user", ""),
            a.get("entry_type", ""),
            a.get("task_no", ""),
            a.get("task_title", ""),
            a.get("effort", ""),
            a.get("description", ""),
        ]
        for col_idx, val in enumerate(values, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            if isinstance(val, str) and val.startswith("="):
                cell.data_type = "s"   # text such as "=> follow-up", not a formula
            cell.border = border
            cell.fill   = fill
            cell.font   = Font(name="Calibri", size=10)
            cell.alignment = Alignment(
                vertical="center",
                wrap_text=(col_idx == 7),
                horizontal="center" if col_idx in (1, 3, 4, 6) else "left",
            )

    # Totals row
    total_row = len(data_norm) + 2
    ws.cell(row=total_row, column=5, value="TOTAL").font = Font(bold=True, name="Calibri", size=10)
    # activities only, like "Summary by User" (leave is not effort)
    total_effort = sum(float(a.get("effort", 0) or 0) for a in data_norm
                       if a.get("entry_type") == "Activity")
    tc = ws.cell(row=total_row, column=6, value=total_effort)
    tc.font   = Font(bold=True, name="Calibri", size=10)
    tc.fill   = PatternFill("solid", fgColor="D6E4F0")
    tc.border = border
    tc.alignment = Alignment(horizontal="center")

    # Per-user summary sheet
    ws2 = wb.create_sheet("Summary by User")
    ws2.column_dimensions["A"].width = 28
    ws2.column_dimensions["B"].width = 14
    ws2.cell(row=1, column=1, value="User").font         = header_font
    ws2.cell(row=1, column=1).fill                       = header_fill
    ws2.cell(row=1, column=2, value="Total PD").font     = header_font
    ws2.cell(row=1, column=2).fill                       = header_fill
    by_user: dict[str, float] = defaultdict(float)
    for a in data_norm:
        if a.get("entry_type") == "Activity":
            by_user[a.get("user", "")] += float(a.get("effort", 0) or 0)
    for r, (user, pd) in enumerate(sorted(by_user.items()), 2):
        ws2.cell(row=r, column=1, value=user)
        ws2.cell(row=r, column=2, value=pd).alignment = Alignment(horizontal="center")

    wb.save(out_path)

# ---------------------------------------------------------------------------
# Import helpers
# ---------------------------------------------------------------------------

# ---------------------------------------------------------------------------
# Meetings from the Outlook calendar: one entry per meeting, effort = hours / 8 rounded up to 0.1 PD
# ---------------------------------------------------------------------------

HOURS_PER_PD = 8
# Outlook "Show time as" (BusyStatus)
BUSY_STATES = {0: "Free", 1: "Tentative", 2: "Busy", 3: "Out of office", 4: "Working elsewhere"}
DEFAULT_MEETING_EXCLUDE = "Maintenance, Downtime, Placeholder, Weekend Weather, Cooking, Lunchtime"
_SUBJECT_PREFIX = re.compile(r"^\s*(?:(?:upd(?:ated)?\s*\d*|re|fw|fwd|aw|wg|canceled|cancelled|copy)\s*:\s*)+",
                             re.IGNORECASE)


def meeting_settings_file() -> Path:
    """Per-user choices of the meeting import (next to app_state.json)."""
    return APP_STATE_FILE.with_name("meeting_import.json")


def load_meeting_settings() -> dict:
    try:
        return json.loads(meeting_settings_file().read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def save_meeting_settings(settings: dict) -> None:
    try:
        meeting_settings_file().write_text(json.dumps(settings, indent=2, ensure_ascii=False), encoding="utf-8")
    except OSError as exc:
        log.warning("save_meeting_settings: %s", exc)


def clean_meeting_subject(subject: str) -> str:
    """"Upd1: EPS Sterna CCB" -> "EPS Sterna CCB" (also RE:, FW:, Canceled:)."""
    return " ".join(_SUBJECT_PREFIX.sub("", str(subject or "")).split())


def meeting_hours(m: dict) -> float:
    return max(0.0, (m["end"] - m["start"]).total_seconds() / 3600)


def meeting_effort(m: dict) -> float:
    """Person-days of a meeting: its duration / 8 h, rounded up to 0.1 PD
    (30 min -> 0.1, 1 h -> 0.2, 4 h -> 0.5)."""
    return math.ceil(round(meeting_hours(m) / HOURS_PER_PD * 10, 6)) / 10


def meeting_preselected(m: dict, exclude_words) -> bool:
    """Ticked by default: a timed, busy meeting of some length, not cancelled
    and without any of the excluded words in its subject."""
    subject = m["subject"].casefold()
    return (not m["all_day"] and m["busy"] == 2 and not m.get("cancelled")
            and meeting_hours(m) > 0 and "holiday" not in m.get("categories", "").casefold()
            and not any(w.casefold() in subject for w in exclude_words if w.strip()))


def parse_exclude_words(text: str) -> list[str]:
    return [w.strip() for w in str(text).split(",") if w.strip()]


def read_outlook_csv(path, start: datetime, end: datetime) -> list[dict]:
    """Meetings starting in [start, end) from a calendar exported by Outlook
    (File > Open & Export > Import/Export > Export to a file > CSV)."""
    import csv as _csv
    raw = Path(path).read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = raw.decode("cp1252", errors="replace")
    rows = list(_csv.DictReader(io.StringIO(text)))
    # day/month or month/day: the first value whose first or second number is > 12 says it
    day_first = True
    for r in rows:
        for key in ("Start Date", "End Date"):
            nums = re.findall(r"\d+", r.get(key) or "")
            if len(nums) >= 2 and int(nums[0]) > 12:
                day_first = True; break
            if len(nums) >= 2 and int(nums[1]) > 12:
                day_first = False; break
        else:
            continue
        break
    date_fmt = "%d/%m/%Y" if day_first else "%m/%d/%Y"

    def when(d, t):
        d = re.sub(r"[.-]", "/", (d or "").strip())
        for tf in ("%H:%M:%S", "%H:%M", "%I:%M:%S %p", "%I:%M %p"):
            try:
                return datetime.strptime(f"{d} {(t or '00:00:00').strip()}", f"{date_fmt} {tf}")
            except ValueError:
                continue
        raise ValueError(d)

    out = []
    for r in rows:
        try:
            m = {"start": when(r.get("Start Date"), r.get("Start Time")),
                 "end": when(r.get("End Date") or r.get("Start Date"), r.get("End Time")),
                 "subject": r.get("Subject", "") or "",
                 "all_day": str(r.get("All day event", "")).strip().lower() == "true",
                 "busy": int(r.get("Show time as") or 2),
                 "categories": r.get("Categories", "") or ""}
        except ValueError:
            continue
        if start <= m["start"] < end:
            out.append(m)
    return sorted(out, key=lambda m: m["start"])


# Why the Outlook link is not available ("" when it is), shown in the import window
outlook_problem = ""


def outlook_available() -> bool:
    """Classic Outlook can be read here (Windows, pywin32 in the build). The
    module is really imported: in the exe a missing part of pywin32 shows up
    only then."""
    global outlook_problem
    if sys.platform != "win32":
        outlook_problem = "only on Windows"
        return False
    try:
        import win32com.client.dynamic
        importlib.import_module("win32timezone")   # needed for the meeting times
        outlook_problem = "" if hasattr(win32com.client.dynamic, "Dispatch") else "pywin32 incomplete"
    except Exception as exc:   # ImportError, or a DLL of pywin32 missing in the exe
        outlook_problem = f"pywin32 not in this build ({type(exc).__name__}: {exc})"
        log.warning("Outlook link not available: %s", outlook_problem)
    return not outlook_problem


def read_outlook_meetings(start: datetime, end: datetime) -> list[dict]:
    """Meetings starting in [start, end) from the default calendar of the classic
    Outlook running on this PC (its own profile: the work account). Recurring
    meetings are expanded. Only date, time, subject, busy state and categories
    are read: no attendees or body, so Outlook shows no security prompt."""
    import locale
    import win32com.client.dynamic
    importlib.import_module("win32timezone")   # pywin32 needs it for the meeting times (hidden import in build.bat)
    # dynamic dispatch: no makepy cache to write (it cannot be written inside the exe)
    ns = win32com.client.dynamic.Dispatch("Outlook.Application").GetNamespace("MAPI")
    items = ns.GetDefaultFolder(9).Items          # 9 = olFolderCalendar
    items.Sort("[Start]")
    items.IncludeRecurrences = True               # one item per occurrence

    def naive(t):
        return datetime(t.year, t.month, t.day, t.hour, t.minute, t.second)

    try:   # Restrict wants the dates in the Windows date format
        locale.setlocale(locale.LC_TIME, "")
        fmt = lambda d: d.strftime("%x %H:%M")
        found = items.Restrict(f"[Start] >= '{fmt(start)}' AND [Start] < '{fmt(end)}'")
    except Exception as exc:
        log.warning("Outlook Restrict failed (%s): reading the calendar in order", exc)
        found = items
    out = []
    item = found.GetFirst()
    seen = 0
    while item is not None and seen < 50000:
        seen += 1
        try:
            s, e = naive(item.Start), naive(item.End)
            if s >= end:
                break
            if s >= start:
                out.append({"start": s, "end": e, "subject": item.Subject or "",
                            "all_day": bool(item.AllDayEvent), "busy": int(item.BusyStatus),
                            "categories": item.Categories or "",
                            "cancelled": int(getattr(item, "MeetingStatus", 0) or 0) in (5, 7)})
        except Exception as exc:   # an item that is not an appointment
            log.warning("Outlook item skipped: %s", exc)
        item = found.GetNext()
    return out


NEW_OUTLOOK_TEXT = ("Outlook on this PC cannot be read: this is probably the new Outlook, which does not "
                    "let other programs read the calendar.\n\nSwitch \"New Outlook\" off (top right in "
                    "Outlook) to use classic Outlook, or use a CSV exported from classic Outlook.")


def meeting_error_text(exc: Exception, source: str) -> str:
    """Message for a failed meeting import. Reading Outlook fails at
    Outlook.Application / GetNamespace when the PC has the new Outlook (no COM)."""
    if source == "outlook":
        return f"{NEW_OUTLOOK_TEXT}\n\n(Details: {exc})"
    return f"The meetings could not be read:\n{exc}"


def meeting_task(tasks, user: str = "", saved: dict | None = None) -> tuple | None:
    """The task proposed for a user's meetings: the last one they used (saved:
    {user: [task_no, wp]}); else the meeting task of their WP; else task 1 (the
    first) of their WP; without a WP for them, the first meeting task."""
    last = (saved or {}).get(user)
    if last:
        found = next(((n, t, wp) for n, t, wp in tasks if [n, wp] == list(last)), None)
        if found:
            return found
    wp = user_main_wp(user) if user else ""
    if wp:
        mine = sorted((t for t in tasks if t[2] == wp), key=lambda t: t[0])
        return next((t for t in mine if "meeting" in t[1].casefold()), mine[0] if mine else None)
    return next(((n, t, wp) for n, t, wp in tasks if "meeting" in t.casefold()), None)


def meeting_entries(meetings, user: str, task: tuple) -> list[dict]:
    """Table entries for the meetings: one each, effort = hours / 8 rounded up to 0.1."""
    n, title, wp = task
    return [normalise_activity({"date": m["start"].date().isoformat(), "user": user, "entry_type": "Activity",
                                "task_no": n, "task_title": title, "task_wp": wp,
                                "effort": meeting_effort(m), "description": clean_meeting_subject(m["subject"])})
            for m in meetings]


def import_activity_table(path: str | Path) -> tuple[list, list[str]]:
    """Returns (valid entries, descriptions of rejected rows)."""
    path = Path(path)
    if path.suffix.lower() == ".json":
        return _validate_imported(normalise_data(json.loads(path.read_text(encoding="utf-8"))))
    rows: list = []
    # UTF-8 (own exports) or Windows ANSI (a CSV re-saved by Excel)
    with io.StringIO(read_config_text(path), newline="") as f:
        # decide on the header line only: descriptions are full of commas
        header = f.readline(); f.seek(0)
        delimiter = ";" if header.count(";") >= header.count(",") else ","
        reader = csv.DictReader(f, delimiter=delimiter)
        for row in reader:
            if not row:
                continue
            item = {
                "date":        row.get("date", ""),
                "user":        row.get("user", ""),
                "entry_type":  row.get("entry_type", row.get("type", "Activity")),
                "task_no":     row.get("task_no", 0) or 0,
                "task_title":  row.get("task_title", ""),
                "task_wp":     (row.get("task_wp") or "").strip(),
                "effort":      row.get("effort", 0) or 0,
                "description": row.get("description", row.get("desc", "")),
            }
            try:
                item["task_no"] = int(float(str(item["task_no"]).replace(",", ".")))
            except Exception:
                item["task_no"] = 0
            try:
                item["effort"] = float(str(item["effort"]).replace(",", "."))
            except Exception:
                item["effort"] = 0
            rows.append(item)
    return _validate_imported(normalise_data(rows))


def _validate_imported(rows: list) -> tuple[list, list[str]]:
    """Reject rows the rest of the tool cannot handle (they would crash
    totals or be dropped silently at the next week change)."""
    valid, rejected = [], []
    for i, a in enumerate(rows, 1):
        problems = []
        try:
            safe_date(str(a.get("date", "")))
        except ValueError:
            problems.append(f"date {a.get('date', '')!r}")
        try:
            if not valid_effort(float(a.get("effort", 0))):
                problems.append("effort must be a number > 0 and <= 100")
        except (TypeError, ValueError):
            problems.append(f"effort {a.get('effort')!r}")
        if not str(a.get("user", "")).strip():
            problems.append("no user")
        if problems:
            rejected.append(f"row {i}: " + ", ".join(problems))
        else:
            valid.append(a)
    return valid, rejected

# ---------------------------------------------------------------------------
# Date picker popup
# ---------------------------------------------------------------------------

class DatePicker(tk.Toplevel):
    """Minimal calendar popup — returns selected date via callback."""

    def __init__(self, parent, initial: date, callback):
        super().__init__(parent)
        self.overrideredirect(True)
        self.attributes("-topmost", True)
        self._cb = callback
        self._year  = initial.year
        self._month = initial.month
        self._sel   = initial
        self.configure(bg=BG_PANEL)
        self._build()
        # Position near parent
        self.update_idletasks()
        px = parent.winfo_rootx()
        py = parent.winfo_rooty() + parent.winfo_height() + 2
        self.geometry(f"+{px}+{py}")
        self.bind("<FocusOut>", lambda e: self.destroy())
        self.focus_set()

    def _build(self):
        # Nav bar
        nav = tk.Frame(self, bg=BG_HEADER)
        nav.pack(fill="x")
        tk.Button(nav, text="◀", font=("Segoe UI", 9), bg=BG_HEADER, fg=ACCENT,
                  relief="flat", bd=0, cursor="hand2",
                  command=self._prev).pack(side="left", padx=6, pady=4)
        self._title = tk.Label(nav, text="", font=("Segoe UI", 9, "bold"),
                               bg=BG_HEADER, fg="#ffffff")
        self._title.pack(side="left", expand=True)
        tk.Button(nav, text="▶", font=("Segoe UI", 9), bg=BG_HEADER, fg=ACCENT,
                  relief="flat", bd=0, cursor="hand2",
                  command=self._next).pack(side="right", padx=6, pady=4)
        tk.Frame(self, bg=ACCENT, height=2).pack(fill="x")

        # Day-of-week headers (col 0 = CW label, cols 1-7 = days)
        hdr = tk.Frame(self, bg=BG_PANEL)
        hdr.pack(fill="x", padx=4, pady=(4, 0))
        tk.Label(hdr, text="CW", width=3, font=("Segoe UI", 7, "bold"),
                 bg=BG_PANEL, fg=FG_DIM).grid(row=0, column=0)
        for i, d in enumerate(["Mo","Tu","We","Th","Fr","Sa","Su"]):
            fg = ACCENT if i >= 5 else FG_DIM
            tk.Label(hdr, text=d, width=3, font=("Segoe UI", 8, "bold"),
                     bg=BG_PANEL, fg=fg).grid(row=0, column=i+1)

        self._grid = tk.Frame(self, bg=BG_PANEL)
        self._grid.pack(padx=4, pady=(2, 4))
        self._render()

    def _render(self):
        for w in self._grid.winfo_children():
            w.destroy()
        import calendar
        self._title.config(text=date(self._year, self._month, 1).strftime("%B %Y"))
        cal = calendar.monthcalendar(self._year, self._month)
        for r, week in enumerate(cal):
            # CW label — use Monday (first non-zero day) to determine CW
            first_day = next((day for day in week if day != 0), None)
            if first_day:
                week_date = date(self._year, self._month, first_day)
                iso_w     = week_date.isocalendar()
                cw_label  = tk.Label(self._grid, text=f"{iso_w.week}",
                                     width=3, font=("Segoe UI", 7),
                                     bg=BG_PANEL, fg=FG_DIM)
                cw_label.grid(row=r, column=0, padx=(0, 2), pady=1)
            else:
                tk.Label(self._grid, text="", width=3, bg=BG_PANEL).grid(row=r, column=0)

            for c, day in enumerate(week):
                if day == 0:
                    tk.Label(self._grid, text="", width=3, bg=BG_PANEL).grid(row=r, column=c+1)
                    continue
                d = date(self._year, self._month, day)
                is_sel     = (d == self._sel)
                is_today   = (d == date.today())
                is_weekend = (c >= 5)
                is_holiday = d in _holidays
                holiday_name = _holidays.get(d, "")

                if is_sel:
                    bg, fg = ACCENT, "#ffffff"
                elif is_holiday:
                    bg, fg = ROW_HOLIDAY, "#8b6914"
                elif is_today:
                    bg, fg = ROW_ODD, ACCENT
                elif is_weekend:
                    bg, fg = BG_PANEL, FG_DIM
                else:
                    bg, fg = BG_PANEL, FG_MAIN

                btn = tk.Label(self._grid, text=str(day), width=3,
                               font=("Segoe UI", 9, "bold" if is_sel or is_today or is_holiday else "normal"),
                               bg=bg, fg=fg, cursor="hand2", relief="flat")
                btn.grid(row=r, column=c+1, padx=1, pady=1)
                btn.bind("<Button-1>", lambda e, dd=d: self._pick(dd))
                btn.bind("<Enter>",    lambda e, b=btn, s=is_sel: b.config(
                    bg=ACCENT_DARK if not s else ACCENT))
                btn.bind("<Leave>",    lambda e, b=btn, ob=bg: b.config(bg=ob))
                if is_holiday and holiday_name:
                    add_tooltip(btn, f"🏖  {holiday_name}")

    def _prev(self):
        if self._month == 1: self._year -= 1; self._month = 12
        else: self._month -= 1
        self._render()

    def _next(self):
        if self._month == 12: self._year += 1; self._month = 1
        else: self._month += 1
        self._render()

    def _pick(self, d: date):
        self._sel = d
        self._cb(d)
        self.destroy()


# ---------------------------------------------------------------------------
# Tooltip helper
# ---------------------------------------------------------------------------

class _Tooltip:
    def __init__(self, widget, text: str):
        self._widget = widget; self._text = text; self._tip = None
        widget.bind("<Enter>", self._show)
        widget.bind("<Leave>", self._hide)

    def _show(self, _=None):
        if self._tip:
            return
        x = self._widget.winfo_rootx() + 20
        y = self._widget.winfo_rooty() + self._widget.winfo_height() + 4
        self._tip = tk.Toplevel(self._widget)
        self._tip.wm_overrideredirect(True)
        self._tip.wm_geometry(f"+{x}+{y}")
        tk.Label(
            self._tip, text=self._text,
            background="#fffde7", relief="solid", borderwidth=1,
            font=("Segoe UI", 8), wraplength=260, justify="left",
        ).pack()

    def _hide(self, _=None):
        if self._tip:
            self._tip.destroy(); self._tip = None

def add_tooltip(widget, text: str) -> None:
    _Tooltip(widget, text)

# ---------------------------------------------------------------------------
# Splash screen
# ---------------------------------------------------------------------------

class SplashScreen:
    def __init__(self, root: tk.Tk):
        self._win = tk.Toplevel(root)
        self._win.overrideredirect(True)
        self._win.attributes("-topmost", True)
        w, h = 480, 260
        sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
        self._win.geometry(f"{w}x{h}+{(sw-w)//2}+{(sh-h)//2}")
        self._win.configure(bg=SPLASH_BG)

        # Top accent line
        tk.Frame(self._win, bg=ACCENT, height=3).pack(fill="x")

        # Logo area
        logo = _load_image(LOGO_SPLASH_FILE, master=self._win)
        if logo is not None:
            lbl = tk.Label(self._win, image=logo, bg=SPLASH_BG, bd=0)
            lbl.image = logo
            lbl.pack(pady=(22, 6))
        logo_frame = tk.Frame(self._win, bg=SPLASH_BG)
        logo_frame.pack(pady=(0 if logo is not None else 24, 0))
        if logo is None:
            tk.Label(logo_frame, text="◈", font=("Segoe UI", 22),
                     bg=SPLASH_BG, fg=ACCENT).pack(side="left", padx=(0, 10))
        tk.Label(logo_frame, text=APP_TITLE,
                 font=("Segoe UI Semibold", 16, "bold"),
                 bg=SPLASH_BG, fg=SPLASH_FG).pack(side="left")

        tk.Label(self._win, text="EPS-Sterna · EPS-Aeolus · EUMETSAT",
                 font=("Segoe UI", 8), bg=SPLASH_BG, fg=SPLASH_DIM).pack(pady=(4, 0))

        # Divider
        tk.Frame(self._win, bg=BORDER if not DARK else "#30363d", height=1).pack(
            fill="x", padx=40, pady=(16, 12))

        self._sv = tk.StringVar(value="Starting up…")
        tk.Label(self._win, textvariable=self._sv,
                 font=("Segoe UI", 9), bg=SPLASH_BG, fg=SPLASH_DIM).pack()

        pb = ttk.Progressbar(self._win, mode="indeterminate", length=400, style="TProgressbar")
        pb.pack(pady=(10, 0), padx=40)
        pb.start(10)
        self._pb = pb

        # Bottom accent line
        tk.Frame(self._win, bg=ACCENT, height=3).pack(fill="x", side="bottom")
        self._win.update()

    def set_status(self, msg: str) -> None:
        if getattr(self, "_closed", False):
            return
        self._sv.set(msg); self._win.update_idletasks()

    def close(self) -> None:
        # Safe to call twice: startup closes the splash early when the lock
        # dialog is shown, then again at the end (crashed after Force Unlock)
        if getattr(self, "_closed", False):
            return
        self._closed = True
        self._pb.stop(); self._win.destroy()

# ---------------------------------------------------------------------------
# Lock error dialog
# ---------------------------------------------------------------------------

def show_lock_error(root: tk.Tk, owner: str) -> None:
    dialog = tk.Toplevel(root)
    dialog.title("Application already in use")
    dialog.resizable(False, False)
    dialog.attributes("-topmost", True)
    w, h = 520, 290
    sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
    dialog.geometry(f"{w}x{h}+{(sw-w)//2}+{(sh-h)//2}")
    tk.Label(dialog, text="⚠", font=("Segoe UI", 28), fg="#e65100").pack(pady=(18, 0))
    tk.Label(dialog, text="Activity Report Tool is currently in use by:",
             font=("Segoe UI", 9)).pack()
    tk.Label(dialog, text=owner, font=("Segoe UI", 9, "bold"), fg="#c62828",
             wraplength=460, justify="center").pack(pady=(2, 8))
    tk.Label(
        dialog,
        text="Please wait until they close the application.\n"
             "If you are sure nobody else is using it, click Force Unlock.",
        font=("Segoe UI", 9), justify="center", wraplength=440,
    ).pack()
    result = {"force": False}
    bf = tk.Frame(dialog); bf.pack(pady=(16, 0))
    ttk.Button(bf, text="Exit",            command=lambda: (result.update(force=False), dialog.destroy()), width=14).grid(row=0, column=0, padx=8)
    ttk.Button(bf, text="🔓  Force Unlock", command=lambda: (result.update(force=True),  dialog.destroy()), style="Danger.TButton", width=18).grid(row=0, column=1, padx=8)
    dialog.protocol("WM_DELETE_WINDOW", lambda: (result.update(force=False), dialog.destroy()))
    dialog.grab_set()
    root.wait_window(dialog)
    if result["force"]:
        release_lock(force=True)
        if not acquire_lock():
            messagebox.showerror("Lock error", "Could not acquire lock even after force unlock. Exiting.")
            root.destroy(); sys.exit(1)
    else:
        root.destroy(); sys.exit(0)

# ---------------------------------------------------------------------------
# Shared Toplevel helper
# ---------------------------------------------------------------------------

class _FittedToplevel(tk.Toplevel):
    """Toplevel that centres itself within the usable screen area."""

    def _fit_window(self, want_w: int, want_h: int) -> None:
        self.update_idletasks()
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        # Leave room for the taskbar (subtract 80 px as a safe margin)
        avail_h = sh - 80
        w = min(want_w, sw - 40)
        h = min(want_h, avail_h)
        x = (sw - w) // 2
        y = max(0, (avail_h - h) // 2)
        self.geometry(f"{w}x{h}+{x}+{y}")


# ---------------------------------------------------------------------------
# Next-week plan editor window
# ---------------------------------------------------------------------------

class NextWeekEditor(_FittedToplevel):
    DEFAULT_GROUPS = ["EPS-Sterna", "EPS-Aeolus", "Common"]

    def __init__(self, parent, tasks: list[tuple], target: tuple[int, int], can_write=None):
        super().__init__(parent)
        self.title("Next Week — Planned Activities")
        self._can_write = can_write or (lambda: True)
        self.resizable(True, True)
        self._fit_window(780, 560)
        self.tasks   = tasks
        self._target = target   # (year, CW) being planned
        self._plan   = load_next_week_plan(target)
        # Same grouping as the weekly summary: by WP when tasks.txt has WPs
        wps = sorted({wp for _, _, wp in tasks if wp},
                     key=lambda w: (0 if w.upper().startswith("WP") else 1, w))
        groups = wps or configured_groups() or self.DEFAULT_GROUPS
        if wps:   # sections of older plans (by project) go into the WP tabs
            self._plan = regroup_plan(self._plan, wps, mark=True)
        self.PROJECTS = groups + [k for k in self._plan if k not in groups]
        self._texts: dict[str, tk.Text] = {}
        self._build()
        self.grab_set()

    def _build(self):
        # Header
        tk.Label(
            self, text="Plan activities for next week",
            font=("Segoe UI", 11, "bold"), fg=FG_MAIN, bg=BG_ROOT,
        ).pack(pady=(14, 2))

        y, cw    = self._target
        next_mon = iso_week_monday(y, cw)
        next_fri = next_mon + timedelta(days=4)
        tk.Label(
            self,
            text=f"CW{cw:02d} / {y}  —  {next_mon.strftime('%d %b')} → {next_fri.strftime('%d %b %Y')}",
            font=("Segoe UI", 9), fg=FG_DIM, bg=BG_ROOT,
        ).pack()

        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=14, pady=10)

        for project in self.PROJECTS:
            frame = ttk.Frame(nb)
            nb.add(frame, text=project)

            tk.Label(frame, text="One bullet per line. Lines starting with # are ignored.",
                     font=("Segoe UI", 8), fg=FG_DIM).pack(anchor="w", padx=6, pady=(6, 2))

            txt = scrolledtext.ScrolledText(frame, font=("Segoe UI", 10), wrap="word", height=14)
            txt.pack(fill="both", expand=True, padx=6, pady=(0, 6))

            existing = self._plan.get(project, [])
            txt.insert("1.0", "\n".join(existing))
            self._texts[project] = txt

        # Quick-add from task list
        qa_frame = ttk.LabelFrame(self, text="Quick-add from task list")
        qa_frame.pack(fill="x", padx=14, pady=(0, 6))

        self._qa_project = tk.StringVar(value=self.PROJECTS[0])
        self._qa_task    = tk.StringVar()
        self._qa_desc    = tk.StringVar()

        ttk.Label(qa_frame, text="WP" if any(wp for _, _, wp in self.tasks) else "Project").grid(
            row=0, column=0, padx=6, pady=4)
        ttk.Combobox(qa_frame, textvariable=self._qa_project, values=self.PROJECTS,
                     width=14, state="readonly").grid(row=0, column=1, padx=4, pady=4)

        ttk.Label(qa_frame, text="Task").grid(row=0, column=2, padx=6)
        self._qa_titles = {f"{(wp+' - ') if wp else ''}{n} - {t}": (t, wp) for n, t, wp in self.tasks}
        task_vals = list(self._qa_titles)
        ttk.Combobox(qa_frame, textvariable=self._qa_task, values=task_vals,
                     width=40, state="readonly").grid(row=0, column=3, padx=4)

        ttk.Label(qa_frame, text="Description").grid(row=1, column=0, padx=6)
        ttk.Entry(qa_frame, textvariable=self._qa_desc, width=60).grid(
            row=1, column=1, columnspan=3, sticky="we", padx=4, pady=4)

        ttk.Button(qa_frame, text="➕  Add bullet", command=self._quick_add).grid(
            row=1, column=4, padx=8)

        # Buttons
        btn_frame = ttk.Frame(self)
        btn_frame.pack(pady=(4, 12))
        ttk.Button(btn_frame, text="💾  Save plan",   command=self._save,  width=16).grid(row=0, column=0, padx=8)
        ttk.Button(btn_frame, text="🗑  Clear all",   command=self._clear, width=14).grid(row=0, column=1, padx=8)
        ttk.Button(btn_frame, text="✖  Close",        command=self.destroy, width=12).grid(row=0, column=2, padx=8)

    def _quick_add(self):
        desc    = self._qa_desc.get().strip()
        project = self._qa_project.get()
        title, task_wp = self._qa_titles.get(self._qa_task.get(), ("", ""))
        if not desc:
            desc = title   # task chosen without a description: its title
            if task_wp in self._texts:
                project = task_wp
        if not desc:
            return
        txt = self._texts.get(project)
        if txt:
            current = txt.get("1.0", "end").strip()
            bullet  = _clean_bullet(desc)
            txt.delete("1.0", "end")
            txt.insert("1.0", (current + "\n" + bullet).strip())
        self._qa_desc.set("")

    def _collect(self) -> dict[str, list[str]]:
        plan = {}
        for project, txt in self._texts.items():
            lines = [
                _clean_bullet(l.strip())
                for l in txt.get("1.0", "end").splitlines()
                if l.strip() and not l.strip().startswith("#")
            ]
            if lines:
                plan[project] = lines
        return plan

    def _save(self):
        if read_only or not self._can_write():
            messagebox.showwarning("Read-only", READ_ONLY_MSG, parent=self)
            return
        plan = self._collect()
        try:
            save_next_week_plan(plan, self._target)
        except Exception as exc:
            log.warning("save_next_week_plan failed: %s", exc)
            messagebox.showerror("Save error", f"The plan could not be saved:\n{exc}", parent=self)
            return
        messagebox.showinfo("Saved", f"Plan for CW{self._target[1]:02d}/{self._target[0]} saved.",
                            parent=self)

    def _clear(self):
        if messagebox.askyesno("Clear", "Clear all planned activities?", parent=self):
            for txt in self._texts.values():
                txt.delete("1.0", "end")

# ---------------------------------------------------------------------------
# Monthly report parameters dialog
# ---------------------------------------------------------------------------

class MeetingImportDialog(_FittedToplevel):
    """File → Import meetings from Outlook…: the meetings of a week, from the
    classic Outlook of this PC or from a calendar exported as CSV. Ticked rows
    become entries of the meeting task, effort = hours / 8 rounded up to 0.1 PD."""

    def __init__(self, parent, week: tuple[int, int], tasks: list[tuple], user: str,
                 existing, on_add):
        super().__init__(parent)
        self.title("Import meetings from Outlook")
        self.configure(bg=BG_PANEL)
        self._week = week
        self._tasks = tasks
        self._user = user
        self._existing = existing          # (year, cw) -> Counter of loaded_key already there
        self._on_add = on_add
        self._meetings: list[dict] = []
        self._checked: list[bool] = []
        self._settings = load_meeting_settings()
        self._task_labels = {f"{(wp + ' - ') if wp else ''}{n} - {t}": (n, t, wp) for n, t, wp in tasks}

        top = ttk.Frame(self, padding=(12, 10, 12, 4))
        top.pack(fill="x")
        nav = ttk.Frame(top)
        nav.pack(fill="x")
        ttk.Button(nav, text="◀", width=3, command=lambda: self._step(-1)).pack(side="left")
        self._week_var = tk.StringVar()
        ttk.Label(nav, textvariable=self._week_var, font=("Segoe UI", 10, "bold")).pack(side="left", padx=8)
        ttk.Button(nav, text="▶", width=3, command=lambda: self._step(+1)).pack(side="left")

        self._source = tk.StringVar(value="outlook" if outlook_available() and
                                    self._settings.get("source", "outlook") == "outlook" else "csv")
        src = ttk.Frame(top)
        src.pack(fill="x", pady=(8, 0))
        ttk.Label(src, text="From").pack(side="left", padx=(0, 6))
        rb = ttk.Radiobutton(src, text="Outlook on this PC", value="outlook", variable=self._source,
                             command=self._reload)
        rb.pack(side="left")
        if not outlook_available():
            rb.state(["disabled"])
            # the reason in plain sight (a tooltip does not show on a disabled option)
            ttk.Label(top, text=f"Outlook link not available: {outlook_problem}", foreground="#e07b00",
                      wraplength=900, justify="left").pack(fill="x", pady=(4, 0))
        ttk.Radiobutton(src, text="CSV exported from Outlook:", value="csv", variable=self._source,
                        command=self._reload).pack(side="left", padx=(14, 4))
        self._csv_var = tk.StringVar(value=self._settings.get("csv", ""))
        ttk.Entry(src, textvariable=self._csv_var, width=40).pack(side="left", fill="x", expand=True)
        ttk.Button(src, text="…", width=3, command=self._choose_csv).pack(side="left", padx=(4, 0))

        opts = ttk.Frame(top)
        opts.pack(fill="x", pady=(8, 0))
        opts.columnconfigure(1, weight=1)
        ttk.Label(opts, text="Task").grid(row=0, column=0, sticky="w", padx=(0, 6))
        default = meeting_task(tasks, user, self._settings.get("task_by_user", {}))
        self._task_var = tk.StringVar(value=next((k for k, v in self._task_labels.items() if v == default), ""))
        task_cb = ttk.Combobox(opts, textvariable=self._task_var, values=list(self._task_labels),
                               state="readonly")
        task_cb.grid(row=0, column=1, sticky="we")
        task_cb.bind("<<ComboboxSelected>>", lambda e: self._fill())
        ttk.Label(opts, text="Untick subjects with").grid(row=1, column=0, sticky="w", padx=(0, 6), pady=(4, 0))
        self._exclude_var = tk.StringVar(value=self._settings.get("exclude", DEFAULT_MEETING_EXCLUDE))
        ex = ttk.Entry(opts, textvariable=self._exclude_var)
        ex.grid(row=1, column=1, sticky="we", pady=(4, 0))
        ex.bind("<Return>", lambda e: self._apply_exclude())
        ttk.Button(opts, text="Apply", command=self._apply_exclude).grid(row=1, column=2, padx=(6, 0), pady=(4, 0))

        box = ttk.Frame(self, padding=(12, 6, 12, 0))
        box.pack(fill="both", expand=True)
        cols = (("use", "", 30), ("date", "Date", 90), ("time", "Time", 95), ("hours", "Hours", 55),
                ("pd", "PD", 60), ("status", "Status", 110), ("subject", "Subject (description)", 420))
        self._tree = ttk.Treeview(box, columns=[c[0] for c in cols], show="headings", height=14)
        for key, head, width in cols:
            self._tree.heading(key, text=head)
            self._tree.column(key, width=width, anchor="w" if key in ("subject", "status") else "center",
                              stretch=key == "subject")
        self._tree.tag_configure("off", foreground=FG_DIM)
        scroll = ttk.Scrollbar(box, orient=tk.VERTICAL, command=self._tree.yview)
        self._tree.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        self._tree.pack(fill="both", expand=True)
        self._tree.bind("<ButtonRelease-1>", self._toggle)
        self._tree.bind("<space>", self._toggle)

        bottom = ttk.Frame(self, padding=(12, 8, 12, 12))
        bottom.pack(fill="x")
        self._info_var = tk.StringVar()
        ttk.Label(bottom, textvariable=self._info_var).pack(side="left")
        ttk.Button(bottom, text="Cancel", command=self.destroy).pack(side="right")
        self._btn_add = ttk.Button(bottom, text="Add to table", style="Accent.TButton", command=self._add)
        self._btn_add.pack(side="right", padx=(0, 8))
        ttk.Button(bottom, text="None", command=lambda: self._set_all(False)).pack(side="right", padx=(0, 16))
        ttk.Button(bottom, text="All", command=lambda: self._set_all(True)).pack(side="right", padx=(0, 4))

        self._fit_window(980, 600)
        self.grab_set()
        self.after(50, self._reload)

    # -- data ----------------------------------------------------------------
    def _range(self):
        mon = iso_week_monday(*self._week)
        return datetime.combine(mon, datetime.min.time()), datetime.combine(mon + timedelta(days=7),
                                                                            datetime.min.time())

    def _step(self, delta):
        y, cw = self._week
        mon = iso_week_monday(y, cw) + timedelta(weeks=delta)
        self._week = iso_year_week_for_date(mon)
        self._reload()

    def _choose_csv(self):
        path = filedialog.askopenfilename(parent=self, title="Calendar exported from Outlook (CSV)",
                                          filetypes=[("CSV", "*.csv"), ("All files", "*.*")])
        if path:
            self._csv_var.set(path)
            self._source.set("csv")
            self._reload()

    def _reload(self):
        y, cw = self._week
        mon = iso_week_monday(y, cw)
        self._week_var.set(f"CW{cw:02d}/{y}   {mon:%d %b} → {mon + timedelta(days=6):%d %b %Y}")
        start, end = self._range()
        self._meetings = []
        try:
            if self._source.get() == "outlook":
                self.config(cursor="watch"); self.update()
                self._meetings = read_outlook_meetings(start, end)
            elif self._csv_var.get().strip():
                self._meetings = read_outlook_csv(self._csv_var.get().strip(), start, end)
        except Exception as exc:
            log.error("meeting import: %s", exc)
            messagebox.showerror("Meetings", meeting_error_text(exc, self._source.get()), parent=self)
        finally:
            self.config(cursor="")
        self._apply_exclude(fill=True)

    def _task(self):
        return self._task_labels.get(self._task_var.get())

    def _already(self):
        """Meetings already in the table or the archive (same entry): not ticked."""
        task = self._task()
        if not task:
            return [False] * len(self._meetings)
        left = Counter(self._existing(self._week))
        out = []
        for e in meeting_entries(self._meetings, self._user, task):
            k = loaded_key(e)
            out.append(left[k] > 0)
            if left[k] > 0:
                left[k] -= 1
        return out

    def _apply_exclude(self, fill=True):
        words = parse_exclude_words(self._exclude_var.get())
        already = self._already()
        self._checked = [meeting_preselected(m, words) and not a for m, a in zip(self._meetings, already)]
        self._fill(already)

    def _fill(self, already=None):
        already = already if already is not None else self._already()
        self._tree.delete(*self._tree.get_children())
        for k, (m, on) in enumerate(zip(self._meetings, self._checked)):
            status = "already in" if already[k] else ("cancelled" if m.get("cancelled") else
                     "all day" if m["all_day"] else BUSY_STATES.get(m["busy"], str(m["busy"])))
            self._tree.insert("", "end", iid=str(k), tags=() if on else ("off",), values=(
                "☑" if on else "☐", m["start"].strftime("%a %d/%m"),
                "" if m["all_day"] else f"{m['start']:%H:%M}–{m['end']:%H:%M}",
                f"{meeting_hours(m):g}", format_effort(meeting_effort(m)), status,
                clean_meeting_subject(m["subject"])))
        n = sum(self._checked)
        pd = sum(meeting_effort(m) for m, on in zip(self._meetings, self._checked) if on)
        source = "Outlook" if self._source.get() == "outlook" else "CSV"
        self._info_var.set(f"{len(self._meetings)} meetings in {source}  ·  {n} ticked  ·  "
                           f"{format_effort(pd)} PD (hours / 8, each rounded up to 0.1 PD)")
        self._btn_add.state(["!disabled"] if n and self._task() else ["disabled"])

    def _toggle(self, event=None):
        iid = self._tree.focus() if event is None or event.type != tk.EventType.ButtonRelease \
            else self._tree.identify_row(event.y)
        if not iid:
            return
        self._checked[int(iid)] = not self._checked[int(iid)]
        self._fill()
        self._tree.focus(iid); self._tree.selection_set(iid)

    def _set_all(self, value: bool):
        self._checked = [value] * len(self._meetings)
        self._fill()

    def _add(self):
        chosen = [m for m, on in zip(self._meetings, self._checked) if on]
        task = self._task()
        if not chosen or not task:
            return
        by_user = dict(self._settings.get("task_by_user", {}))
        by_user[self._user] = [task[0], task[2]]   # proposed again next time for this user
        save_meeting_settings({"source": self._source.get(), "csv": self._csv_var.get().strip(),
                               "exclude": self._exclude_var.get(), "task_by_user": by_user})
        self._on_add(meeting_entries(chosen, self._user, task))
        self.destroy()


class ReportParamsDialog(_FittedToplevel):
    """Edit config/report_params.txt: cover-page values of the monthly report."""

    def __init__(self, parent, template_path, can_write=None):
        super().__init__(parent)
        self.title("Monthly report parameters")
        self._can_write = can_write or (lambda: True)
        self.resizable(True, False)
        saved = load_report_params()
        in_template = template_report_params(template_path) if template_path else {}
        self._vars: dict[str, tk.StringVar] = {}
        self.configure(bg=BG_PANEL)

        ttk.Label(self, text="Values written on the cover page of the monthly Word report",
                  font=("Segoe UI", 10, "bold")).pack(pady=(14, 2), padx=14)
        ttk.Label(self, text="Leave a field empty to keep the text of the template.\n"
                             "Saved for everybody in config/report_params.txt.",
                  font=("Segoe UI", 8), foreground=FG_DIM, justify="center").pack(padx=14)

        form = ttk.Frame(self)
        form.pack(fill="x", padx=14, pady=10)
        form.columnconfigure(1, weight=1)
        for i, (name, _, _) in enumerate(REPORT_PARAMS):
            ttk.Label(form, text=name).grid(row=2 * i, column=0, sticky="w", padx=(0, 8), pady=(6, 0))
            var = tk.StringVar(value=saved.get(name, ""))
            ttk.Entry(form, textvariable=var, width=44).grid(row=2 * i, column=1, sticky="we", pady=(6, 0))
            self._vars[name] = var
            ttk.Label(form, text=f"Template: {in_template.get(name) or '(empty)'}",
                      font=("Segoe UI", 8), foreground=FG_DIM).grid(row=2 * i + 1, column=1, sticky="w")

        btns = ttk.Frame(self)
        btns.pack(pady=(4, 12))
        ttk.Button(btns, text="💾  Save", command=self._save,
                   style="Accent.TButton", width=12).grid(row=0, column=0, padx=8)
        ttk.Button(btns, text="✖  Cancel", command=self.destroy, width=12).grid(row=0, column=1, padx=8)
        self.update_idletasks()
        self._fit_window(max(560, self.winfo_reqwidth()), self.winfo_reqheight())
        self.grab_set()

    def _save(self):
        if read_only or not self._can_write():
            messagebox.showwarning("Read-only", READ_ONLY_MSG, parent=self)
            return
        try:
            save_report_params({n: v.get().strip() for n, v in self._vars.items()})
        except Exception as exc:
            log.warning("save_report_params failed: %s", exc)
            messagebox.showerror("Save error", f"The parameters could not be saved:\n{exc}", parent=self)
            return
        self.destroy()

# ---------------------------------------------------------------------------
# Monthly statistics window
# ---------------------------------------------------------------------------

class StatsWindow(_FittedToplevel):
    def __init__(self, parent, data: list, year: int, month: int, on_trend=None):
        super().__init__(parent)
        self.title(f"Statistics — {full_month_label(date(year, month, 1))}")
        self.resizable(True, True)
        self._fit_window(740, 540)
        self._build(data, year, month)
        if on_trend:
            ttk.Button(self, text="📈  Task trend over months…", command=on_trend).pack(pady=(0, 8))

    def _build(self, data, year, month):
        month_start = date(year, month, 1)
        month_end   = last_day_of_month(year, month)

        def _valid_activity(a):
            if a.get("entry_type") != "Activity":
                return False
            try:
                if not (month_start <= safe_date(a["date"]) <= month_end):
                    return False
            except Exception:
                return False
            return int(a.get("task_no", 0) or 0) > 0

        filtered = [a for a in normalise_data(data) if _valid_activity(a)]

        def _in_month(a):
            try:
                return month_start <= safe_date(a.get("date", "")) <= month_end
            except ValueError:
                return False

        leave_entries = [
            a for a in normalise_data(data)
            if a.get("entry_type") in ("Holiday", "Sick Leave") and _in_month(a)
        ]

        # ── Working days summary panel ────────────────────────────────────────
        # ── Working days calculation ─────────────────────────────────────────
        total_days     = (month_end - month_start).days + 1
        weekend_days   = sum(1 for i in range(total_days)
                             if (month_start + timedelta(days=i)).weekday() >= 5)
        month_holidays = {d for d in _holidays
                          if month_start <= d <= month_end
                          and d.weekday() < 5}
        working_days   = total_days - weekend_days - len(month_holidays)

        # Number of active users in this month — including users who were
        # only on leave, otherwise their leave lowers "expected" below zero
        active_users = sorted({a.get("user", "") for a in filtered + leave_entries if a.get("user")})
        n_users      = max(len(active_users), 1)

        # Total capacity = working_days × n_users
        capacity     = working_days * n_users

        # Leave days (per user, summed across all users). Leave logged on a
        # weekend or public holiday is not taken from the capacity, which
        # already excludes those days.
        def _working_day(a):
            try:
                d = safe_date(a.get("date", ""))
            except ValueError:
                return False
            return d.weekday() < 5 and d not in month_holidays
        leave_effort = sum(float(a.get("effort", 0) or 0) for a in leave_entries if _working_day(a))

        # Expected effort = capacity - leave
        expected     = capacity - leave_effort

        # Actual effort logged (Activity entries only)
        total_effort = sum(float(a.get("effort", 0) or 0) for a in filtered)

        # Delta: positive = more than expected, negative = less
        delta        = total_effort - expected
        delta_str    = f"+{delta:g}" if delta > 0 else f"{delta:g}"
        delta_color  = "#2e7d32" if abs(delta) < 0.5 else "#c62828"
        delta_tip    = ("✓ Effort matches capacity" if abs(delta) < 0.5
                        else f"{'Excess' if delta > 0 else 'Missing'} {abs(delta):g} PD — check entries")

        # ── Summary panel ─────────────────────────────────────────────────────
        panel = tk.Frame(self, bg=BG_PANEL, relief="flat", bd=0)
        panel.pack(fill="x", padx=12, pady=(10, 0))

        def _cell(parent, label, value, value_color=FG_MAIN, col=0, tip=""):
            f = tk.Frame(parent, bg=BG_PANEL)
            f.grid(row=0, column=col, padx=(0, 20), sticky="w")
            tk.Label(f, text=label, font=("Segoe UI", 8),
                     bg=BG_PANEL, fg=FG_DIM).pack(anchor="w")
            lbl = tk.Label(f, text=value, font=("Segoe UI Semibold", 13, "bold"),
                           bg=BG_PANEL, fg=value_color)
            lbl.pack(anchor="w")
            if tip:
                add_tooltip(lbl, tip)

        _cell(panel, "Working days",
              f"{working_days}",
              tip=f"{total_days} days − {weekend_days} weekends − {len(month_holidays)} holidays",
              col=0)
        _cell(panel, f"Users ({n_users})",
              f"× {n_users}",
              tip=", ".join(active_users),
              col=1)
        _cell(panel, "Capacity (PD)",
              f"{capacity:g}",
              tip=f"{working_days} × {n_users} users",
              col=2)
        _cell(panel, "Leave (PD)",
              f"{leave_effort:g}",
              tip="Holiday + Sick Leave days logged on working days",
              col=3)
        _cell(panel, "Effort logged (PD)",
              f"{total_effort:g}",
              col=4)
        _cell(panel, "Delta",
              delta_str, delta_color,
              tip=delta_tip,
              col=5)

        # Holidays list
        if month_holidays:
            hol_names = ", ".join(
                _holidays.get(d, str(d)) for d in sorted(month_holidays)
            )
            tk.Label(panel, text=f"Holidays: {hol_names}",
                     font=("Segoe UI", 8), bg=BG_PANEL, fg=FG_DIM,
                     wraplength=600, justify="left"
                     ).grid(row=1, column=0, columnspan=6, sticky="w", pady=(4, 0))

        # Divider
        tk.Frame(self, bg=BORDER, height=1).pack(fill="x", padx=12, pady=(8, 0))

        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=10, pady=6)

        # ── By User ──────────────────────────────────────────────────────────
        f1 = ttk.Frame(nb); nb.add(f1, text="By User")
        by_user: dict[str, float] = defaultdict(float)
        for a in filtered:
            by_user[a["user"]] += float(a.get("effort", 0) or 0)
        self._make_table(f1, ["User", "Person-Days"],
                         [(u, f"{v:g}") for u, v in sorted(by_user.items())],
                         totals=("TOTAL", f"{sum(by_user.values()):g}"))

        # ── By Task ──────────────────────────────────────────────────────────
        f2 = ttk.Frame(nb); nb.add(f2, text="By Task")
        by_task: dict[tuple, float] = defaultdict(float)
        for a in filtered:
            wp    = entry_wp(a)
            key   = (wp, int(a.get("task_no", 0) or 0), a.get("task_title", ""))
            by_task[key] += float(a.get("effort", 0) or 0)
        self._make_table(
            f2, ["WP", "Task No", "Task Title", "Person-Days"],
            [(wp, str(no), title, f"{v:g}") for (wp, no, title), v in sorted(by_task.items())],
            totals=("", "", "TOTAL", f"{sum(by_task.values()):g}"),
        )

        # ── By Project ───────────────────────────────────────────────────────
        f3 = ttk.Frame(nb); nb.add(f3, text="By Project")
        by_proj: dict[str, float] = defaultdict(float)
        for a in filtered:
            by_proj[project_for_task(
                a.get("task_no", 0),
                entry_wp(a)
            )] += float(a.get("effort", 0) or 0)
        self._make_table(f3, ["Project", "Person-Days"],
                         [(p, f"{v:g}") for p, v in sorted(by_proj.items())],
                         totals=("TOTAL", f"{sum(by_proj.values()):g}"))

        # ── By WP ────────────────────────────────────────────────────────────
        f5 = ttk.Frame(nb); nb.add(f5, text="By WP")
        by_wp: dict[str, float] = defaultdict(float)
        for a in filtered:
            wp = entry_wp(a) or project_for_task(a.get("task_no", 0), "")
            by_wp[wp] += float(a.get("effort", 0) or 0)
        self._make_table(f5, ["WP", "Person-Days"],
                         [(w, f"{v:g}") for w, v in sorted(by_wp.items())],
                         totals=("TOTAL", f"{sum(by_wp.values()):g}"))

        # ── Absences (Holiday / Sick Leave) ──────────────────────────────────
        if leave_entries:
            f4 = ttk.Frame(nb); nb.add(f4, text="Absences")
            by_leave: dict[tuple, float] = defaultdict(float)
            for a in leave_entries:
                key = (a.get("user", ""), a.get("entry_type", ""))
                by_leave[key] += float(a.get("effort", 0) or 0)
            self._make_table(
                f4, ["User", "Type", "Days"],
                [(u, t, f"{v:g}") for (u, t), v in sorted(by_leave.items())],
                totals=("", "TOTAL", f"{sum(by_leave.values()):g}"),
            )

    @staticmethod
    def _make_table(parent, headers, rows, totals=None):
        tree = ttk.Treeview(parent, columns=headers, show="headings")
        for h in headers:
            tree.heading(h, text=h)
            numeric_cols = ("Person-Days", "Days", "PD")
            wide_cols    = ("User", "Task Title", "Project", "Type")
            tree.column(h,
                        width=180 if h in wide_cols else 80,
                        anchor="center" if h in numeric_cols else "w")
        for i, row in enumerate(rows):
            tree.insert("", "end", values=row, tags=("odd" if i % 2 else "even",))
        if totals:
            tree.insert("", "end", values=totals, tags=("total",))
        tree.tag_configure("odd",   background=ROW_ODD)
        tree.tag_configure("even",  background=ROW_EVEN)
        tree.tag_configure("total", background="#dbeafe", font=("Segoe UI", 9, "bold"))
        sb = ttk.Scrollbar(parent, orient="vertical", command=tree.yview)
        tree.configure(yscroll=sb.set)
        tree.pack(side="left", fill="both", expand=True, padx=(10, 0), pady=10)
        sb.pack(side="right", fill="y", pady=10)

# ---------------------------------------------------------------------------
# Task trend window — effort per task over several months
# ---------------------------------------------------------------------------

def _blend(c1: str, c2: str, t: float) -> str:
    """Colour between c1 (t=0) and c2 (t=1), both "#rrggbb"."""
    a = [int(c1[i:i + 2], 16) for i in (1, 3, 5)]
    b = [int(c2[i:i + 2], 16) for i in (1, 3, 5)]
    return "#" + "".join(f"{round(x + (y - x) * t):02x}" for x, y in zip(a, b))


class TrendWindow(_FittedToplevel):
    """Task x month table coloured by effort, and a bar chart of the selected
    task (or of all tasks) per month. `loader(start_date, end_date)` returns
    the entries of the period (archives + current table)."""
    ROW_H, MONTH_W, TOTAL_W = 22, 56, 62
    # stacked "all tasks" chart: the TOP_N largest tasks get a colour, the rest is "Other"
    TOP_N = 8
    PALETTE = ["#4e79a7", "#f28e2b", "#59a14f", "#e15759", "#76b7b2",
               "#edc948", "#b07aa1", "#9c755f"]
    OTHER = "#bab0ac"
    WP_W, NO_W, TITLE_W = 46, 38, 270

    def __init__(self, parent, loader, users: list[str], wps: list[str],
                 start: tuple[int, int], end: tuple[int, int]):
        super().__init__(parent)
        self.title("Task trend — effort per month")
        self.resizable(True, True)
        self._fit_window(1180, 680)
        self.configure(bg=BG_ROOT)
        self._loader = loader
        self._rows: list[dict] = []
        self._months: list[tuple[int, int]] = []
        self._selected: int | None = None
        self._from = tk.StringVar(value=f"{start[0]}-{start[1]:02d}")
        self._to   = tk.StringVar(value=f"{end[0]}-{end[1]:02d}")
        self._user = tk.StringVar(value="All users")
        self._wp   = tk.StringVar(value="All WPs")
        self._build(users, [w for w in wps if not is_slm_wp(w)])
        self._reload()

    def _build(self, users, wps):
        bar = ttk.Frame(self)
        bar.pack(fill="x", padx=12, pady=(10, 4))
        ttk.Label(bar, text="From").pack(side="left")
        ttk.Entry(bar, textvariable=self._from, width=9).pack(side="left", padx=(4, 10))
        ttk.Label(bar, text="To").pack(side="left")
        ttk.Entry(bar, textvariable=self._to, width=9).pack(side="left", padx=(4, 10))
        ttk.Combobox(bar, textvariable=self._user, values=["All users"] + list(users),
                     width=22, state="readonly").pack(side="left", padx=4)
        ttk.Combobox(bar, textvariable=self._wp, values=["All WPs"] + list(wps),
                     width=10, state="readonly").pack(side="left", padx=4)
        ttk.Button(bar, text="⟳  Update", command=self._reload).pack(side="left", padx=8)
        ttk.Button(bar, text="⬇  Export to Excel", command=self._export).pack(side="right")
        self._info = tk.Label(self, text="", font=("Segoe UI", 8), fg=FG_DIM, bg=BG_ROOT, anchor="w")
        self._info.pack(fill="x", padx=12)

        pane = ttk.PanedWindow(self, orient="vertical")
        pane.pack(fill="both", expand=True, padx=12, pady=(4, 10))

        top = ttk.Frame(pane)
        self._grid = tk.Canvas(top, bg=BG_PANEL, highlightthickness=0)
        ys = ttk.Scrollbar(top, orient="vertical", command=self._grid.yview)
        xs = ttk.Scrollbar(top, orient="horizontal", command=self._grid.xview)
        self._grid.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)
        self._grid.grid(row=0, column=0, sticky="nsew")
        ys.grid(row=0, column=1, sticky="ns")
        xs.grid(row=1, column=0, sticky="ew")
        top.rowconfigure(0, weight=1); top.columnconfigure(0, weight=1)
        self._grid.bind("<Button-1>", self._on_click)
        self._grid.bind("<MouseWheel>",
                        lambda e: self._grid.yview_scroll(int(-e.delta / 120), "units"))
        pane.add(top, weight=3)

        bottom = ttk.Frame(pane)
        self._chart = tk.Canvas(bottom, bg=BG_PANEL, highlightthickness=0, height=200)
        self._chart.pack(fill="both", expand=True)
        self._chart.bind("<Configure>", lambda e: self._draw_chart())
        pane.add(bottom, weight=2)

    # ── data ─────────────────────────────────────────────────────────────
    def _period(self) -> tuple[tuple[int, int], tuple[int, int]] | None:
        try:
            start = tuple(map(int, self._from.get().strip().split("-")))
            end   = tuple(map(int, self._to.get().strip().split("-")))
            for y, m in (start, end):
                if not (2000 <= y <= 2100):
                    raise ValueError
                date(y, m, 1)
        except Exception:
            messagebox.showerror("Input error", "From and To must be YYYY-MM (e.g. 2026-01).", parent=self)
            return None
        if start > end:
            start, end = end, start
        if len(month_span(start, end)) > 36:
            messagebox.showerror("Input error", "Choose a period of at most 36 months.", parent=self)
            return None
        return start, end

    def _reload(self):
        period = self._period()
        if not period:
            return
        start, end = period
        self._months = month_span(start, end)
        try:
            entries = self._loader(date(*start, 1), last_day_of_month(*end))
        except Exception as exc:
            log.error("task trend: %s", exc)
            messagebox.showerror("Task trend", str(exc), parent=self)
            return
        user = "" if self._user.get() == "All users" else self._user.get()
        wp   = "" if self._wp.get() == "All WPs" else self._wp.get()
        self._rows = task_trend(entries, self._months, user=user, wp=wp)
        self._months = trim_empty_months(self._rows, self._months)
        self._selected = None
        total = sum(r["total"] for r in self._rows)
        note = ("  ·  unreadable archives not included: " + ", ".join(skipped_archives)
                if skipped_archives else "")
        self._info.configure(text=f"{len(self._rows)} tasks, {total:g} PD (SLM excluded). "
                                  f"Click a task to see its trend below; click the header for all tasks.{note}")
        self._draw_grid()
        self._draw_chart()

    # ── table ────────────────────────────────────────────────────────────
    def _draw_grid(self):
        c = self._grid
        c.delete("all")
        R, MW, TW = self.ROW_H, self.MONTH_W, self.TOTAL_W
        x_months = self.WP_W + self.NO_W + self.TITLE_W
        width = x_months + MW * len(self._months) + TW
        peak = max([v for r in self._rows for v in r["months"].values()] or [1.0]) or 1.0
        hdr_bg, hdr_fg = "#1c2b3a", "#e6edf3"
        c.create_rectangle(0, 0, width, R, fill=hdr_bg, width=0)
        for x, text in ((4, "WP"), (self.WP_W + 4, "Task"), (self.WP_W + self.NO_W + 4, "Title")):
            c.create_text(x, R / 2, text=text, anchor="w", fill=hdr_fg, font=("Segoe UI", 9, "bold"))
        for i, (y, m) in enumerate(self._months):
            c.create_text(x_months + MW * i + MW / 2, R / 2, text=month_label(date(y, m, 1)),
                          fill=hdr_fg, font=("Segoe UI", 8, "bold"))
        c.create_text(width - TW / 2, R / 2, text="Total", fill=hdr_fg, font=("Segoe UI", 9, "bold"))

        rows = self._rows + [None]   # None: totals row
        for j, r in enumerate(rows):
            y0 = R * (j + 1)
            is_total = r is None
            bg = "#dbeafe" if is_total and not DARK else (ROW_SEL if j == self._selected
                                                           else ROW_ODD if j % 2 else ROW_EVEN)
            c.create_rectangle(0, y0, width, y0 + R, fill=bg, width=0)
            font = ("Segoe UI", 9, "bold") if is_total else ("Segoe UI", 9)
            if is_total:
                values = {ym: sum(x["months"].get(ym, 0.0) for x in self._rows) for ym in self._months}
                total = sum(values.values())
                c.create_text(self.WP_W + self.NO_W + 4, y0 + R / 2, text="TOTAL", anchor="w",
                              fill=FG_MAIN, font=font)
            else:
                values, total = r["months"], r["total"]
                c.create_text(4, y0 + R / 2, text=r["wp"] or "?", anchor="w", fill=FG_MAIN, font=font)
                c.create_text(self.WP_W + 4, y0 + R / 2, text=str(r["task_no"]), anchor="w",
                              fill=FG_MAIN, font=font)
                title = r["title"] if len(r["title"]) <= 42 else r["title"][:40] + "…"
                c.create_text(self.WP_W + self.NO_W + 4, y0 + R / 2, text=title, anchor="w",
                              fill=FG_MAIN, font=font)
            for i, ym in enumerate(self._months):
                v = values.get(ym, 0.0)
                if not v:
                    continue
                x0 = x_months + MW * i
                if not is_total:
                    t = min(v / peak, 1.0)
                    c.create_rectangle(x0 + 1, y0 + 1, x0 + MW - 1, y0 + R - 1, width=0,
                                       fill=_blend(BG_PANEL, ACCENT_DARK, 0.15 + 0.85 * t))
                    fg = "#ffffff" if t > 0.5 else FG_MAIN
                else:
                    fg = FG_MAIN
                c.create_text(x0 + MW / 2, y0 + R / 2, text=format_effort(v), fill=fg, font=font)
            c.create_text(width - TW / 2, y0 + R / 2, text=format_effort(total), fill=FG_MAIN,
                          font=("Segoe UI", 9, "bold"))
        c.configure(scrollregion=(0, 0, width, R * (len(rows) + 1)))

    def _on_click(self, event):
        j = int(self._grid.canvasy(event.y) // self.ROW_H) - 1
        self._selected = j if 0 <= j < len(self._rows) else None
        self._draw_grid()
        self._draw_chart()

    # ── chart ────────────────────────────────────────────────────────────
    def _draw_chart(self):
        c = self._chart
        c.delete("all")
        w, h = max(c.winfo_width(), 200), max(c.winfo_height(), 120)
        if not self._months:
            return
        if self._selected is not None:
            r = self._rows[self._selected]
            series = [(None, ACCENT_DARK, [r["months"].get(ym, 0.0) for ym in self._months])]
            title = f"{r['wp'] or '?'} task {r['task_no']} — {r['title']}"
        else:
            top = sorted(self._rows, key=lambda r: -r["total"])[:self.TOP_N]
            series = [(trend_label(r), self.PALETTE[i], [r["months"].get(ym, 0.0) for ym in self._months])
                      for i, r in enumerate(top)]
            rest = [r for r in self._rows if r not in top]
            if rest:
                series.append((f"Other ({len(rest)})", self.OTHER,
                               [sum(r["months"].get(ym, 0.0) for r in rest) for ym in self._months]))
            title = "All tasks"
        values = [sum(sv[i] for _, _, sv in series) for i in range(len(self._months))]
        legend_w = 120 if any(name for name, _, _ in series) else 0
        if len(title) > 110:
            title = title[:108] + "…"
        c.create_text(10, 12, text=f"{title}  (PD per month)", anchor="w", fill=FG_MAIN,
                      font=("Segoe UI", 9, "bold"))
        left, right, top, bottom = 44, 12 + legend_w, 30, 24
        for k, (name, colour, _) in enumerate(n for n in series if n[0]):
            ly = top + 16 * k
            c.create_rectangle(w - legend_w, ly, w - legend_w + 10, ly + 10, fill=colour, width=0)
            c.create_text(w - legend_w + 16, ly + 5, text=name, anchor="w", fill=FG_MAIN,
                          font=("Segoe UI", 8))
        # round gridline step (0.5, 1, 2, 5, 10 ... PD), about 4 lines
        step = next((st for st in (0.5, 1, 2, 5, 10, 20, 50, 100, 200, 500, 1000)
                     if max(values or [0]) / st <= 5), 2000)
        peak = step * max(1, math.ceil(max(values or [0]) / step))
        for k in range(int(round(peak / step)) + 1):
            v = step * k
            y = h - bottom - (h - top - bottom) * v / peak
            c.create_line(left, y, w - right, y, fill=BORDER)
            c.create_text(left - 6, y, text=format_effort(v), anchor="e", fill=FG_DIM,
                          font=("Segoe UI", 7))
        slot = (w - left - right) / len(values)
        bw = max(min(slot * 0.65, 48), 2)
        for i, v in enumerate(values):
            x = left + slot * i + slot / 2
            y = h - bottom - (h - top - bottom) * v / peak
            base = 0.0
            for _, colour, sv in series:   # stacked from the bottom
                if sv[i]:
                    y_lo = h - bottom - (h - top - bottom) * base / peak
                    base += sv[i]
                    y_hi = h - bottom - (h - top - bottom) * base / peak
                    c.create_rectangle(x - bw / 2, y_hi, x + bw / 2, y_lo, fill=colour,
                                       outline=BG_PANEL)
            if v:
                c.create_text(x, y - 7, text=format_effort(v), fill=FG_MAIN, font=("Segoe UI", 7))
            y_, m_ = self._months[i]
            c.create_text(x, h - bottom + 10, text=month_label(date(y_, m_, 1)), fill=FG_DIM,
                          font=("Segoe UI", 7))

    # ── export ───────────────────────────────────────────────────────────
    def _export(self):
        if not self._rows or not self._months:
            messagebox.showinfo("No data", "No effort in this period.", parent=self)
            return
        (y0, m0), (y1, m1) = self._months[0], self._months[-1]
        out = filedialog.asksaveasfilename(
            parent=self, defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")],
            initialfile=f"task_trend_{y0}-{m0:02d}_{y1}-{m1:02d}.xlsx")
        if not out:
            return
        title = (f"Effort per task, {month_label(date(y0, m0, 1))} – {month_label(date(y1, m1, 1))}"
                 + ("" if self._user.get() == "All users" else f" — {self._user.get()}")
                 + ("" if self._wp.get() == "All WPs" else f" — {self._wp.get()}"))
        try:
            export_trend_xlsx(self._rows, self._months, out, title)
        except PermissionError:
            messagebox.showerror("Export error", f"{Path(out).name} is open in Excel: close it and retry.",
                                 parent=self)
            return
        except Exception as exc:
            log.error("export trend: %s", exc)
            messagebox.showerror("Export error", str(exc), parent=self)
            return
        messagebox.showinfo("Exported", f"Saved:\n{out}", parent=self)

# ---------------------------------------------------------------------------
# Generating dialog — animated spinner shown during Word generation
# ---------------------------------------------------------------------------

class GeneratingDialog(tk.Toplevel):
    """Modal dialog with animated arc spinner shown while generating the Word report."""

    _STEPS   = ["Collecting data…", "Opening template…",
                "Filling user tables…", "Computing totals…",
                "Updating dates…", "Saving document…"]
    _ARC_GAP = 60        # degrees left empty in the arc
    _SPEED   = 18        # ms per animation frame

    def __init__(self, parent: tk.Tk):
        super().__init__(parent)
        self.overrideredirect(True)
        self.attributes("-topmost", True)
        self.configure(bg=BG_PANEL)

        w, h = 340, 240
        sw, sh = parent.winfo_screenwidth(), parent.winfo_screenheight()
        self.geometry(f"{w}x{h}+{(sw-w)//2}+{max(0,(sh-80-h)//2)}")

        # Top accent
        tk.Frame(self, bg=ACCENT, height=3).pack(fill="x")

        # Title
        tk.Label(self, text="Generating Word report…",
                 font=("Segoe UI Semibold", 11, "bold"),
                 bg=BG_PANEL, fg=FG_MAIN).pack(pady=(20, 0))

        # Canvas for spinner
        self._canvas = tk.Canvas(self, width=90, height=90,
                                 bg=BG_PANEL, highlightthickness=0)
        self._canvas.pack(pady=(10, 0))

        # Status label
        self._status_var = tk.StringVar(value=self._STEPS[0])
        tk.Label(self, textvariable=self._status_var,
                 font=("Segoe UI", 9), bg=BG_PANEL, fg=FG_DIM).pack(pady=(8, 0))

        # Dots progress indicator
        self._dots_var = tk.StringVar(value="")
        tk.Label(self, textvariable=self._dots_var,
                 font=("Segoe UI", 8), bg=BG_PANEL, fg=FG_DIM).pack()

        # Bottom accent
        tk.Frame(self, bg=ACCENT, height=3).pack(fill="x", side="bottom")

        self._angle      = 0
        self._step_idx   = 0
        self._dot_count  = 0
        self._arc_id     = None
        self._running    = True

        self._draw_spinner()
        self._animate()
        self.update()

    def _draw_spinner(self):
        cx, cy, r = 45, 45, 32
        # Background ring
        self._canvas.create_oval(cx-r, cy-r, cx+r, cy+r,
                                  outline=BORDER, width=5, fill="")
        # Colored arc — redrawn each frame
        self._arc = self._canvas.create_arc(
            cx-r, cy-r, cx+r, cy+r,
            start=self._angle, extent=360-self._ARC_GAP,
            style="arc", outline=ACCENT, width=5
        )
        # Inner dot
        dr = 6
        self._dot = self._canvas.create_oval(cx-dr, cy-dr, cx+dr, cy+dr,
                                              fill=ACCENT, outline="")

    def _animate(self):
        if not self._running:
            return
        self._angle = (self._angle + 8) % 360
        self._canvas.itemconfig(self._arc, start=self._angle)

        # Pulse inner dot
        pulse = 0.7 + 0.3 * abs((self._angle % 60) / 30 - 1)
        r = int(6 * pulse)
        cx, cy = 45, 45
        self._canvas.coords(self._dot, cx-r, cy-r, cx+r, cy+r)

        # Rotate status text every ~40 frames
        self._dot_count += 1
        if self._dot_count % 40 == 0:
            self._step_idx = (self._step_idx + 1) % len(self._STEPS)
            self._status_var.set(self._STEPS[self._step_idx])

        # Animate dots
        ndots = (self._dot_count // 10) % 4
        self._dots_var.set("●" * ndots + "○" * (3 - ndots))

        self._arc_id = self.after(self._SPEED, self._animate)

    def close(self):
        self._running = False
        if self._arc_id:
            try:
                self.after_cancel(self._arc_id)
            except Exception:
                pass
        self.destroy()


# ---------------------------------------------------------------------------
# Main App
# ---------------------------------------------------------------------------

class App:

    def __init__(self, root: tk.Tk):
        self.root = root
        root.title(APP_TITLE)
        root.minsize(1100, 600)
        root.withdraw()

        icon_path = _asset_path(ICON_FILE)
        if icon_path and sys.platform == "win32":
            try:
                root.iconbitmap(default=str(icon_path))
            except tk.TclError:
                pass
        icon_image = _load_image(ICON_PNG_FILE, master=root)
        if icon_image is not None:
            self._icon_image = icon_image
            root.iconphoto(True, icon_image)

        # ── Fit window inside usable screen area (taskbar-aware) ─────────────
        # Geometry is set AFTER widgets are built — see _fit_to_screen() call below

        # ── Lock ────────────────────────────────────────────────────────────
        # Apply Danger style early so show_lock_error can use it
        style = ttk.Style()
        try: style.theme_use("clam")
        except Exception: pass
        style.configure("Danger.TButton", foreground="white", background="#c62828")
        style.map("Danger.TButton", background=[("active", "#b71c1c")])

        # Lock is acquired AFTER io_dir is set (see below)
        _running_as_exe = getattr(sys, "frozen", False)

        # ── Splash ──────────────────────────────────────────────────────────
        splash = SplashScreen(root)

        # ── Full style — Aerospace Professional theme ───────────────────────
        splash.set_status("Loading interface…")

        FONT_UI    = ("Segoe UI", 9)
        FONT_BOLD  = ("Segoe UI", 9, "bold")

        root.configure(bg=BG_ROOT)

        style.configure("TFrame",        background=BG_FRAME)
        style.configure("TLabel",        background=BG_FRAME, font=FONT_UI, foreground=FG_MAIN)
        style.configure("TEntry",        font=FONT_UI, fieldbackground=BG_ENTRY,
                         foreground=FG_MAIN, insertcolor=FG_MAIN)
        style.configure("TCombobox",     font=FONT_UI, fieldbackground=BG_ENTRY,
                         foreground=FG_MAIN, selectbackground=ACCENT)
        style.map("TCombobox",           fieldbackground=[("readonly", BG_ENTRY)])

        # Primary button — cyan accent
        style.configure("Accent.TButton",
                         font=FONT_BOLD, padding=(10, 5),
                         background=ACCENT, foreground="#ffffff", relief="flat")
        style.map("Accent.TButton",
                  background=[("active", ACCENT_DARK), ("pressed", ACCENT_DARK)],
                  relief=[("pressed", "flat")])

        # Standard button
        style.configure("TButton",
                         font=FONT_UI, padding=(8, 4),
                         background=BG_PANEL, foreground=FG_MAIN, relief="flat",
                         borderwidth=1)
        style.map("TButton",
                  background=[("active", BG_ENTRY), ("pressed", BORDER)],
                  relief=[("pressed", "flat")])

        # Danger button
        style.configure("Danger.TButton",
                         font=FONT_BOLD, padding=(10, 5),
                         foreground="white", background=DANGER, relief="flat")
        style.map("Danger.TButton",
                  background=[("active", DANGER_DARK), ("pressed", DANGER_DARK)])

        # Treeview
        style.configure("Treeview",
                         rowheight=24, font=FONT_UI,
                         fieldbackground=ROW_EVEN, background=ROW_EVEN,
                         foreground=FG_MAIN, borderwidth=0)
        style.configure("Treeview.Heading",
                         font=FONT_BOLD, background=BG_HEADER,
                         foreground=FG_ACCENT if DARK else "#ffffff",
                         relief="flat", padding=(6, 6))
        style.map("Treeview",
                  background=[("selected", ROW_SEL)],
                  foreground=[("selected", FG_MAIN)])
        style.map("Treeview.Heading",
                  background=[("active", ACCENT_DARK)])

        # Notebook
        style.configure("TNotebook",       background=BG_FRAME, borderwidth=0)
        style.configure("TNotebook.Tab",   font=FONT_UI, padding=(12, 5),
                         background=BG_PANEL, foreground=FG_DIM)
        style.map("TNotebook.Tab",
                  background=[("selected", BG_FRAME)],
                  foreground=[("selected", FG_ACCENT)])

        # LabelFrame
        style.configure("TLabelframe",       background=BG_FRAME, bordercolor=BORDER)
        style.configure("TLabelframe.Label", background=BG_FRAME, font=FONT_BOLD,
                         foreground=FG_ACCENT)

        # Progressbar (splash)
        style.configure("TProgressbar", troughcolor=BG_PANEL, background=ACCENT,
                         thickness=4)

        # Scrollbar
        style.configure("TScrollbar", background=BG_PANEL, troughcolor=BG_FRAME,
                         borderwidth=0, arrowsize=12)
        style.map("TScrollbar", background=[("active", ACCENT)])

        # Error state for date entry (configured once — BUG H fix)
        style.configure("Error.TEntry", fieldbackground="#ffcccc")

        # ── Init data attrs — data loaded later after io_dir is set ────────────
        self.data:             list       = []
        self.edit_index:       int | None = None
        self._undo_stack:      list       = []
        self._save_count:      int        = 0
        self._loaded_week_keys: Counter   = Counter()
        self._table_dirty:     bool       = False
        self._working_week:         tuple | None = None
        self._pending_duplicate_idx: int | None  = None
        self._new_entry_keys: set = set()   # activity_key of entries added after load
        was_reset  = False
        saved_file = None

        # ── App state ───────────────────────────────────────────────────────
        splash.set_status("Restoring app state…")
        saved_tpl, saved_users, saved_tasks, saved_last_user, saved_io_dir = load_app_state()
        self.template_path:   Path | None = None
        self.users:           list[str]   = []
        self.tasks:           list[tuple] = []
        self.last_user:       str         = saved_last_user
        self.last_io_dir: str             = saved_io_dir

        # ── Auto-detect defaults on first launch ─────────────────────────────
        if not self.last_io_dir:
            splash.set_status("Looking for default working folder...")
            _default = Path.home() / "OneDrive - eumetsat.int" / "Exostaff Report Generator"
            if _default.exists():
                self.last_io_dir = str(_default)
                log.warning("Auto-detected working folder: %s", self.last_io_dir)

        if not saved_tpl:
            _tpl_dirs = []
            if self.last_io_dir:
                _tpl_dirs += [Path(self.last_io_dir) / "config", Path(self.last_io_dir)]
            _tpl_dirs.append(_exe_dir())
            for _td in _tpl_dirs:
                # Prefer files named like the template; skip Word lock files (~$...)
                _found = sorted(
                    (f for f in _td.glob("*.docx") if not f.name.startswith("~$")),
                    key=lambda f: ("template" not in f.name.lower(), f.name),
                )
                if _found:
                    saved_tpl = _found[0]
                    log.warning("Auto-detected template: %s", saved_tpl)
                    break

        self._pending_folder_warning = None
        if self.last_io_dir:
            # Validate saved io_dir exists before using it
            _saved_path = Path(self.last_io_dir)
            if not _saved_path.exists():
                log.warning("Saved io_dir does not exist: %s", self.last_io_dir)
                self._pending_folder_warning = self.last_io_dir
                self.last_io_dir = ""
            else:
                set_io_dir(self.last_io_dir)
                setup_log_file()
                splash.set_status("Loading configuration…")
                self.users, self.tasks = reload_config()
                # Acquire lock now that IO folder is known
                if _running_as_exe and not acquire_lock():
                    splash.close()
                    show_lock_error(root, read_lock_info())
                # Read data from share (AFTER io_dir is set)
                splash.set_status("Reading activity data…")
                self.data, was_reset, saved_file = read_json()
                # Entries loaded in the previous session (incl. deleted ones
                # whose deletion still has to reach the archive)
                self._loaded_week_keys = startup_loaded_keys(self.data)
                self._table_dirty_after_load()
                # Set working week
                if self.data:
                    try:
                        today_yw = iso_year_week_for_date(date.today())
                        current_entries = [a for a in self.data
                                           if iso_year_week_for_date(safe_date(a["date"])) == today_yw]
                        if current_entries:
                            self._working_week = today_yw
                        else:
                            ref = max(safe_date(a["date"]) for a in self.data if a.get("date"))
                            self._working_week = iso_year_week_for_date(ref)
                    except Exception:
                        pass

        # Version check — runs regardless of io_dir block
        if self.last_io_dir:
            splash.set_status("Checking version…")
            _latest, _update_available = check_version()
            self._pending_version_notice = (_latest, APP_VERSION) if _update_available else None
        else:
            self._pending_version_notice = None

        # Template path — restored from state (used only for monthly Word generation)
        if saved_tpl and saved_tpl.exists():
            self.template_path = saved_tpl
        elif DEFAULT_TEMPLATE and DEFAULT_TEMPLATE.exists():
            self.template_path = DEFAULT_TEMPLATE

        root.protocol("WM_DELETE_WINDOW", self.on_close)
        root.report_callback_exception = self._report_callback_exception

        splash.set_status("Building interface…")
        self._build_menu()
        self.build_ui()
        if self._table_dirty:
            self._set_table_dirty()   # highlight Save week now that it exists
        self.refresh()
        self._bind_shortcuts()

        splash.close()
        self._fit_to_screen()
        root.deiconify()
        root.lift()
        root.focus_force()

        if _running_as_exe:
            self._heartbeat_on = True
            self.root.after(LOCK_HEARTBEAT_MS, self._lock_heartbeat)
        self.root.after(UPDATE_CHECK_MS, self._periodic_update_check)

        if data_load_warning:
            messagebox.showwarning("Data file problem", data_load_warning)
            self._warn_cloud_errors()

        # Show warning if saved working folder was not found
        if getattr(self, "_pending_folder_warning", None):
            missing = self._pending_folder_warning
            messagebox.showwarning(
                "Working folder not found",
                f"The saved working folder was not found:\n\n{missing}\n\n"
                f"This can happen if a network drive is disconnected or "
                f"OneDrive has changed the path.\n\n"
                f"Please set the working folder again with File → Working folder….",
            )

        # Show version update notice if needed
        if getattr(self, "_pending_version_notice", None):
            latest, current = self._pending_version_notice
            self._show_update_notice(latest, current)

        if was_reset:
            n = len(self.data)
            iso = date.today().isocalendar()
            msg = (f"New week detected — previous week archived automatically.\n\n"
                   f"CW{iso.week:02d}/{iso.year}: {n} entries loaded from archive.")
            if saved_file:
                msg += f"\n\nArchived to: {saved_file.name}"
            messagebox.showinfo("New week", msg)

    # -----------------------------------------------------------------------
    # Menu bar
    # -----------------------------------------------------------------------

    def _build_menu(self):
        menubar = tk.Menu(self.root)

        # File: where the data and the template are; exchange of the table
        m_file = tk.Menu(menubar, tearoff=0)
        m_file.add_command(label="Working folder…",          command=self.choose_io_dir)
        m_file.add_command(label="Word template…",           command=self.choose_template)
        m_file.add_separator()
        m_file.add_command(label="Export table (CSV/JSON)…", command=self.export_table)
        m_file.add_command(label="Export table to Excel…",   command=self.export_xlsx)
        m_file.add_command(label="Import entries from another user (CSV/JSON)…", command=self.import_table)
        m_file.add_command(label="Import meetings from Outlook…", command=self.import_meetings)
        m_file.add_separator()
        m_file.add_command(label="Reset…",                   command=self.reset_data)
        m_file.add_command(label="Exit",                     command=self.on_close)
        menubar.add_cascade(label="File", menu=m_file)

        # Edit: the configuration, then the table
        m_edit = tk.Menu(menubar, tearoff=0)
        m_edit.add_command(label="Users…",             command=self.open_users_config)
        m_edit.add_command(label="Tasks…",             command=self.open_tasks_config)
        m_edit.add_command(label="Holidays…",          command=self.open_holidays_config)
        m_edit.add_command(label="Report parameters…", command=self.open_report_params)
        m_edit.add_command(label="Reload config",      command=self.reload_config_from_files)
        m_edit.add_separator()
        m_edit.add_command(label="Next-week plan…",    command=self.open_next_week_editor)
        m_edit.add_command(label="Remove duplicate entries…", command=self.remove_duplicates)
        menubar.add_cascade(label="Edit", menu=m_edit)

        # View
        m_view = tk.Menu(menubar, tearoff=0)
        m_view.add_command(label="Statistics…",  command=self.show_stats)
        m_view.add_command(label="Task trend…",  command=self.show_trend)
        m_view.add_command(label="Refresh\tF5", command=self.refresh)
        menubar.add_cascade(label="View", menu=m_view)

        # Help
        m_help = tk.Menu(menubar, tearoff=0)
        m_help.add_command(label="User Guide…",          command=self.show_user_guide)
        m_help.add_command(label="Writing Guidelines…",  command=self.show_writing_guidelines)
        m_help.add_separator()
        m_help.add_command(label="View log…",             command=self.view_log)
        m_help.add_command(label="About",                 command=self._about)
        menubar.add_cascade(label="Help", menu=m_help)

        self.root.config(menu=menubar)

    # -----------------------------------------------------------------------
    # Keyboard shortcuts
    # -----------------------------------------------------------------------

    def _bind_shortcuts(self):
        self.root.bind("<Control-s>", lambda e: self.save_activity())
        # Not while typing in a field: users expect Ctrl+Z to undo text there,
        # not to silently revert the last table change on the share
        self.root.bind("<Control-z>", lambda e: None if isinstance(e.widget, (tk.Entry, tk.Text))
                       else self.undo())
        self.root.bind("<F5>",        lambda e: self.refresh())
        self.tree.bind("<Delete>",    lambda e: self.delete_selected())

    # -----------------------------------------------------------------------
    # Close / undo
    # -----------------------------------------------------------------------

    def _report_callback_exception(self, exc_type, exc, tb) -> None:
        """Unhandled error in a button/menu callback: the windowed exe has no
        console, so log it and show it instead of failing silently."""
        log.error("Unhandled error: %s", "".join(traceback.format_exception(exc_type, exc, tb)))
        try:
            messagebox.showerror("Unexpected error",
                                 f"{exc_type.__name__}: {exc}\n\nDetails are in the log (Help → View log).")
        except Exception:
            pass

    def on_close(self) -> None:
        if getattr(self, "_generating", False):
            return   # monthly report being written: close once it is done
        if self._form_dirty():
            if not messagebox.askyesno(
                "Unsaved changes",
                "You have unsaved changes in the form.\nExit anyway?",
            ):
                return
        self._shutdown()

    def _shutdown(self) -> None:
        """Persist state, release the shared lock and close."""
        save_app_state(
            self.template_path, self.users, self.tasks,
            self.user_var.get() if hasattr(self, "user_var") else "",
            self.last_io_dir,
        )
        release_lock()
        self.root.destroy()

    def _lock_heartbeat(self) -> None:
        """Keep our lock fresh so other PCs don't treat it as orphaned."""
        if self._lock_still_ours():
            self.root.after(LOCK_HEARTBEAT_MS, self._lock_heartbeat)
        else:
            self._heartbeat_on = False   # _lock_regained restarts it

    def _lock_still_ours(self) -> bool:
        """Refresh the lock; if another PC took it over (Force Unlock), switch
        to read-only at once instead of at the next heartbeat."""
        global read_only
        if read_only:
            return False
        if not getattr(sys, "frozen", False):
            return True   # the lock is only used by the packaged exe
        if not refresh_lock():
            log.warning("Lock taken over by %s", read_lock_info())
            read_only = True   # never overwrite the other user's work
            self.root.title(f"{APP_TITLE}  —  READ-ONLY")
            messagebox.showwarning(
                "Lock taken over",
                f"Another user has forced the unlock:\n{read_lock_info()}\n\n"
                "The tool is now READ-ONLY so that it cannot overwrite their work: "
                "you can still view data and generate reports.\n\n"
                "Changes made since the last save are kept in this window only. "
                "Close and reopen the tool when they are done.",
            )
            return False   # lock is no longer ours
        return True

    def _lock_regained(self) -> None:
        """We hold the lock again (e.g. folder re-selected after a takeover):
        leave read-only and make sure the lock keeps being refreshed."""
        global read_only
        if read_only:
            read_only = False
            self.root.title(APP_TITLE)
        if not getattr(self, "_heartbeat_on", False):
            self._heartbeat_on = True
            self.root.after(LOCK_HEARTBEAT_MS, self._lock_heartbeat)

    def _writable(self) -> bool:
        """False (with a message) when the tool is read-only."""
        if read_only:
            messagebox.showwarning("Read-only", READ_ONLY_MSG)
            return False
        return True

    def _persist(self) -> None:
        """Write the table and the list of loaded entries to the share."""
        if read_only or not self._lock_still_ours():
            return   # viewing (e.g. Load week) still works, in memory only
        try:
            write_json(self.data)
        except OSError as exc:
            log.error("_persist: %s", exc)
            self._set_table_dirty()
            messagebox.showerror(
                "Not saved",
                f"The table could not be written to the shared folder:\n{exc}\n\n"
                "The file may be locked by OneDrive or another program. Your changes "
                "are still in this window: wait a moment, then use Save week (or "
                "make another change) to save again.")
            return
        save_table_state(self._loaded_week_keys)

    def _push_undo(self, description: str) -> None:
        import copy
        self._undo_stack.append((
            description,
            copy.deepcopy(self.data),
            self._working_week,
            copy.deepcopy(self._loaded_week_keys),
        ))
        if len(self._undo_stack) > 20:
            self._undo_stack.pop(0)

    def _end_edit(self, action: str) -> bool:
        """Before an action that rebuilds the table: an entry being edited
        would otherwise be saved as a new duplicate later. False = cancelled."""
        if self.edit_index is None:
            return True
        if self._form_dirty() and not messagebox.askyesno(
                "Unsaved changes",
                f"The entry being edited has unsaved changes.\n{action} will discard them. Continue?"):
            return False
        self.cancel_edit(clear_desc=True)
        return True

    def undo(self) -> None:
        if not require_io_dir() or not self._writable():
            return
        if not self._undo_stack:
            self._status("Nothing to undo.")
            return
        if not self._end_edit("Undo"):
            return
        entry = self._undo_stack.pop()
        desc, snapshot = entry[0], entry[1]
        self.data = snapshot
        self.edit_index = None            # indices may no longer match
        self._pending_duplicate_idx = None
        self._mark_clean()
        # Restore week state if snapshot includes it
        if len(entry) >= 4:
            self._working_week     = entry[2]
            self._loaded_week_keys = entry[3]
        self._persist()
        self._table_dirty_after_load()   # the restored table may hold unsaved entries
        self.refresh()
        self._status(f"Undone: {desc}")

    # -----------------------------------------------------------------------
    # Private helpers
    # -----------------------------------------------------------------------

    def _fit_to_screen(self) -> None:
        """Size and centre the window within the usable desktop area (taskbar-aware)."""
        root = self.root
        root.update_idletasks()   # make sure all widgets are measured

        # Get usable area via Windows API, fall back to screen minus 80px
        if sys.platform == "win32":
            try:
                import ctypes
                class RECT(ctypes.Structure):
                    _fields_ = [("left",   ctypes.c_long),
                                ("top",    ctypes.c_long),
                                ("right",  ctypes.c_long),
                                ("bottom", ctypes.c_long)]
                rect = RECT()
                ctypes.windll.user32.SystemParametersInfoW(0x0030, 0, ctypes.byref(rect), 0)
                wa_x, wa_y = rect.left,  rect.top
                wa_w, wa_h = rect.right  - rect.left, rect.bottom - rect.top
            except Exception:
                wa_x, wa_y = 0, 0
                wa_w = root.winfo_screenwidth()
                wa_h = root.winfo_screenheight() - 80
        else:
            wa_x, wa_y = 0, 0
            wa_w = root.winfo_screenwidth()
            wa_h = root.winfo_screenheight() - 80

        # Desired size: natural size of widgets, capped to 96% of usable area
        desired_w = root.winfo_reqwidth()
        desired_h = root.winfo_reqheight()
        win_w = min(max(desired_w, 1100), int(wa_w * 0.96))
        win_h = min(max(desired_h,  600), int(wa_h * 0.96))
        win_x = wa_x + (wa_w - win_w) // 2
        win_y = wa_y + max(0, (wa_h - win_h) // 2)
        root.geometry(f"{win_w}x{win_h}+{win_x}+{win_y}")

    def _table_dirty_after_load(self) -> None:
        """A table restored from the previous session may hold changes that
        never reached the archive: treat it as unsaved, so that loading
        another week asks first instead of discarding them."""
        try:
            up_to_date = archive_is_up_to_date(self.data, self._loaded_week_keys)
        except Exception as exc:
            log.warning("archive check failed: %s", exc)
            up_to_date = False
        if up_to_date:
            self._clear_table_dirty()
        else:
            self._set_table_dirty()

    def _set_table_dirty(self) -> None:
        """Mark table as having unsaved changes — highlight Save week button."""
        self._table_dirty = True
        if hasattr(self, "_btn_save_cw"):
            self._btn_save_cw.configure(style="Accent.TButton")
        self._update_archive_notice()

    def _update_archive_notice(self) -> None:
        """"● N changes not in the week archive yet — Save week below" next to Save entry."""
        try:
            self._unsaved_idx = unsaved_entries(self.data) if self._table_dirty else set()
        except Exception as exc:
            log.warning("unsaved_entries: %s", exc)
            self._unsaved_idx = set()
        if not hasattr(self, "_archive_notice"):
            return
        try:
            n = pending_archive_changes(self.data, self._loaded_week_keys) if self._table_dirty else 0
        except Exception as exc:
            log.warning("pending_archive_changes: %s", exc)
            n = 0
        if n:
            self._archive_notice_var.set(f"● {n} change{'s' if n > 1 else ''} not in the week archive yet "
                                         "— 💾 Save week below")
            self._archive_notice.pack(side="left", padx=(28, 0))
        else:
            self._archive_notice.pack_forget()

    def _clear_table_dirty(self) -> None:
        """Clear dirty flag after successful save."""
        self._table_dirty = False
        if hasattr(self, "_btn_save_cw"):
            self._btn_save_cw.configure(style="TButton")
        self._update_archive_notice()

    def _collect_ref_date(self) -> date:
        dates = []
        for a in self.data:
            try: dates.append(safe_date(a["date"]))
            except Exception: pass
        return max(dates) if dates else date.today()

    # -----------------------------------------------------------------------
    # Description suggestions
    # -----------------------------------------------------------------------

    def _current_suggestions(self) -> list[str]:
        if self.entry_type_var.get() != "Activity" or not get_io_root():
            return []
        try:
            task_no, _title, wp = self.parse_task()
        except ValueError:
            return []
        if self._suggest_pool is None:
            try:
                self._suggest_pool = recent_archived_entries()
            except Exception as exc:
                log.warning("suggestions: %s", exc)
                self._suggest_pool = []
        return description_suggestions(self._suggest_pool + normalise_data(self.data), task_no, wp,
                                       self.desc.get("1.0", "end"))

    def _suggestions_shown(self) -> bool:
        return getattr(self, "_suggest_visible", False)

    def _show_suggestions(self) -> None:
        items = self._current_suggestions()
        if not items:
            self._hide_suggestions()
            return
        if self._suggest_popup is None:
            pop = tk.Toplevel(self.root)
            pop.overrideredirect(True)
            lb = tk.Listbox(pop, activestyle="none", font=("Segoe UI", 9), bg=BG_ENTRY, fg=FG_MAIN,
                            selectbackground=ACCENT, selectforeground="#ffffff", relief="solid",
                            borderwidth=1, highlightthickness=0, exportselection=False)
            lb.pack(fill="both", expand=True)
            lb.bind("<ButtonRelease-1>", lambda e: self._accept_suggestion())
            self._suggest_popup, self._suggest_list = pop, lb
        pop, lb = self._suggest_popup, self._suggest_list
        if tuple(items) != lb.get(0, "end"):   # same list: the suggestion chosen stays chosen
            lb.delete(0, "end")
            for text in items:
                lb.insert("end", text)
            lb.configure(height=len(items))
        pop.update_idletasks()
        x = self.desc.winfo_rootx()
        y = self.desc.winfo_rooty() + self.desc.winfo_height()
        pop.geometry(f"{self.desc.winfo_width()}x{lb.winfo_reqheight()}+{x}+{y}")
        pop.deiconify()
        pop.lift()
        self._suggest_visible = True

    def _hide_suggestions(self) -> None:
        if self._suggest_popup is not None:
            self._suggest_popup.withdraw()
        self._suggest_visible = False

    def _hide_suggestions_if_unfocused(self) -> None:
        try:
            focus = self.root.focus_get()
        except (KeyError, tk.TclError):
            focus = None
        if focus is not self.desc:
            self._hide_suggestions()

    def _on_desc_key(self, event) -> None:
        if event.keysym in ("Up", "Down", "Return", "KP_Enter", "Escape", "Tab") or event.keysym.endswith(
                ("_L", "_R")):
            return
        if self.desc.get("1.0", "end").strip():
            self._show_suggestions()
        else:
            self._hide_suggestions()   # nothing typed: no list (↓ shows it)

    def _move_suggestion(self, step: int):
        if not self._suggestions_shown():
            # ↓ on the last line opens the list (all of it when nothing is typed);
            # otherwise the normal cursor movement in the text
            if step > 0 and self.desc.compare("insert linestart", "==", "end-1c linestart"):
                self._show_suggestions()
                return "break" if self._suggestions_shown() else None
            return None
        lb = self._suggest_list
        cur = lb.curselection()
        k = (cur[0] + step) if cur else (0 if step > 0 else lb.size() - 1)
        lb.selection_clear(0, "end")
        if 0 <= k < lb.size():
            lb.selection_set(k)
            lb.see(k)
        return "break"

    def _accept_suggestion_key(self, event=None):
        if self._suggestions_shown() and self._suggest_list.curselection():
            self._accept_suggestion()
            return "break"
        return None   # Enter without a suggestion chosen: a new line, as before

    def _accept_suggestion(self) -> None:
        sel = self._suggest_list.curselection()
        if not sel:
            return
        text = self._suggest_list.get(sel[0])
        self.desc.delete("1.0", "end")
        self.desc.insert("1.0", text)
        self.desc.mark_set("insert", "end-1c")
        self._hide_suggestions()
        self.desc.focus_set()

    def _warn_cloud_errors(self) -> None:
        """Once per session: the shared files OneDrive could not provide, and what to do."""
        if cloud_errors and not getattr(self, "_cloud_warned", False):
            self._cloud_warned = True
            messagebox.showwarning("OneDrive problem", ONEDRIVE_HELP.format(
                files="\n".join(f"• {name}" for name in cloud_errors)))

    def _status(self, msg: str) -> None:
        self._status_var.set(msg)
        self.root.after(6000, lambda: self._status_var.set(""))

    def _form_snapshot(self) -> tuple | None:
        if not hasattr(self, "desc"):
            return None
        return (self.date_var.get(), self.user_var.get(), self.entry_type_var.get(),
                self.effort_var.get(), self.wp_var.get(), self.task_var.get(),
                self.desc.get("1.0", "end").strip())

    def _mark_clean(self) -> None:
        """Remember the form as it is now; it is 'dirty' once it differs."""
        self._clean_form = self._form_snapshot()

    def _form_dirty(self) -> bool:
        """Editing an entry: any changed field counts. New entry: only typed
        description text counts (picking user/date/task alone is not work to lose)."""
        snap = getattr(self, "_clean_form", None)
        now  = self._form_snapshot()
        if snap is None or now is None:
            return False
        if self.edit_index is None:
            return now[-1] != snap[-1]
        return now != snap

    # -----------------------------------------------------------------------
    # UI construction
    # -----------------------------------------------------------------------

    def build_ui(self) -> None:
        # ── Header banner ────────────────────────────────────────────────────
        header = tk.Frame(self.root, bg=BG_HEADER, height=52)
        header.pack(fill="x")
        header.pack_propagate(False)

        logo = _load_image(LOGO_HEADER_FILE, master=header)
        if logo is not None:
            lbl = tk.Label(header, image=logo, bg=BG_HEADER, bd=0)
            lbl.image = logo
            lbl.pack(side="left", padx=(12, 12), pady=4)
            tk.Frame(header, bg="#3a4a5a", width=1).pack(side="left", fill="y", pady=12, padx=(0, 12))
        else:
            tk.Label(header, text="◈", font=("Segoe UI", 14),
                     bg=BG_HEADER, fg=ACCENT).pack(side="left", padx=(14, 6), pady=8)
        tk.Label(header, text=APP_TITLE,
                 font=("Segoe UI Semibold", 11, "bold"),
                 bg=BG_HEADER, fg="#ffffff").pack(side="left", pady=8)
        tk.Label(header, text="EPS-Sterna · EPS-Aeolus · EUMETSAT",
                 font=("Segoe UI", 8),
                 bg=BG_HEADER, fg="#7d9db5").pack(side="left", padx=(10, 0), pady=8)

        self._template_label_var = tk.StringVar(
            value=_template_label(self.template_path)
        )
        tk.Label(header, textvariable=self._template_label_var,
                 font=("Segoe UI", 8), bg=BG_HEADER, fg=ACCENT).pack(side="right", padx=14)

        # Version label — right side of header
        tk.Label(header, text=f"v{APP_VERSION}",
                 font=("Segoe UI", 8), bg=BG_HEADER, fg="#4a6a82").pack(side="right", padx=(0, 4))

        # Thin accent line under header
        tk.Frame(self.root, bg=ACCENT, height=2).pack(fill="x")

        # ── Form panel ───────────────────────────────────────────────────────
        top_card = tk.Frame(self.root, bg=BG_PANEL)
        top_card.pack(fill="x")
        top = ttk.Frame(top_card, padding=(12, 8, 12, 8))
        top.pack(fill="x", expand=True)
        top.columnconfigure(0, weight=1)

        # Working folder and template: File menu; the folder is shown in the
        # status bar, the template state in the header
        self._io_dir_var = tk.StringVar(
            value=self.last_io_dir if self.last_io_dir else "⚠  No folder selected"
        )

        # (template label is shown in the header bar above)

        # Form on one grid, so that labels and fields line up:
        #   Date        [date 📅]  User [user]  Type [type]  Effort (PD) [pd]
        #   WP          [wp     ]  Task [task ............................]
        #   Description [text ..........................................]
        self.date_var = tk.StringVar(value=date.today().strftime("%d/%m/%y"))
        self.date_var.trace_add("write", self._validate_date)

        form = ttk.Frame(top)
        form.grid(row=1, column=0, columnspan=8, sticky="we")
        form.columnconfigure(8, weight=1)

        def _label(text, row, col, sticky="w"):
            ttk.Label(form, text=text).grid(row=row, column=col, sticky=sticky, padx=(0, 6),
                                            pady=(0 if row == 0 else 4, 0))

        def _place(widget, row, col, span=1, sticky="w", gap=18):
            widget.grid(row=row, column=col, columnspan=span, sticky=sticky, padx=(0, gap),
                        pady=(0 if row == 0 else 4, 0))
            return widget

        # Row 0: Date, User, Type, Effort
        _label("Date", 0, 0)
        date_box = ttk.Frame(form)
        self._date_entry = ttk.Entry(date_box, textvariable=self.date_var, width=11)
        self._date_entry.pack(side="left")
        add_tooltip(self._date_entry, "Format: DD/MM/YY  |  Click 📅 to pick")

        def _open_picker():
            try:
                d = safe_date(self.date_var.get())
            except Exception:
                d = date.today()
            DatePicker(self._date_entry, d,
                       lambda picked: self.date_var.set(picked.strftime("%d/%m/%y")))
        cal_btn = tk.Label(date_box, text="📅", font=("Segoe UI", 11),
                           bg=BG_PANEL, cursor="hand2", fg=ACCENT)
        cal_btn.pack(side="left", padx=(4, 0))
        cal_btn.bind("<Button-1>", lambda e: _open_picker())
        _place(date_box, 0, 1, sticky="we")

        _label("User", 0, 2)
        self.user_var = tk.StringVar()
        self.user_cb = _place(ttk.Combobox(form, textvariable=self.user_var, values=self.users,
                                           width=26, state="readonly"), 0, 3)
        if self.users:
            self.user_var.set(self.last_user if self.last_user in self.users else self.users[0])
        # choosing a user sets their WP (from tasks.txt), so tasks of another WP are not picked by mistake
        self.user_cb.bind("<<ComboboxSelected>>", lambda e: self._apply_user_wp())

        _label("Type", 0, 4)
        self.entry_type_var = tk.StringVar(value="Activity")
        self.entry_type_cb = _place(ttk.Combobox(form, textvariable=self.entry_type_var,
                                                 values=ENTRY_TYPES, width=12, state="readonly"), 0, 5)
        self.entry_type_cb.bind("<<ComboboxSelected>>", lambda e: self.update_task_state())

        _label("Effort (PD)", 0, 6)
        self.effort_var = tk.StringVar(value="1")
        effort_entry = _place(ttk.Entry(form, textvariable=self.effort_var, width=7), 0, 7, gap=0)
        add_tooltip(effort_entry, "Person-days, e.g. 0.5 or 1. Must be > 0.")

        # Row 1: WP, Task (to the right edge)
        _label("WP", 1, 0)
        self.wp_var = tk.StringVar()
        self.wp_cb = _place(ttk.Combobox(form, textvariable=self.wp_var, state="readonly", width=8),
                            1, 1, sticky="we")
        add_tooltip(self.wp_cb, "Select Work Package to filter the task list.")

        _label("Task", 1, 2)
        self.task_var = tk.StringVar()
        self.task_cb = _place(ttk.Combobox(form, textvariable=self.task_var, state="readonly"),
                              1, 3, span=6, sticky="we", gap=0)

        # Populate WP list and bind
        self._populate_wp_cb()
        self.wp_cb.bind("<<ComboboxSelected>>", lambda e: self._on_wp_changed())

        # Row 2: Description (to the right edge)
        _label("Description", 2, 0, sticky="nw")
        self.desc = tk.Text(form, height=4, font=("Segoe UI", 9), wrap="word", undo=True,
                            bg=BG_ENTRY, fg=FG_MAIN)
        _place(self.desc, 2, 1, span=8, sticky="we", gap=0)
        # Suggestions under the field: the descriptions already used for the task
        # (description_suggestions), shown once something is typed or on ↓ (the whole
        # list); arrows + Enter or a click take one, Esc closes
        self._suggest_pool = None    # archived entries of the last months, read once
        self._suggest_popup = None
        self.desc.bind("<KeyRelease>", self._on_desc_key, add="+")
        self.desc.bind("<FocusOut>", lambda e: self.root.after(150, self._hide_suggestions_if_unfocused), add="+")
        self.desc.bind("<Down>", lambda e: self._move_suggestion(1))
        self.desc.bind("<Up>", lambda e: self._move_suggestion(-1))
        self.desc.bind("<Return>", self._accept_suggestion_key)
        self.desc.bind("<Escape>", lambda e: self._hide_suggestions())
        self.task_var.trace_add("write", lambda *_: self._hide_suggestions())
        self.root.bind("<Configure>", lambda e: self._hide_suggestions() if e.widget is self.root else None, add="+")
        add_tooltip(self.desc, "Suggestions: type, or press ↓ for all the descriptions already used for this "
                               "task. Arrows + Enter or a click to use one, Esc to close. Same words for the same activity = one line "
                               "in the monthly report.")

        btn_row = ttk.Frame(top)
        btn_row.grid(row=4, column=0, columnspan=8, sticky="w", pady=(8, 0))

        btn_save = ttk.Button(btn_row, text="💾  Save entry (Ctrl+S)",
                              command=self.save_activity, style="Accent.TButton")
        btn_save.pack(side="left", padx=(0, 6))

        add_tooltip(btn_save, "Add the entry, or save the changes to the entry being edited.")

        btn_new = ttk.Button(btn_row, text="✚  New entry", command=self.new_entry)
        btn_new.pack(side="left")
        add_tooltip(btn_new, "Clear the form for a new entry (stops editing the selected one).")

        # Shown only while the table has changes not yet in the weekly archive
        self._archive_notice = ttk.Frame(btn_row)
        self._archive_notice_var = tk.StringVar()
        ttk.Label(self._archive_notice, textvariable=self._archive_notice_var, foreground="#e07b00",
                  font=("Segoe UI", 9, "bold")).pack(side="left", padx=(0, 8))


        # ── Divider ─────────────────────────────────────────────────────────
        tk.Frame(self.root, bg=BORDER, height=1).pack(fill="x", padx=0)

        # ── Search bar ──────────────────────────────────────────────────────
        sf_outer = tk.Frame(self.root, bg=BG_FRAME)
        sf_outer.pack(fill="x")
        sf = ttk.Frame(sf_outer, padding=(12, 5, 12, 4))
        sf.pack(fill="x")
        ttk.Label(sf, text="🔍  Filter:").pack(side="left")
        self._filter_var = tk.StringVar()
        self._filter_var.trace_add("write", lambda *_: self.refresh())
        ttk.Entry(sf, textvariable=self._filter_var, width=40).pack(side="left", padx=(4, 0))
        ttk.Button(sf, text="✖", width=3,
                   command=lambda: self._filter_var.set("")).pack(side="left", padx=2)
        ttk.Label(sf, text="(date, user, task, description, task no.)").pack(side="left", padx=(6, 0))

        self._counter_var = tk.StringVar(value="")
        ttk.Label(sf, textvariable=self._counter_var,
                  font=("Segoe UI", 8), foreground=FG_DIM).pack(side="right", padx=(0, 8))
        btn_del = ttk.Button(sf, text="🗑  Delete selected", command=self.delete_selected)
        btn_del.pack(side="right", padx=(0, 16))
        add_tooltip(btn_del, "Delete the entry selected in the table (also the Delete key, or right click).")

        # ── Treeview ────────────────────────────────────────────────────────
        # Pack bottom FIRST so it always stays visible above the taskbar
        # then mid expands to fill remaining space
        mid = tk.Frame(self.root, bg=BG_FRAME)

        cols = ("date", "user", "type", "task", "effort", "description")
        self.tree = ttk.Treeview(mid, columns=cols, show="headings", height=16)
        for col, text, width, anchor in [
            ("date",        "Date",        90,  "center"),
            ("user",        "User",       160,  "w"),
            ("type",        "Type",        90,  "center"),
            ("task",        "Task",       340,  "w"),
            ("effort",      "PD",          50,  "center"),
            ("description", "Description", 410, "w"),
        ]:
            self.tree.heading(col, text=text, command=lambda c=col: self._sort_by(c))
            self.tree.column(col, width=width, anchor=anchor)
        self.tree.tag_configure("odd",        background=ROW_ODD)
        self.tree.tag_configure("even",       background=ROW_EVEN)
        self.tree.tag_configure("holiday",    background=ROW_HOLIDAY)
        self.tree.tag_configure("sick",       background=ROW_SICK)
        self.tree.tag_configure("other_week", background=ROW_OTHER_WEEK,
                                foreground="#8b6000", font=("Segoe UI", 9, "italic"))
        self.tree.tag_configure("pending",    background="#dbeafe",
                                foreground="#1e40af", font=("Segoe UI", 9, "bold"))
        self.tree.tag_configure("unsaved",    foreground="#e07b00")   # not yet in the week archive
        self.tree.pack(side="left", fill="both", expand=True, padx=(0,0))
        self.tree.bind("<Double-1>", self.load_selected_for_edit)

        # Right-click context menu
        self._ctx_menu = tk.Menu(self.root, tearoff=0)
        self._ctx_menu.add_command(label="✏  Edit (double-click)", command=self.load_selected_for_edit)
        self._ctx_menu.add_command(label="⧉  Duplicate",           command=self.duplicate_selected)
        self._ctx_menu.add_separator()
        self._ctx_menu.add_command(label="🗑  Delete",              command=self.delete_selected)
        self.tree.bind("<Button-3>", self._show_context_menu)
        sb = ttk.Scrollbar(mid, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscroll=sb.set)
        sb.pack(side="right", fill="y")
        self._sort_col: str = "date"
        self._sort_asc: bool = True
        self._display_index_map: dict[str, int] = {}

        # ── Bottom bar — packed BEFORE mid so it is always visible ─────────
        tk.Frame(self.root, bg=BORDER, height=1).pack(side="bottom", fill="x")
        bottom_outer = tk.Frame(self.root, bg=BG_PANEL)
        bottom_outer.pack(side="bottom", fill="x")
        bottom = ttk.Frame(bottom_outer, padding=(12, 6, 12, 6))
        bottom.pack(fill="x")

        # Now pack mid (treeview) to fill remaining space
        mid.pack(fill="both", expand=True)

        today = date.today()
        iso   = today.isocalendar()

        # Two rows, one per period: label, period selector, four actions in
        # columns of the same width, then Exit. Export/Import are in File.
        for col in (2, 3, 4, 5, 6):
            bottom.columnconfigure(col, uniform="actions")
        bold = ("Segoe UI", 9, "bold")

        def _action(row, col, text, command, tip):
            btn = ttk.Button(bottom, text=text, command=command)
            btn.grid(row=row, column=col, sticky="we", padx=(0, 4), pady=(0 if row == 0 else 4, 0))
            add_tooltip(btn, tip)
            return btn

        # ── Row 0: the week ─────────────────────────────────────────────────
        ttk.Label(bottom, text="Week", font=bold).grid(row=0, column=0, sticky="w", padx=(0, 10))
        week_frame = ttk.Frame(bottom)
        week_frame.grid(row=0, column=1, sticky="w", padx=(0, 12))

        ttk.Label(week_frame, text="Year").pack(side="left")
        self.week_year = tk.StringVar(value=str(iso.year))
        ttk.Entry(week_frame, textvariable=self.week_year, width=5).pack(side="left", padx=(3, 8))

        ttk.Label(week_frame, text="CW").pack(side="left")

        btn_cw_prev = tk.Label(week_frame, text="◀", font=("Segoe UI", 10),
                               fg=ACCENT, bg=BG_PANEL, cursor="hand2")
        btn_cw_prev.pack(side="left", padx=(4, 1))
        btn_cw_prev.bind("<Button-1>", lambda e: self._step_week(-1))
        add_tooltip(btn_cw_prev, "Previous week")

        self.cw_var = tk.StringVar(value=str(iso.week))
        ttk.Entry(week_frame, textvariable=self.cw_var, width=3).pack(side="left", padx=1)

        btn_cw_next = tk.Label(week_frame, text="▶", font=("Segoe UI", 10),
                               fg=ACCENT, bg=BG_PANEL, cursor="hand2")
        btn_cw_next.pack(side="left", padx=(1, 0))
        btn_cw_next.bind("<Button-1>", lambda e: self._step_week(+1))
        add_tooltip(btn_cw_next, "Next week")

        _action(0, 2, "📂  Load week", self.load_week_into_table,
                "Load a specific CW from the archive into the table for editing.")
        _action(0, 3, "⟳  Current week", self.load_current_week, "Return to the current week's entries.")
        self._btn_save_cw = _action(0, 4, "💾  Save week", self.save_current_week_button,
                                    "Save the current table back to the weekly archive.")
        _action(0, 5, "📅  Next-week plan", self.open_next_week_editor,
                "Plan next week's activities: they go into the weekly summary.")
        _action(0, 6, "📋  Weekly summary", self.weekly,
                "Generate the weekly summary text of the selected CW. Uses the next-week plan if saved.")

        # ── Row 1: the month ────────────────────────────────────────────────
        ttk.Label(bottom, text="Month", font=bold).grid(row=1, column=0, sticky="w", padx=(0, 10), pady=(4, 0))
        month_frame = ttk.Frame(bottom)
        month_frame.grid(row=1, column=1, sticky="w", padx=(0, 12), pady=(4, 0))
        # month_var keeps "YYYY-MM" for the reports; the box shows "October 2026"
        self.month_var = tk.StringVar(value=default_report_month(date.today()))
        self._month_label_var = tk.StringVar()

        btn_m_prev = tk.Label(month_frame, text="◀", font=("Segoe UI", 10),
                              fg=ACCENT, bg=BG_PANEL, cursor="hand2")
        btn_m_prev.pack(side="left", padx=(0, 1))
        btn_m_prev.bind("<Button-1>", lambda e: self._step_month(-1))
        add_tooltip(btn_m_prev, "Previous month")

        self._month_cb = ttk.Combobox(month_frame, textvariable=self._month_label_var, width=15,
                                      state="readonly", values=recent_month_labels(date.today()))
        self._month_cb.pack(side="left", padx=1)
        self._month_cb.bind("<<ComboboxSelected>>",
                            lambda e: self.month_var.set(month_from_label(self._month_label_var.get())))
        add_tooltip(self._month_cb, "Month of the monthly report and statistics. In the first 10 days of a "
                                    "month the previous one is proposed.")

        btn_m_next = tk.Label(month_frame, text="▶", font=("Segoe UI", 10),
                              fg=ACCENT, bg=BG_PANEL, cursor="hand2")
        btn_m_next.pack(side="left", padx=(1, 0))
        btn_m_next.bind("<Button-1>", lambda e: self._step_month(+1))
        add_tooltip(btn_m_next, "Next month")

        self.month_var.trace_add("write", lambda *_: self._month_label_var.set(
            month_label_of(self.month_var.get())))
        self._month_label_var.set(month_label_of(self.month_var.get()))

        _action(1, 2, "📄  Monthly Word", self.monthly,
                "Aggregate all weekly archives for the selected month and fill the Word template.")
        _action(1, 3, "📂  Open report…", self.open_monthly_report,
                "Open a previously generated monthly Word report.")
        _action(1, 4, "📊  Statistics", self.show_stats, "Show monthly statistics by user, task and project.")
        _action(1, 5, "📈  Task trend", self.show_trend,
                "Effort per task over several months, with a chart.")
        self.hide_empty_var = tk.BooleanVar(value=bool(load_pref("hide_empty_tasks", False)))
        chk_hide = ttk.Checkbutton(bottom, text="Hide empty tasks", variable=self.hide_empty_var,
                                   command=lambda: save_pref("hide_empty_tasks", self.hide_empty_var.get()))
        chk_hide.grid(row=1, column=6, sticky="w", padx=(0, 4), pady=(4, 0))
        add_tooltip(chk_hide, "Monthly Word: leave out the tasks without activity in the month "
                              "(instead of 0 PD and \"No activity in the reporting period\").")

        ttk.Separator(bottom, orient="vertical").grid(row=0, column=7, rowspan=2, sticky="ns", padx=(8, 8))
        btn_exit = ttk.Button(bottom, text="✖  Exit", command=self.on_close, style="Danger.TButton")
        btn_exit.grid(row=0, column=8, rowspan=2, padx=(0, 4), sticky="ns")
        add_tooltip(btn_exit, "Close the application.")

        # ── Status bar — packed last at very bottom ──────────────────────────
        self._status_var = tk.StringVar()
        status_bar = tk.Frame(self.root, bg=BG_HEADER, height=22)
        status_bar.pack(side="bottom", fill="x")
        status_bar.pack_propagate(False)
        tk.Label(status_bar, textvariable=self._status_var,
                 anchor="w", fg=ACCENT, bg=BG_HEADER,
                 font=("Segoe UI", 8), padx=12).pack(side="left", fill="y")
        # Working folder on the right (changed with File → Working folder…)
        tk.Label(status_bar, textvariable=self._io_dir_var,
                 anchor="e", fg="#7d9db5", bg=BG_HEADER,
                 font=("Segoe UI", 8), padx=12).pack(side="right", fill="y")
        tk.Label(status_bar, text="📁 Working folder:", anchor="e", fg="#7d9db5", bg=BG_HEADER,
                 font=("Segoe UI", 8)).pack(side="right", fill="y")

        self.update_task_state()
        self._mark_clean()   # baseline for the unsaved-changes check

    # -----------------------------------------------------------------------
    # Real-time date validation
    # -----------------------------------------------------------------------

    def _validate_date(self, *_) -> None:
        val = self.date_var.get()
        ok = False
        for fmt in ("%d/%m/%y", "%d/%m/%Y", "%Y-%m-%d"):
            try:
                datetime.strptime(val, fmt)
                ok = True
                break
            except ValueError:
                pass
        # Style was configured once at startup — just switch (BUG H fix)
        self._date_entry.configure(style="TEntry" if ok else "Error.TEntry")

    # -----------------------------------------------------------------------
    # Treeview helpers
    # -----------------------------------------------------------------------

    def _sort_by(self, col: str) -> None:
        if self._sort_col == col:
            self._sort_asc = not self._sort_asc
        else:
            self._sort_col = col
            self._sort_asc = True
        self.refresh()

    def refresh(self) -> None:
        if cloud_errors and not getattr(self, "_cloud_warned", False):
            self.root.after_idle(self._warn_cloud_errors)
        self.data    = normalise_data(self.data)
        filt         = self._filter_var.get().lower() if hasattr(self, "_filter_var") else ""

        # Build display list with original data indices preserved
        if filt:
            indexed = [
                (orig_idx, a) for orig_idx, a in enumerate(self.data)
                if filt in str(a.get("date", "")).lower()
                or filt in str(a.get("user", "")).lower()
                or filt in str(a.get("task_title", "")).lower()
                or filt in str(a.get("task_no", "")).lower()
                or filt in str(a.get("description", "")).lower()
                or filt in str(a.get("entry_type", "")).lower()
                # Also search date in European format
                or (lambda d: filt in d)(
                    _try_format_date(a.get("date", ""))
                )
            ]
        else:
            indexed = list(enumerate(self.data))

        if self._sort_col:
            key_map = {
                "date": "date", "user": "user", "type": "entry_type",
                "task": "task_title", "effort": "effort", "description": "description",
            }
            field = key_map.get(self._sort_col, self._sort_col)
            def _sort_key(x):
                v = x[1].get(field, "")
                if field == "effort":
                    try:
                        return (0, float(v), "")
                    except (TypeError, ValueError):
                        pass
                return (1, 0.0, str(v))
            try:
                indexed.sort(key=_sort_key, reverse=not self._sort_asc)
            except Exception:
                pass

        for i in self.tree.get_children():
            self.tree.delete(i)

        # Store mapping: tree iid -> original data index
        self._display_index_map: dict[str, int] = {}

        total    = len(self.data)
        shown    = len(indexed)
        shown_pd = sum(float(a.get("effort", 0) or 0)
                       for _, a in indexed
                       if a.get("entry_type") == "Activity")
        # Show selected CW from selector, not today's CW
        try:
            sel_year = int(self.week_year.get())
            sel_cw   = int(self.cw_var.get())
            cw_str   = f"CW{sel_cw:02d} / {sel_year}"
        except Exception:
            iso    = date.today().isocalendar()
            cw_str = f"CW{iso.week:02d} / {iso.year}"
        if shown == total:
            counter = f"{shown} entries  |  {shown_pd:g} PD"
        else:
            counter = f"{shown} of {total} entries  |  {shown_pd:g} PD (filtered)"
        counter += f"  |  {cw_str}"
        # Always update counter (use a dedicated label, not status bar)
        if hasattr(self, "_counter_var"):
            self._counter_var.set(counter)

        for tree_idx, (orig_idx, a) in enumerate(indexed):
            entry_type   = a.get("entry_type", "Activity")
            if entry_type == "Activity":
                wp_d = a.get("task_wp", "")
                task_display = (
                    f"{wp_d+' - ' if wp_d else ''}"
                    f"{a.get('task_no', '')} - {a.get('task_title', '')}"
                )
            else:
                task_display = a.get("task_title", "")
            if entry_type == "Holiday":
                tag = "holiday"
            elif entry_type == "Sick Leave":
                tag = "sick"
            else:
                # Check if entry belongs to a different week than working week
                is_other_week = False
                try:
                    # Only highlight entries explicitly added after load
                    # AND whose date belongs to a different week
                    if activity_key(a) in self._new_entry_keys and self._working_week:
                        entry_yw  = iso_year_week_for_date(safe_date(a["date"]))
                        is_other_week = (entry_yw != self._working_week)
                except Exception:
                    pass
                if is_other_week:
                    tag = "other_week"
                elif orig_idx == self._pending_duplicate_idx:
                    tag = "pending"
                else:
                    tag = "odd" if tree_idx % 2 else "even"

            iid = str(tree_idx)
            self._display_index_map[iid] = orig_idx

            # Prefix date with ⚠ if entry is from a different week
            date_display = a.get("date", "")
            if tag == "other_week":
                try:
                    yw = iso_year_week_for_date(safe_date(date_display))
                    date_display = f"⚠ {date_display} (CW{yw[1]:02d})"
                except Exception:
                    date_display = f"⚠ {date_display}"

            # orange text: not yet in the week archive (new, imported or edited)
            unsaved = orig_idx in getattr(self, "_unsaved_idx", ())
            self.tree.insert("", "end", iid=iid,
                values=(
                    date_display, a.get("user", ""), entry_type,
                    task_display, format_effort(a.get("effort", 0)), a.get("description", "")[:120],
                ),
                tags=(tag, "unsaved") if unsaved else (tag,),
            )

    def selected_index(self) -> int | None:
        """Return the index in self.data of the selected row (filter-aware)."""
        sel = self.tree.selection()
        if not sel:
            return None
        iid = sel[0]
        # Use display->data mapping if available (handles filtered view)
        if hasattr(self, "_display_index_map"):
            return self._display_index_map.get(iid)
        return int(iid)

    # -----------------------------------------------------------------------
    # Form helpers
    # -----------------------------------------------------------------------

    def update_task_state(self) -> None:
        if getattr(self, "entry_type_var", None) and self.entry_type_var.get() == "Activity":
            self.task_cb.configure(state="readonly")
            if hasattr(self, "wp_cb"):
                self.wp_cb.configure(state="readonly")
        else:
            self.task_cb.configure(state="disabled")
            if hasattr(self, "wp_cb"):
                self.wp_cb.configure(state="disabled")

    def _get_wps(self) -> list[str]:
        """Return sorted list of unique WPs from self.tasks.
        Handles both (n, t, wp) and legacy (n, t) tuples."""
        seen = set()
        for entry in self.tasks:
            wp = entry[2] if len(entry) > 2 else ""
            if wp:
                seen.add(wp)
        # Sort: WP* first (WP6, WP7...), then others (SLM)
        wps = sorted(seen, key=lambda w: (0 if w.upper().startswith("WP") else 1, w))
        # tasks.txt lines without a WP next to WP lines: selectable as "(no WP)"
        if wps and any(not (e[2] if len(e) > 2 else "") for e in self.tasks):
            wps.append(NO_WP)
        return wps

    def _apply_user_wp(self) -> None:
        """WP of the user just chosen (not while an entry is being edited)."""
        wp = user_main_wp(self.user_var.get())
        if self.edit_index is None and wp and wp in self.wp_cb["values"] and wp != self.wp_var.get():
            self.wp_var.set(wp)
            self._on_wp_changed()
            self._status(f"WP set to {wp}, the WP of {self.user_var.get()} in tasks.txt.")

    def _populate_wp_cb(self, keep: bool = False) -> None:
        """Populate WP combobox and set default. keep=True (config reload):
        keep the current WP/task if they still exist, so an entry being
        edited is not silently moved to the first task on Save."""
        wps = self._get_wps()
        self.wp_cb["values"] = wps
        if (keep and self.edit_index is not None and self.edit_index < len(self.data)
                and wps and self.wp_var.get() not in wps):
            # the edited entry's WP was renamed/removed: keep its own task
            self._update_wp_and_task_from_entry(self.data[self.edit_index])
            return
        if keep and self.task_var.get() and (self.wp_var.get() in wps or not wps):
            current = self.task_var.get()
            self._on_wp_changed()          # refreshes the list, keeps a valid task
            # The form's task vanished (renamed in tasks.txt): fall back to the
            # edited entry's own task, never to the first one of the list
            if (current not in self.task_cb["values"] and self.edit_index is not None
                    and self.edit_index < len(self.data)):
                self._update_wp_and_task_from_entry(self.data[self.edit_index])
            return
        if wps:
            # Default: first non-SLM WP, or first WP
            mine = user_main_wp(self.user_var.get()) if hasattr(self, "user_var") else ""
            default = mine if mine in wps else next((w for w in wps if w.upper() != "SLM"), wps[0])
            self.wp_var.set(default)
        else:
            # tasks.txt without WP column — show every task
            self.wp_var.set("")
        self._on_wp_changed(init=True)

    def _on_wp_changed(self, init: bool = False) -> None:
        """Filter task list to selected WP."""
        wp = self.wp_var.get()
        if wp == NO_WP:
            wp = ""
        filtered = []
        for entry in self.tasks:
            n, t = entry[0], entry[1]
            w = entry[2] if len(entry) > 2 else ""
            if w == wp:
                filtered.append((n, t, w))
        task_values = [f"{n} - {t}" for n, t, w in filtered]
        self.task_cb["values"] = task_values
        if task_values:
            if init or self.task_var.get() not in task_values:
                self.task_var.set(task_values[0])
        else:
            self.task_var.set("")

    def _update_wp_and_task_from_entry(self, a: dict) -> None:
        """Restore WP and task dropdowns from a loaded entry. The entry's task
        must survive even if its title changed in tasks.txt since it was saved —
        otherwise Save would silently move it to whatever task is selected."""
        if a.get("entry_type") != "Activity":
            return
        wp = entry_wp(a)
        if not wp and NO_WP in list(self.wp_cb["values"]):
            wp = NO_WP
        if hasattr(self, "wp_var") and wp != self.wp_var.get():
            self.wp_var.set(wp)
            self._on_wp_changed()
        values = list(self.task_cb["values"])
        task_str = f"{a.get('task_no')} - {a.get('task_title')}"
        if task_str not in values:
            # Title changed in tasks.txt: same task number in this WP
            same_no = [v for v in values if v.split(" - ", 1)[0].strip() == str(a.get("task_no"))]
            if same_no:
                task_str = same_no[0]
            # else: keep the entry's own task (not in the list any more)
        self.task_var.set(task_str)

    def parse_task(self) -> tuple[int, str, str]:
        """Parse task_var and wp_var. Returns (task_no, task_title, task_wp)."""
        import re
        s  = self.task_var.get().strip()
        wp = self.wp_var.get().strip() if hasattr(self, "wp_var") else ""
        if wp == NO_WP:
            wp = ""
        # task_var now shows "N - Title" (WP is separate)
        m = re.match(r"^(\d+)\s*-\s*(.*)$", s)
        if m:
            return int(m.group(1)), m.group(2).strip(), wp
        raise ValueError(f"Unrecognised task format: {s!r}")

    # -----------------------------------------------------------------------
    # Template
    # -----------------------------------------------------------------------

    def load_template(self, path, silent: bool = False) -> None:
        """Set the template path only — users and tasks always come from config files."""
        try:
            self.template_path = Path(path)
            # Do NOT load users/tasks from template — use config/users.txt and tasks.txt
            if not silent:
                messagebox.showinfo(
                    "Template loaded",
                    f"Template set: {Path(path).name}\n\n"
                    f"Users and tasks are loaded from config files, not from the template.",
                )
        except Exception as e:
            log.error("load_template failed: %s", e)
            messagebox.showerror("Template error", str(e))

    def choose_template(self) -> None:
        p = filedialog.askopenfilename(filetypes=[("Word documents", "*.docx")])
        if p:
            self.load_template(p)
            self._template_label_var.set(_template_label(Path(p)))
            save_app_state(
                self.template_path, self.users, self.tasks,
                self.user_var.get() if hasattr(self, "user_var") else "",
                self.last_io_dir,
            )
            self._status(f"Template: {Path(p).name}")

    # -----------------------------------------------------------------------
    # CRUD
    # -----------------------------------------------------------------------

    def save_activity(self) -> None:
        if not self._writable():
            return
        if not require_io_dir():
            return
        try:
            entry_date = safe_date(self.date_var.get())
        except Exception:
            messagebox.showerror("Input error", "Date must be DD/MM/YY (or DD/MM/YYYY).")
            return
        try:
            effort = float(self.effort_var.get().replace(",", "."))
            if not valid_effort(effort):
                raise ValueError("effort must be a number between 0 and 100 (e.g. 0.5)")
        except Exception as e:
            messagebox.showerror("Input error", f"Invalid effort value.\n{e}")
            return
        # Warn if daily effort exceeds 1.0 PD
        if effort > 1.0:
            if not messagebox.askyesno(
                "Effort warning",
                f"Effort is {effort} PD — this exceeds one full working day.\n\nSave anyway?",
            ):
                return
        # Warn if total effort for this date+user would exceed 1.0 PD,
        # leave included (when editing, the entry's old value is excluded)
        try:
            same_day = [
                a for i, a in enumerate(self.data)
                if i != self.edit_index
                and a.get("date") == entry_date.isoformat()
                and a.get("user") == self.user_var.get()
            ]
            day_total = sum(float(a.get("effort", 0) or 0) for a in same_day) + effort
            if day_total > 1.0:
                if not messagebox.askyesno(
                    "Daily total warning",
                    f"Total effort for {entry_date.isoformat()} ({self.user_var.get()}) "
                    f"would be {day_total:g} PD.\n\nSave anyway?",
                ):
                    return
        except Exception:
            pass
        # No week restriction — entries from any week can coexist in the table.
        # Auto-archiving happens automatically on startup when a new week begins.
        if not self.user_var.get().strip():
            messagebox.showerror("Input error", "Select a user (see config/users.txt).")
            return
        entry_type = self.entry_type_var.get()
        if entry_type == "Activity":
            try:
                task_no, task_title, task_wp = self.parse_task()
            except Exception as e:
                messagebox.showerror("Input error", f"Check task.\n{e}")
                return
        else:
            task_no, task_title, task_wp = 0, entry_type, ""
        item = {
            "date":        entry_date.isoformat(),
            "user":        self.user_var.get(),
            "entry_type":  entry_type,
            "task_no":     task_no,
            "task_title":  task_title,
            "task_wp":     task_wp,
            "effort":      effort,
            "description": self.desc.get("1.0", "end").strip(),
        }
        # Check date against working week BEFORE modifying self.data
        entry_yw = iso_year_week_for_date(entry_date)
        if self._working_week and entry_yw != self._working_week:
            y_w, cw_w = self._working_week
            y_e, cw_e = entry_yw
            if not messagebox.askyesno(
                "Different week",
                f"This entry belongs to CW{cw_e:02d}/{y_e}\n"
                f"but you are currently working on CW{cw_w:02d}/{y_w}.\n\n"
                f"It will be saved to CW{cw_e:02d}/{y_e} on next Save week.\n\nContinue?",
            ):
                return

        # Now safe to modify self.data
        if self.edit_index is None:
            # Brand new entry — always append
            self._push_undo("add entry")
            self.data.append(item)
            self._new_entry_keys.add(activity_key(item))
            self._status("Entry added.")
        else:
            # Editing existing entry
            old_item = self.data[self.edit_index]
            old_key  = activity_key(old_item)
            is_different_week = (
                self._working_week is not None and
                entry_yw != self._working_week
            )
            if is_different_week:
                self._push_undo("edit entry (moved week)")
                self.data.pop(self.edit_index)
                self.edit_index = None
                self.data.append(item)
                self._status("Entry updated (moved to different week).")
            else:
                self._push_undo("edit entry")
                self.data[self.edit_index] = item
                self._status("Entry updated.")
            # Update _new_entry_keys: if old key was tracked, replace with new key
            if old_key in self._new_entry_keys:
                self._new_entry_keys.discard(old_key)
                self._new_entry_keys.add(activity_key(item))

        # Auto-set working week from first entry if not already set
        if not self._working_week:
            self._working_week = entry_yw
        self._persist()
        auto_backup(self.data)
        self._mark_clean()
        self._set_table_dirty()
        self._pending_duplicate_idx = None  # clear pending highlight
        self.cancel_edit(clear_desc=True)
        self.refresh()
        self.root.update_idletasks()  # force immediate redraw

    def load_selected_for_edit(self, event=None) -> None:
        idx = self.selected_index()
        if idx is None:
            return
        if self._form_dirty() and idx != self.edit_index:
            if not messagebox.askyesno(
                "Discard changes",
                "The form has changes that are not saved.\nDiscard them and load the selected entry?",
            ):
                return
        a = normalise_activity(self.data[idx])
        self.edit_index = idx
        try:
            d = safe_date(a.get("date", date.today().isoformat()))
            self.date_var.set(d.strftime("%d/%m/%y"))
        except Exception:
            self.date_var.set(date.today().strftime("%d/%m/%y"))
        self.user_var.set(a.get("user", ""))
        self.entry_type_var.set(a.get("entry_type", "Activity"))
        if a.get("entry_type") == "Activity":
            self._update_wp_and_task_from_entry(a)
        self.effort_var.set(_effort_text(a.get("effort", 1)))   # no rounding
        self.desc.delete("1.0", "end")
        self.desc.insert("1.0", a.get("description", ""))
        self._mark_clean()
        self.update_task_state()

    def new_entry(self) -> None:
        """Empty form for a new entry: stops editing the selected one (asks first
        if the form has unsaved changes)."""
        if self._form_dirty() and not messagebox.askyesno(
                "New entry", "The form has unsaved changes.\nDiscard them?"):
            return
        self.cancel_edit(clear_desc=True)
        self._pending_duplicate_idx = None
        self.tree.selection_remove(*self.tree.selection())
        self.desc.focus_set()
        self._status("New entry: fill in the form and click Save entry.")

    def cancel_edit(self, clear_desc: bool = False) -> None:
        if not clear_desc and self._form_dirty() and self.edit_index is not None:
            if not messagebox.askyesno(
                "Cancel edit",
                "You have unsaved changes in the form.\nDiscard them?",
            ):
                return
        self.edit_index = None   # always reset
        if clear_desc:
            self.desc.delete("1.0", "end")
            # Reset date to today or working week Monday
            if self._working_week:
                today_yw = iso_year_week_for_date(date.today())
                if self._working_week == today_yw:
                    self.date_var.set(date.today().strftime("%d/%m/%y"))
                else:
                    self.date_var.set(
                        iso_week_monday(*self._working_week).strftime("%d/%m/%y")
                    )
            else:
                self.date_var.set(date.today().strftime("%d/%m/%y"))
            # Reset task and effort to defaults
            self.effort_var.set("1")
            self.entry_type_var.set("Activity")
            if hasattr(self, "wp_cb"):
                self._populate_wp_cb()   # resets WP and task to first valid option
        self._mark_clean()   # after the reset, so default values don't count as edits

    def duplicate_selected(self) -> None:
        """Copy the selected entry into the form as a NEW entry. Nothing is
        added until Save entry, so an abandoned copy can't be counted twice."""
        idx = self.selected_index()
        if idx is None:
            return
        if self._form_dirty() and not messagebox.askyesno(
            "Discard changes",
            "The form has changes that are not saved.\nDiscard them and copy the selected entry?",
        ):
            return
        item = normalise_activity(self.data[idx])
        self.edit_index = None   # Save entry will ADD
        # Date: today if it is in the working week, else that week's Monday
        target = date.today()
        if self._working_week and iso_year_week_for_date(target) != self._working_week:
            target = iso_week_monday(*self._working_week)
        self.date_var.set(target.strftime("%d/%m/%y"))
        self.user_var.set(item.get("user", ""))
        self.entry_type_var.set(item.get("entry_type", "Activity"))
        if item.get("entry_type") == "Activity":
            self._update_wp_and_task_from_entry(item)   # restores WP too
        self.effort_var.set(_effort_text(item.get("effort", 1)))   # no rounding
        self.desc.delete("1.0", "end")
        self.desc.insert("1.0", item.get("description", ""))
        self.update_task_state()
        self._mark_clean()
        self._status("Copy loaded in the form — adjust date/description and click Save entry.")

    def _show_context_menu(self, event) -> None:
        row = self.tree.identify_row(event.y)
        if row:
            self.tree.selection_set(row)
            self._ctx_menu.tk_popup(event.x_root, event.y_root)

    def delete_selected(self) -> None:
        idx = self.selected_index()
        if idx is None or not require_io_dir() or not self._writable():
            return
        if messagebox.askyesno("Delete", "Delete selected entry?"):
            self._push_undo("delete entry")
            self.data.pop(idx)
            # Keep the entry being edited pointing at the right row
            if self.edit_index is not None:
                if self.edit_index == idx:
                    self.edit_index = None
                    self._mark_clean()
                elif self.edit_index > idx:
                    self.edit_index -= 1
            if self._pending_duplicate_idx is not None and self._pending_duplicate_idx >= idx:
                self._pending_duplicate_idx = None
            self._persist()
            self._set_table_dirty()
            self.refresh()
            self._status("Entry deleted.")

    def remove_duplicates(self) -> None:
        """Keep one copy of entries that appear more than once, identical in
        every field (archives duplicated by an older version). Load the week
        first, then Save week writes the cleaned table to the archive."""
        if not require_io_dir() or not self._writable() or not self._end_edit("Remove duplicates"):
            return
        counts = Counter(loaded_key(a) for a in self.data)
        dups = {k: n for k, n in counts.items() if n > 1}
        if not dups:
            messagebox.showinfo("Remove duplicates",
                                "No duplicate entries in the table.\n\n"
                                "To clean an archived week, load it first (Load CW).")
            return
        extra = sum(n - 1 for n in dups.values())
        lines = [f"{k[0]}  {k[1]}  {k[5]} PD  ×{n}  {k[6][:40]}"
                 for k, n in sorted(dups.items())]
        if not messagebox.askyesno(
                "Remove duplicates",
                f"{extra} extra copies will be removed, one copy of each is kept:\n\n"
                + "\n".join(lines[:20]) + ("\n…" if len(lines) > 20 else "")
                + "\n\nTwo genuine identical entries (e.g. 2 × 0.5 PD Meetings the same "
                  "day) are merged too: add the second one again afterwards.\n\nContinue?"):
            return
        self._push_undo("remove duplicates")
        seen: Counter = Counter()
        kept = []
        for a in self.data:
            k = loaded_key(a)
            seen[k] += 1
            if seen[k] == 1:
                kept.append(a)
        self.data = kept
        self.edit_index = None
        self._pending_duplicate_idx = None
        self._mark_clean()
        self._persist()
        self._set_table_dirty()
        self.refresh()
        self._status(f"{extra} duplicate entries removed — click 💾 Save week to update the archive.")

    # -----------------------------------------------------------------------
    # Archive / reset
    # -----------------------------------------------------------------------

    def reset_data(self) -> None:
        if not require_io_dir() or not self._writable() or not self._end_edit("Reset"):
            return
        if not messagebox.askyesno(
            "Reset",
            "The table will be cleared.\n\n"
            "Entries already saved to the weekly archive are NOT deleted and still "
            "count in the monthly report — to remove them, load the week and delete "
            "them there.\n\nContinue?",
        ):
            return
        try:
            self._push_undo("reset")
            self.data = []
            self.edit_index = None
            self._working_week = None
            self._loaded_week_keys = Counter()
            self._clear_table_dirty()
            self._persist()
            self.refresh()
            self.cancel_edit(clear_desc=True)   # resets the form and its baseline
            self._status("Table cleared.")
        except Exception as e:
            log.error("reset_data: %s", e)
            messagebox.showerror("Reset error", str(e))

    def _step_month(self, delta: int) -> None:
        try:
            y, m = map(int, self.month_var.get().split("-"))
        except ValueError:
            y, m = date.today().year, date.today().month
        m += delta
        y, m = y + (m - 1) // 12, (m - 1) % 12 + 1
        self.month_var.set(f"{y}-{m:02d}")

    def _step_week(self, delta: int) -> None:
        """Advance or retreat the CW selector by delta weeks (+1 or -1)."""
        try:
            year = int(self.week_year.get())
            cw   = int(self.cw_var.get())
        except ValueError:
            return
        # Compute new date by stepping 7 days
        current_monday = iso_week_monday(year, cw)
        new_monday     = current_monday + timedelta(days=7 * delta)
        new_iso        = new_monday.isocalendar()
        self.week_year.set(str(new_iso.year))
        self.cw_var.set(str(new_iso.week))

    def load_week_into_table(self) -> None:
        """Load a specific CW from the weekly archive into the table for editing."""
        if not require_io_dir() or not self._end_edit("Loading the week"):
            return
        try:
            year = int(self.week_year.get())
            cw   = int(self.cw_var.get())
            iso_week_monday(year, cw)   # e.g. CW54 does not exist
            if not (2000 <= year <= 2100):
                raise ValueError("year")   # "26" would mean year 26
        except Exception:
            messagebox.showerror("Input error", "Please set a valid Year and CW first.")
            return

        # Checked first: both branches below replace the table
        if self._table_dirty:
            if not messagebox.askyesno(
                "Unsaved changes",
                f"You have unsaved changes.\n\nLoading CW{cw:02d}/{year} will discard them.\n\nContinue?",
            ):
                return

        week_file = weekly_dir() / f"week_{year}_CW{cw:02d}.json"
        if not week_file.exists():
            if not messagebox.askyesno(
                "Week not found",
                f"No archive found for CW{cw:02d}/{year}.\n\n"
                f"Create a new empty week and start entering data?",
            ):
                return
            # Create empty week and set as working week
            self._push_undo("create new week")
            self.edit_index = None
            self._mark_clean()
            self.data = []
            self._working_week = (year, cw)
            self._loaded_week_keys = Counter()
            self._persist()
            self._clear_table_dirty()
            self.refresh()
            self.week_year.set(str(year))
            self.cw_var.set(str(cw))
            mon = iso_week_monday(year, cw)
            self.date_var.set(mon.strftime("%d/%m/%y"))
            self._status(f"New week CW{cw:02d}/{year} ready — "
                         f"{mon.strftime('%d %b')} → {(mon + timedelta(days=4)).strftime('%d %b %Y')}")
            return

        try:
            loaded = normalise_data(json.loads(week_file.read_text(encoding="utf-8")))
            self._push_undo("load week")
            self.edit_index = None          # BUG C fix
            self._mark_clean()
            self.data = loaded
            # Track which entries were present when week was loaded
            # so deletions are respected on Save week
            self._loaded_week_keys = loaded_counter(loaded)
            self._new_entry_keys  = set()   # reset new entries tracker
            self._working_week = (year, cw)
            self._persist()
            self._clear_table_dirty()   # clean after load — dirty only on actual edits
            self.refresh()
            self._status(f"Loaded CW{cw:02d}/{year} — {len(loaded)} entries. Edit and click 💾 Save week.")
        except Exception as e:
            log.error("load_week_into_table: %s", e)
            messagebox.showerror("Load error", str(e))

    def load_current_week(self) -> None:
        """Load current week — same logic as load_week_into_table but for today."""
        if not require_io_dir() or not self._end_edit("Loading the week"):
            return
        if self._table_dirty:
            if not messagebox.askyesno(
                "Switch to current week",
                "You have unsaved changes.\n\nSwitch to current week anyway?",
            ):
                return
        try:
            iso_today  = date.today().isocalendar()
            current_yw = (iso_today.year, iso_today.week)
            y, cw      = current_yw

            # Source 1: weekly archive
            week_file   = weekly_dir() / f"week_{y}_CW{cw:02d}.json"
            from_archive: list = []
            if week_file.exists():
                try:
                    from_archive = normalise_data(
                        json.loads(week_file.read_text(encoding="utf-8"))
                    )
                except Exception:
                    pass

            # Source 2: activities_current.json — unsaved in-progress entries
            from_current: list = []
            f = data_file()
            if f.exists():
                try:
                    all_current = normalise_data(
                        json.loads(f.read_text(encoding="utf-8"))
                    )
                    for a in all_current:
                        try:   # one unreadable date must not drop the whole week
                            if iso_year_week_for_date(safe_date(a["date"])) == current_yw:
                                from_current.append(a)
                        except ValueError:
                            pass
                except Exception as exc:
                    log.warning("load_current_week: %s", exc)

            # Merge: in-progress entries replace their archived versions
            merged = normalise_data(merge_week(from_archive, from_current, self._loaded_week_keys))
            merged.sort(key=lambda a: str(a.get("date", "")))

            self._push_undo("load current week")
            self.edit_index = None
            self._mark_clean()
            self.data = merged
            self._working_week     = current_yw
            # archived entries edited or deleted in the table must stay
            # "loaded", or Save week would keep their old versions
            old_week = self._loaded_week_keys - forget_week(self._loaded_week_keys, current_yw)
            self._loaded_week_keys = (loaded_counter(from_archive) | loaded_counter(self.data)
                                      | old_week)
            self._new_entry_keys   = set()   # reset new entries tracker

            self._persist()
            self.refresh()
            self.week_year.set(str(y))
            self.cw_var.set(str(cw))
            self._table_dirty_after_load()   # merged in-progress entries are still unsaved

            if self.data:
                self._status(f"Current week loaded — CW{cw:02d}/{y}, {len(self.data)} entries")
            else:
                self._status(f"Ready for CW{cw:02d}/{y} — no entries yet")
        except Exception as e:
            log.error("load_current_week: %s", e)
            messagebox.showerror("Load error", str(e))

    def save_current_week_button(self) -> None:
        if not self._writable() or not self._lock_still_ours():
            return
        if not self._end_edit("Save week"):
            return
        try:
            # Group table entries by calendar week
            groups: dict[tuple, list] = {}
            for a in normalise_data(self.data):
                try:
                    key = iso_year_week_for_date(safe_date(a["date"]))
                except Exception:
                    continue
                groups.setdefault(key, []).append(a)
            # Weeks where entries were deleted must be saved too, even if the
            # table has nothing left for them
            weeks = set(groups) | {w for w in map(_week_of_key, self._loaded_week_keys) if w}

            if not weeks:
                messagebox.showinfo("No data", "No entries to save.")
                return

            # Warn if entries span multiple weeks
            if len(groups) > 1:
                weeks_str = ", ".join(f"CW{cw:02d}/{y}" for y, cw in sorted(groups))
                if not messagebox.askyesno(
                    "Multiple weeks detected",
                    f"The table contains entries from {len(groups)} different weeks:\n"
                    f"{weeks_str}\n\n"
                    f"Each group will be merged into its own archive file.\n\nContinue?",
                ):
                    return

            saved = []
            for y, cw in sorted(weeks):
                # Table entries win, loaded-then-deleted entries are removed,
                # other users' entries are kept
                week_entries = groups.get((y, cw), [])
                _, count = write_week_archive(y, cw, week_entries, self._loaded_week_keys)
                # recorded at once, so a failure on a later week cannot make a
                # retry write this one twice
                self._loaded_week_keys = (forget_week(self._loaded_week_keys, (y, cw))
                                          + loaded_counter(week_entries))
                save_table_state(self._loaded_week_keys)
                saved.append(f"CW{cw:02d}/{y} ({count} entries)")

            auto_backup(self.data, force=True)   # always backup on Save week
            self._suggest_pool = None            # suggestions: read the archive again
            # Snapshots predate the archive write: undoing one would leave its
            # entries in the archive with nothing left to remove them
            self._undo_stack.clear()
            self._clear_table_dirty()
            self._status("Saved: " + "  |  ".join(saved))

            # Reload only the working week's entries into the table
            # (entries from other weeks have been routed to their own archive files)
            if self._working_week:
                target_yw = self._working_week
                filtered_data = []
                for a in normalise_data(self.data):
                    try:
                        if iso_year_week_for_date(safe_date(a["date"])) == target_yw:
                            filtered_data.append(a)
                    except Exception:
                        filtered_data.append(a)   # unreadable date: keep, never drop
                self.data = filtered_data
                self._new_entry_keys   = set()   # after save, nothing is "new" anymore
                self.edit_index = None
                self._mark_clean()
            # The archive now matches the table
            self._loaded_week_keys = loaded_counter(self.data)
            self._persist()
            self.refresh()
        except Exception as e:
            log.error("save_current_week_button: %s", e)
            messagebox.showerror("Save error", str(e))

    # -----------------------------------------------------------------------
    # Export / import
    # -----------------------------------------------------------------------

    def choose_io_dir(self) -> None:
        """Let the user pick the default import/export folder."""
        d = filedialog.askdirectory(
            title="Select main working folder (network share)",
            initialdir=self.last_io_dir or None,
        )
        if not d:
            return
        # If user accidentally selected the weekly_reports subfolder, step up
        p = Path(d)
        if p.name.lower() == "weekly_reports":
            d = str(p.parent)

        release_lock()   # lock of the previous folder (no-op if not ours)
        set_io_dir(d)
        self._suggest_pool = None   # suggestions from the new folder's archives
        self.last_io_dir = str(get_io_root())
        self._io_dir_var.set(self.last_io_dir)
        setup_log_file()

        # Load config and holidays
        self.users, self.tasks = reload_config()
        reload_holidays()
        self._update_combos()

        # Acquire lock. show_lock_error exits on "Exit"; after "Force Unlock"
        # we must go on and load THIS folder's data (returning here kept the
        # previous folder's table, which the next save wrote into this folder)
        if getattr(sys, "frozen", False):
            if not acquire_lock():
                show_lock_error(self.root, read_lock_info())
            self._lock_regained()

        # Load data from share (same as startup)
        self.edit_index = None
        self._working_week = None   # belongs to the previous folder
        self._undo_stack.clear()   # snapshots belong to the previous folder
        self.data, was_reset, saved_file = read_json()
        if data_load_warning:
            messagebox.showwarning("Data file problem", data_load_warning)
            self._warn_cloud_errors()
        self._loaded_week_keys = startup_loaded_keys(self.data)
        self._table_dirty_after_load()
        if self.data:
            try:
                ref = max(safe_date(a["date"]) for a in self.data if a.get("date"))
                self._working_week = iso_year_week_for_date(ref)
            except Exception:
                pass
        self.refresh()

        # Check for new week
        if was_reset:
            msg = "Previous week archived automatically."
            if saved_file:
                msg += f"\n\nArchived to:\n{saved_file}"
            messagebox.showinfo("Week auto-archived", msg)

        # Save state
        save_app_state(
            self.template_path, self.users, self.tasks,
            self.user_var.get() if hasattr(self, "user_var") else "",
            self.last_io_dir,
        )

        # Version check — now that io_dir is known
        _latest, _update_available = check_version()
        if _update_available:
            self.root.after(300, lambda l=_latest: self._show_update_notice(l, APP_VERSION))

        self._status(f"Working folder set: {self.last_io_dir}")

    def export_table(self) -> None:
        if not self.data:
            messagebox.showinfo("No data", "No entries to export."); return
        default = f"activity_entries_{date.today().strftime('%Y%m%d')}.csv"
        types   = [("CSV files", "*.csv"), ("JSON files", "*.json")]
        if HAS_OPENPYXL:
            types.append(("Excel files", "*.xlsx"))
        out = filedialog.asksaveasfilename(
            defaultextension=".csv", initialfile=default, filetypes=types,
            initialdir=self.last_io_dir or None,
        )
        if not out:
            return
        try:
            if out.lower().endswith(".json"):
                Path(out).write_text(json.dumps(normalise_data(self.data), indent=2, ensure_ascii=False), encoding="utf-8")
            elif out.lower().endswith(".xlsx"):
                export_to_xlsx(self.data, out)
            else:
                fields = ["date", "user", "entry_type", "task_wp", "task_no", "task_title", "effort", "description"]
                with open(out, "w", newline="", encoding="utf-8-sig") as f:
                    writer = csv.DictWriter(f, fieldnames=fields, extrasaction="ignore", delimiter=";")
                    writer.writeheader()
                    for row in normalise_data(self.data):
                        writer.writerow(row)
            self._status(f"Exported → {Path(out).name}")
        except Exception as e:
            log.error("export_table: %s", e)
            messagebox.showerror("Export error", str(e))

    def export_xlsx(self) -> None:
        if not HAS_OPENPYXL:
            messagebox.showerror("Missing library", "openpyxl is not installed.\nRun: pip install openpyxl")
            return
        if not self.data:
            messagebox.showinfo("No data", "No entries to export."); return
        default = f"activity_entries_{date.today().strftime('%Y%m%d')}.xlsx"
        out = filedialog.asksaveasfilename(
            defaultextension=".xlsx", initialfile=default,
            filetypes=[("Excel files", "*.xlsx")],
            initialdir=self.last_io_dir or None,
        )
        if not out:
            return
        try:
            export_to_xlsx(self.data, out)
            self._status(f"Exported → {Path(out).name}")
        except Exception as e:
            log.error("export_xlsx: %s", e)
            messagebox.showerror("Export error", str(e))

    def import_meetings(self) -> None:
        """Meetings of the week chosen in the bottom bar, from Outlook or a CSV
        export, added to the table as entries of the meeting task."""
        if not require_io_dir() or not self._writable() or not self._end_edit("Import meetings"):
            return
        try:
            week = (int(self.week_year.get()), int(self.cw_var.get()))
            iso_week_monday(*week)
        except Exception:
            week = iso_year_week_for_date(date.today())

        def existing(wk):
            keys = Counter(loaded_key(a) for a in self.data)
            keys.update(loaded_key(a) for a in load_week_entries(*wk)
                        if not _is_loaded(a, self._loaded_week_keys))
            return keys

        def add(entries):
            self._push_undo("import meetings")
            self.data.extend(entries)
            self._persist()
            self._set_table_dirty()
            self.refresh()
            pd = sum(e["effort"] for e in entries)
            self._status(f"{len(entries)} meetings added ({format_effort(pd)} PD) — Save week to archive them.")

        MeetingImportDialog(self.root, week, self.tasks, self.user_var.get(), existing, add)

    def import_table(self) -> None:
        if not require_io_dir() or not self._writable() or not self._end_edit("Import"):
            return
        path = filedialog.askopenfilename(
            title="Import from another user",
            filetypes=[("Activity table", "*.csv *.json"), ("CSV files", "*.csv"), ("JSON files", "*.json")],
            initialdir=self.last_io_dir or None,
        )
        if not path:
            return
        try:
            imported, rejected = import_activity_table(path)
            for item in imported:   # files from older versions carry no WP
                if not item.get("task_wp"):
                    item["task_wp"] = entry_wp(item)
            # Copies already in the table or in the archive are skipped one
            # for one, so two identical entries in the file (2 x 0.5 PD) both
            # arrive and a re-import adds nothing
            existing = Counter(loaded_key(a) for a in self.data)
            weeks = set()
            for item in imported:
                try:
                    weeks.add(iso_year_week_for_date(safe_date(item["date"])))
                except ValueError:
                    pass
            for wk in weeks:
                existing.update(loaded_key(a) for a in load_week_entries(*wk)
                                if not _is_loaded(a, self._loaded_week_keys))
            added = skipped = 0
            self._push_undo("import")
            for item in imported:
                key = loaded_key(item)
                if existing[key] > 0:
                    existing[key] -= 1
                    skipped += 1; continue
                self.data.append(item); added += 1
            # Imported rows are new entries, not loaded from the archive:
            # deleting one again must not touch archived entries
            self._persist()
            self._set_table_dirty()
            self.refresh()
            self._status(f"Import done: {added} added, {skipped} skipped, {len(rejected)} rejected.")
            msg = (f"File: {Path(path).name}\n\nAdded: {added}\nSkipped (duplicates): {skipped}")
            if rejected:
                msg += (f"\nRejected (invalid): {len(rejected)}\n\n"
                        + "\n".join(rejected[:15])
                        + ("\n…" if len(rejected) > 15 else ""))
                messagebox.showwarning("Import completed with errors", msg)
            else:
                messagebox.showinfo("Import completed", msg)
        except Exception as e:
            log.error("import_table: %s", e)
            messagebox.showerror("Import error", str(e))

    # -----------------------------------------------------------------------
    # Next-week editor
    # -----------------------------------------------------------------------

    def open_next_week_editor(self) -> None:
        if not require_io_dir():
            return
        # Plan the week after the CW selected for the weekly summary
        try:
            base = (int(self.week_year.get()), int(self.cw_var.get()))
            iso_week_monday(*base)
        except (ValueError, TypeError):
            base = iso_year_week_for_date(date.today())
        NextWeekEditor(self.root, self.tasks, week_after(*base), can_write=self._lock_still_ours)

    # -----------------------------------------------------------------------
    # Statistics
    # -----------------------------------------------------------------------

    def show_stats(self) -> None:
        if not require_io_dir():
            return
        try:
            y, m = map(int, self.month_var.get().strip().split("-"))
            if not (2000 <= y <= 2100):
                raise ValueError("year")
            date(y, m, 1)   # month 1..12
        except Exception:
            messagebox.showerror("Input error", "Month must be YYYY-MM (e.g. 2026-09)."); return
        all_data = merge_week(load_monthly_data_from_weekly_reports(y, m),
                              self._table_entries_in_month(y, m), self._loaded_week_keys)
        if skipped_archives:
            messagebox.showwarning("Unreadable weekly files",
                                   "These weekly files could not be read and are NOT included:\n\n"
                                   + "\n".join(skipped_archives))
        StatsWindow(self.root, all_data, y, m, on_trend=self.show_trend)

    def _entries_in_period(self, start: date, end: date) -> list:
        """Archived entries of the period with the table's changes applied,
        like the monthly statistics."""
        table = []
        for item in normalise_data(self.data):
            try:
                if start <= safe_date(item["date"]) <= end:
                    table.append(item)
            except Exception:
                continue
        return merge_week(load_archived_entries(start, end), table, self._loaded_week_keys)

    def show_trend(self) -> None:
        if not require_io_dir():
            return
        try:
            y, m = map(int, self.month_var.get().strip().split("-"))
            date(y, m, 1)
        except Exception:
            y, m = date.today().year, date.today().month
        start = (y - 1, m + 1) if m < 12 else (y, 1)   # last 12 months up to the selected one
        wps = sorted({wp for _, _, wp in self.tasks if wp})
        TrendWindow(self.root, self._entries_in_period, self.users, wps, start, (y, m))

    def _table_entries_in_month(self, y: int, m: int) -> list:
        out = []
        for item in normalise_data(self.data):
            try:
                d = safe_date(item["date"])
            except Exception:
                continue
            if date(y, m, 1) <= d <= last_day_of_month(y, m):
                out.append(item)
        return out

    # -----------------------------------------------------------------------
    # Report generation
    # -----------------------------------------------------------------------

    def weekly(self) -> None:
        if not require_io_dir():
            return
        try:
            year = int(self.week_year.get())
            cw   = int(self.cw_var.get())
            if not (2000 <= year <= 2100):
                raise ValueError("Year must have 4 digits (e.g. 2026).")
            start, end = cw_range(year, cw)
            # Archive the table first (each week to its own file) ...
            groups: dict[tuple, list] = {}
            for a in normalise_data(self.data):
                try:
                    key = iso_year_week_for_date(safe_date(a["date"]))
                    groups.setdefault(key, []).append(a)
                except Exception:
                    pass
            saved_file = None
            # also weeks whose loaded entries were all deleted from the table
            weeks = set(groups) | {w for w in map(_week_of_key, self._loaded_week_keys) if w}
            writable = not read_only and self._lock_still_ours()
            for gy, gcw in (sorted(weeks) if writable else []):
                week_entries = groups.get((gy, gcw), [])
                saved_file, _ = write_week_archive(gy, gcw, week_entries, self._loaded_week_keys)
                # archived entries count as loaded, so later edits/deletions
                # reach the archive; recorded week by week (see Save week)
                self._loaded_week_keys = (forget_week(self._loaded_week_keys, (gy, gcw))
                                          + loaded_counter(week_entries))
            if writable and weeks:
                self._undo_stack.clear()   # see save_current_week_button
            self._persist()
            # ... then summarise the selected week from the archive, so it also
            # works for a week that is not loaded in the table
            nxt = week_after(year, cw)
            global skipped_archives
            skipped_archives = []
            week_data = merge_week(load_week_entries(year, cw) + load_week_entries(*nxt),
                                   normalise_data(self.data), self._loaded_week_keys)
            plan = load_next_week_plan(nxt)
            txt  = generate_weekly_text(
                week_data, start.isoformat(), end.isoformat(),
                cw=cw, year=year, next_week_plan=plan or None,
            )
        except Exception as e:
            log.error("weekly: %s", e)
            messagebox.showerror("Generation error", str(e)); return

        if skipped_archives:
            messagebox.showwarning("Unreadable weekly files",
                                   "These weekly files could not be read and are NOT included:\n\n"
                                   + "\n".join(skipped_archives))
        win = tk.Toplevel(self.root)
        win.title(f"Weekly summary – CW{cw:02d}/{year}")
        win.geometry(f"820x{min(440, self.root.winfo_screenheight()-120)}")
        t = tk.Text(win, font=("Consolas", 10), wrap="word")
        t.pack(fill="both", expand=True, padx=10, pady=10)
        t.insert("1.0", txt)

        def copy_all():
            self.root.clipboard_clear()
            self.root.clipboard_append(t.get("1.0", "end"))
            self._status("Weekly summary copied to clipboard.")

        ttk.Button(win, text="📋  Copy to clipboard", command=copy_all).pack(pady=(0, 8))
        if saved_file:
            self._status(f"Weekly archive saved → {saved_file.name}")

    def open_monthly_report(self) -> None:
        """Open file dialog to select and open a previously generated monthly report."""
        import subprocess, os
        # Default to OneDrive monthly_reports folder, fallback to last_io_dir
        _candidates = [
            Path.home() / "OneDrive - eumetsat.int" / "Exostaff Report Generator" / "monthly_reports",
            Path.home() / "OneDrive" / "Exostaff Report Generator" / "monthly_reports",
        ]
        if self.last_io_dir:
            _candidates.append(Path(self.last_io_dir) / "monthly_reports")
        default_dir = next((str(c) for c in _candidates if c.exists()), None)
        if not default_dir and self.last_io_dir:
            _mr = Path(self.last_io_dir) / "monthly_reports"
            _mr.mkdir(exist_ok=True)
            default_dir = str(_mr)
        path = filedialog.askopenfilename(
            title="Open monthly report",
            initialdir=default_dir,
            filetypes=[("Word documents", "*.docx"), ("All files", "*.*")],
        )
        if path:
            try:
                if sys.platform == "win32":
                    os.startfile(path)
                else:
                    subprocess.Popen(["open", path])
                self._status(f"Opened: {Path(path).name}")
            except Exception as e:
                messagebox.showerror("Cannot open file", str(e))

    def monthly(self) -> None:
        if not require_io_dir():
            return
        if not self.template_path:
            messagebox.showerror("Missing template", "Select the Word template first."); return
        try:
            y, m = map(int, self.month_var.get().strip().split("-"))
            if not (2000 <= y <= 2100):
                raise ValueError("year")
            date(y, m, 1)   # month 1..12
        except Exception:
            messagebox.showerror("Input error", "Month must be YYYY-MM (e.g. 2026-09)."); return
        default = f"monthly_activity_report_{y}_{m:02d}.docx"
        # Default save dir: OneDrive monthly_reports or io_dir/monthly_reports
        _candidates_s = [
            Path.home() / "OneDrive - eumetsat.int" / "Exostaff Report Generator" / "monthly_reports",
            Path.home() / "OneDrive" / "Exostaff Report Generator" / "monthly_reports",
        ]
        if self.last_io_dir:
            _candidates_s.append(Path(self.last_io_dir) / "monthly_reports")
        _save_dir = next((str(c) for c in _candidates_s if c.exists()), None)
        if not _save_dir and self.last_io_dir:
            _mr = Path(self.last_io_dir) / "monthly_reports"
            _mr.mkdir(exist_ok=True)
            _save_dir = str(_mr)
        out = filedialog.asksaveasfilename(
            defaultextension=".docx", initialfile=default,
            filetypes=[("Word documents", "*.docx")],
            initialdir=_save_dir,
        )
        if not out:
            return
        hide_empty = bool(self.hide_empty_var.get())

        # Show spinner IMMEDIATELY after file chosen — all heavy work runs inside it
        import threading
        dlg = GeneratingDialog(self.root)
        dlg.grab_set()
        self.root.update()   # force render before blocking work starts

        result = {"error": None, "skip": False}

        def _run():
            try:
                # Log state before generation
                log.warning("monthly: START y=%s m=%s io_root=%s weekly_dir=%s",
                            y, m, get_io_root(), weekly_dir())
                wf_list = list(weekly_dir().glob("week_*_CW*.json"))
                log.warning("monthly: found %d weekly files: %s",
                            len(wf_list), [f.name for f in wf_list])

                # Read archived data for the month
                monthly_data = load_monthly_data_from_weekly_reports(y, m)
                log.warning("monthly: loaded %d entries from archives", len(monthly_data))

                # Table (edited/deleted, not yet saved) wins over the archive
                monthly_data = merge_week(monthly_data, self._table_entries_in_month(y, m),
                                          self._loaded_week_keys)
                result["skipped"] = list(skipped_archives)

                log.warning("monthly: total %d entries after merge", len(monthly_data))

                if not monthly_data:
                    result["skip"] = True
                    return   # dialog closed in finally

                # Check user name consistency
                from docx import Document as _Doc
                _doc = _Doc(self.template_path)
                _template_users = [u for u, _ in get_user_tables(_doc)]
                _config_users   = load_users_from_config()
                _same = lambda u: " ".join(u.split()).casefold()   # as matched in the report
                _tpl_set, _cfg_set = {_same(u) for u in _template_users}, {_same(u) for u in _config_users}
                _missing_tpl    = [u for u in _config_users if _same(u) not in _tpl_set]
                _missing_cfg    = [u for u in _template_users if _same(u) not in _cfg_set]
                _warn = []
                if _missing_tpl:
                    _warn.append(f"In config but missing in template:\n  {', '.join(_missing_tpl)}")
                if _missing_cfg:
                    _warn.append(f"In template but missing in config:\n  {', '.join(_missing_cfg)}")
                result["warn"] = _warn
                result["monthly_data"] = monthly_data

                result["unmapped"] = generate_monthly_docx(
                    self.template_path, monthly_data, y, m, out, hide_empty=hide_empty)
                log.warning("monthly: DONE — weekly files still present: %s",
                            [f.name for f in weekly_dir().glob("week_*_CW*.json")])
            except Exception as exc:
                log.error("monthly: EXCEPTION %s", exc)
                result["error"] = exc
            finally:
                self.root.after(0, dlg.close)

        t = threading.Thread(target=_run, daemon=True)
        # closing the window now would destroy Tk under the worker thread
        self._generating = True
        try:
            t.start()
            self.root.wait_window(dlg)
            t.join(timeout=120)
        finally:
            self._generating = False

        try:
            if result.get("error"):
                raise result["error"]

            if result.get("skip"):
                if not messagebox.askyesno(
                    "No monthly data",
                    "No saved weekly entries found for the selected month.\n\nGenerate an empty report anyway?",
                ):
                    return
                generate_monthly_docx(self.template_path, [], y, m, out, hide_empty=hide_empty)

            if result.get("skipped"):
                messagebox.showwarning(
                    "Unreadable weekly files",
                    "These weekly files could not be read and are NOT included in the report:\n\n"
                    + "\n".join(result["skipped"]),
                )

            if result.get("unmapped"):
                messagebox.showwarning(
                    "Entries not in report",
                    "These entries could not be matched to a task row of the template "
                    "and are NOT included in the report:\n\n"
                    + "\n".join(result["unmapped"][:20])
                    + "\n\nCheck task titles/numbers in config/tasks.txt against the template.",
                )

            if result.get("warn"):
                messagebox.showwarning(
                    "User name mismatch",
                    "Warning — user names differ between config and template:\n\n" +
                    "\n".join(result["warn"]) +
                    "\n\nThe report may have incomplete totals.",
                )

            self._status(f"Monthly report generated → {Path(out).name}")
            messagebox.showinfo("Done", f"Monthly Word report generated:\n{out}")
        except Exception as e:
            log.error("monthly: %s", e)
            if isinstance(e, PermissionError):
                messagebox.showerror("Generation error",
                                     f"Cannot write the report:\n{out}\n\n"
                                     "Is it open in Word? Close it and try again.")
            else:
                messagebox.showerror("Generation error", str(e))

    # -----------------------------------------------------------------------
    # Help
    # -----------------------------------------------------------------------

    def show_writing_guidelines(self) -> None:
        win = tk.Toplevel(self.root)
        win.title("Activity Writing Guidelines")
        win.resizable(True, True)

        hdr = tk.Frame(win, bg=BG_HEADER, height=46)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)
        tk.Label(hdr, text="◈  Activity Writing Guidelines",
                 font=("Segoe UI Semibold", 11, "bold"),
                 bg=BG_HEADER, fg="#ffffff").pack(side="left", padx=14, pady=8)
        tk.Frame(win, bg=ACCENT, height=2).pack(fill="x")

        txt = scrolledtext.ScrolledText(
            win, font=("Segoe UI", 9), wrap="word",
            bg=BG_PANEL, fg=FG_MAIN, padx=20, pady=16,
            relief="flat", borderwidth=0,
        )
        txt.pack(fill="both", expand=True)

        GUIDE = """
ACTIVITY DESCRIPTION GUIDELINES
══════════════════════════════════════════════════════════════

The quality of the monthly Word report depends directly on how
activities are described. These guidelines help keep the report
clean, professional, and free of duplicates.

──────────────────────────────────────────────────────────────
1. USE A TYPE PREFIX
──────────────────────────────────────────────────────────────
Start the description with a short prefix that identifies the
nature of the work. This makes the report scannable at a glance
and helps group related activities.

  DOC:   Document drafting, review, or update
         e.g. "DOC: Updated GSRD VCD with new VM references"

  MTG:   Meeting, teleconference, or workshop attendance
         e.g. "MTG: EPS-Sterna weekly coordination call"

  REV:   Review of a document, design, or test result
         e.g. "REV: Review of MME DAS data package"

  TEST:  Test preparation, execution, or reporting
         e.g. "TEST: S-Band RFCT test specification update"

  PLAN:  Planning, scheduling, or roadmap activities
         e.g. "PLAN: IV&V campaign planning and sequencing"

  TOOLS: Tool development, configuration, or scripting
         e.g. "TOOLS: DOORS module maintenance and update"

  COORD: Coordination with external teams or contractors
         e.g. "COORD: Follow-up with ESA on open RIDs"

──────────────────────────────────────────────────────────────
2. KEEP DESCRIPTIONS GENERAL — NOT DAY-BY-DAY
──────────────────────────────────────────────────────────────
If an activity spans multiple days, use the SAME description
every day. The report will automatically aggregate the effort
and show one entry — not a repetition of identical lines.

  ✓ CORRECT (same text, 3 days):
    "DOC: GSRD VCD update — VM traceability section"
    "DOC: GSRD VCD update — VM traceability section"
    "DOC: GSRD VCD update — VM traceability section"
    → Report shows: 3 PD | DOC: GSRD VCD update…

  ✗ AVOID (minor variations that create duplicates):
    "DOC: Updated VCD chapter 4"
    "DOC: Continued VCD updates"
    "DOC: Finalised VCD chapter 4 modifications"
    → Report shows: 3 separate lines — cluttered and redundant

──────────────────────────────────────────────────────────────
3. BE SPECIFIC ENOUGH TO BE MEANINGFUL
──────────────────────────────────────────────────────────────
The description will appear in the official monthly report sent
to EUMETSAT. It must communicate what was done without requiring
context knowledge.

  ✓ Good: "DOC: Updated GSRD §4.3 Timeliness section for ESA data transfer"
  ✗ Too vague: "Worked on document"
  ✗ Too detailed: "Updated paragraph 4.3.2, line 17, changed 'shall' to 'will',
    reviewed with Bruno, sent for review, awaiting feedback from ESA team"

Aim for one sentence that captures the objective, not the steps.

──────────────────────────────────────────────────────────────
4. NAME THE DOCUMENT OR ARTEFACT
──────────────────────────────────────────────────────────────
Always name the document, system, or artefact you are working
on. Avoid generic references.

  ✓ "DOC: MSRD VCD — added verification references for System RoD"
  ✓ "REV: EPS-Sterna IV&V Test Procedures — EARS acquisition section"
  ✗ "Updated the document"
  ✗ "Reviewed the report"

──────────────────────────────────────────────────────────────
5. ONE DESCRIPTION PER TASK PER DAY
──────────────────────────────────────────────────────────────
Each entry is for one task on one day. If you worked on two
different tasks in the same day, create two separate entries
with effort split between them (e.g. 0.5 PD each).

Do not combine multiple tasks into a single description:
  ✗ "Updated VCD and attended weekly meeting and reviewed test spec"

Instead:
  ✓ Task 2 | 0.5 PD | "DOC: GSRD VCD — VM traceability update"
  ✓ Task 16 | 0.3 PD | "MTG: EPS-Sterna weekly coordination call"
  ✓ Task 7 | 0.2 PD | "REV: S-Band RFCT test specification"

──────────────────────────────────────────────────────────────
6. CONSISTENCY ACROSS TEAM MEMBERS
──────────────────────────────────────────────────────────────
When two people work on the same activity, agree on a common
description. This avoids the report showing the same work twice
with different wording.

  Agreed: "DOC: EPS-Sterna IV&V Test Procedure — EARS acquisition"
  Fabio logs:  Task 8 | 2 PD | (above)
  Bruno logs:  Task 8 | 1 PD | (above)
  → Report shows one clean entry with combined effort.

──────────────────────────────────────────────────────────────
7. QUICK REFERENCE — PREFIX CHEAT SHEET
──────────────────────────────────────────────────────────────

  DOC    Drafting / updating / finalising a document
  REV    Reviewing a document or artefact
  MTG    Meeting / call / workshop
  TEST   Test preparation, execution, or reporting
  PLAN   Planning / scheduling
  TOOLS  Tool or script development / maintenance
  COORD  Coordination / follow-up with external parties
  ANALY  Analysis or study
  PRES   Presentation preparation or delivery
"""
        txt.insert("1.0", GUIDE.strip())
        txt.configure(state="disabled")

        win.update_idletasks()
        sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
        w, h = 700, min(640, sh - 120)
        win.geometry(f"{w}x{h}+{(sw-w)//2}+{max(0,(sh-80-h)//2)}")

    def show_user_guide(self) -> None:
        win = tk.Toplevel(self.root)
        win.title("User Guide")
        win.resizable(True, True)

        # Header
        hdr = tk.Frame(win, bg=BG_HEADER, height=46)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)
        tk.Label(hdr, text="◈  User Guide", font=("Segoe UI Semibold", 11, "bold"),
                 bg=BG_HEADER, fg="#ffffff").pack(side="left", padx=14, pady=8)
        tk.Frame(win, bg=ACCENT, height=2).pack(fill="x")

        # Scrollable text
        txt = scrolledtext.ScrolledText(
            win, font=("Segoe UI", 9), wrap="word",
            bg=BG_PANEL, fg=FG_MAIN, padx=20, pady=16,
            relief="flat", borderwidth=0,
        )
        txt.pack(fill="both", expand=True, padx=0, pady=0)

        GUIDE = """
ACTIVITY REPORT TOOL — USER GUIDE
══════════════════════════════════════════════════════════════

OVERVIEW
--------
This tool helps you log daily work activities, generate weekly
summaries, and produce the monthly Word activity report for the
EPS-Sterna and EPS-Aeolus System Engineering Service.

──────────────────────────────────────────────────────────────
1. FIRST-TIME SETUP
──────────────────────────────────────────────────────────────
Place the Word template file named:
  "EPS-Sterna and EPS-Aeolus System Engineering Service Template.docx"
in the same folder as the executable.

The tool loads it automatically on startup. The header bar
shows "✔  Template loaded" when ready. You can also load it
manually via File → Word template….

Set the Working folder (File → Working folder…) to point
to the shared network folder where weekly archives are stored.
This setting is remembered across sessions; the folder in use
is shown at the bottom right of the window.

──────────────────────────────────────────────────────────────
2. LOGGING ACTIVITIES (daily use)
──────────────────────────────────────────────────────────────
Fill in the form at the top of the window:

  • Date        — DD/MM/YY format. Click 📅 for a calendar picker.
                  Field turns red if the format is invalid.
  • User        — your name (remembered from last session)
  • Type        — Activity / Holiday / Sick Leave
  • Effort (PD) — person-days worked (e.g. 0.5 or 1.0)
                  Warning shown if daily total exceeds 1.0 PD.
  • Task        — select from the list in config/tasks.txt.
                  Choosing the User sets the WP: the WP of that
                  person's tasks in tasks.txt (initials column), e.g.
                  MaB → WP7. Another WP (e.g. SLM) can still be chosen.
  • Description — brief description of what was done.
                  Typing, a list under the field suggests the
                  descriptions already used for the chosen task (by
                  anyone, last 6 months) that contain the words typed,
                  most used first; ↓ in the field shows all of them.
                  ↓/↑ + Enter or a click to use one, Esc to close.
                  Reuse the same words for the same activity: the
                  monthly report then shows it once, not as several
                  similar lines.

Click "💾 Save entry" (Ctrl+S) to add the entry to the table.

To edit: double-click a row, make changes, Save again.
To start a new entry instead: "✚ New entry" (clears the form).
To duplicate: right-click → Duplicate. The entry is copied into the
form as a NEW entry; adjust it and click Save entry to add it.
To delete: select a row and press Delete, or "🗑 Delete selected"
above the table.
To undo: press Ctrl+Z (up to 20 levels).

──────────────────────────────────────────────────────────────
3. WEEKLY SUMMARY
──────────────────────────────────────────────────────────────
At the end of each week:

  1. (Optional) Click "📅 Next-week plan" (row Week) to enter planned
     activities for the coming week. The plan is included
     automatically in the generated summary.
  2. Set the Year and CW (calendar week) in the bottom bar.
  3. Click "📋 Weekly summary" (row "Week" of the bottom bar).
  4. Copy to clipboard and paste into your email/Teams message.

The current week's data is automatically archived to
weekly_reports/ when a new week begins (detected at startup).

To correct entries in a past week:
  1. Set the Year and CW of the week to fix in the bottom bar.
  2. Click "📂 Load week" — archived entries load into the table.
  3. Make your edits (add, modify, delete entries).
  4. Click "💾 Save week" — changes are merged back into the
     archive without overwriting other users' entries.

Note: if you accidentally add an entry from a different week
while editing, Save week will detect it and route each entry
to the correct archive file automatically.

──────────────────────────────────────────────────────────────
4. MONTHLY WORD REPORT
──────────────────────────────────────────────────────────────
At the end of each month:

  1. Make sure all team members have saved their weekly data
     to the shared folder (Scenario A) or exchanged JSON files
     (Scenario B — see section 5).
  2. Choose the month in the row "Month" of the bottom bar (◀ ▶ or the
     list). In the first 10 days of a month the previous one is proposed.
  3. Click "📄 Monthly Word" (row "Month" of the bottom bar).
  4. Choose where to save the output .docx file.
     Tick "Hide empty tasks" to leave out the tasks without activity
     in the month (otherwise they show 0 PD and "No activity...").

The tool reads all weekly archives for that month from the
Working folder and fills the Word template automatically.
You can preview totals first via "📊 Statistics".

Cover-page values (contract, purchase order, WP, Service Level
Manager, EUM Technical Officer) are set with Edit → Report
parameters…. They are saved for everybody in config/report_params.txt;
an empty field keeps the template's text.

Effort over several months: "📈 Task trend" (row Month), View →
Task trend…, or the button at the bottom of the Statistics window. It shows a task × month
table coloured by effort (SLM excluded), with a chart of the task
you click (or of all tasks). Filter by period, user and WP, and
use "Export to Excel" for the table with a ready-made chart.

──────────────────────────────────────────────────────────────
5. TWO USAGE SCENARIOS
──────────────────────────────────────────────────────────────

SCENARIO A — Shared network folder (recommended for teams):
  • The executable and all data live in one shared folder.
  • Only one user can have the tool open at a time (lock file).
  • Set the Working folder (File menu) to the shared folder itself.
  • All users read/write the same weekly_reports/ archive.
  • No manual data exchange needed.
  • Open the tool via launch.bat (sets correct working directory).

SCENARIO B — Local copies + manual sync:
  • Each user has a local copy of the tool and their own data.
  • No lock conflicts — everyone works independently.
  • To consolidate before the monthly report:
      Export: File → Export table (CSV/JSON) → JSON → send to
              the report owner.
      Import: File → Import entries from another user → select
              the received JSON file.
      Duplicate entries are skipped automatically.
  • CSV/XLSX exports (File menu) are for analysis in Excel only.

──────────────────────────────────────────────────────────────
6. IMPORT/EXPORT FOLDER
──────────────────────────────────────────────────────────────
The Working folder setting (File menu) controls where:
  • Weekly archives (weekly_reports/) are read and written
  • Export and Import file dialogs open by default
  • The monthly Word report reads its source data from

Set it once to your shared folder and it is remembered.
If not set, all data is stored in the tool's local folder.

──────────────────────────────────────────────────────────────
7. KEYBOARD SHORTCUTS & MOUSE
──────────────────────────────────────────────────────────────
  Ctrl+S        Save current entry
  Ctrl+Z        Undo last action
  Delete        Delete selected row
  F5            Refresh table
  Double-click  Edit selected row
  Right-click   Context menu (Edit / Duplicate / Delete)
  📅 button     Open date picker calendar

──────────────────────────────────────────────────────────────
8. MULTI-USER LOCK SYSTEM
──────────────────────────────────────────────────────────────
When running from a shared folder, only one user can have the
tool open at a time. If another user has it open, you will see
a warning with their name, PC and when they were last seen.

A running tool refreshes its lock every 5 minutes. A lock that
has not been refreshed for 15 minutes (left after a crash) is
cleared automatically.

Use "🔓 Force Unlock" only if you are certain the other user
is no longer running the tool. If they still are, their tool
detects it within 5 minutes and switches to READ-ONLY: they can
still view data and generate reports, but nothing they do is
written to the shared folder.

──────────────────────────────────────────────────────────────
9. DATA FILES & BACKUPS
──────────────────────────────────────────────────────────────
  activities_current.json   — current unsaved week entries
  activities_current.state.json — entries loaded in the table (so
                              deletions reach the archive even
                              without Save week)
  app_state.json            — UI preferences (user, folders)
  next_week_plan.json       — planned activities for next week
  activity_report.lock      — multi-user lock (auto-managed)
  weekly_reports/           — one JSON file per calendar week
  backups/                  — auto-backup every 10 saves (last 20 kept)
  activity_report.log       — errors and warnings

All files are stored in the Working folder (if set)
or in the tool's local folder. View the log via Help → View log.

──────────────────────────────────────────────────────────────
10. RESET
──────────────────────────────────────────────────────────────
File → Reset clears the current table. Use it only to start
fresh. Entries already saved in the weekly archives are NOT
deleted and still count in the monthly report.

──────────────────────────────────────────────────────────────
11. VERSION & AUTO-UPDATE
──────────────────────────────────────────────────────────────
The current version is shown in the top-right corner of the
header bar (e.g. "v1.1.0").

The tool checks for updates at startup and every 4 hours while
open. It compares its own version with VERSION.txt in the
release folder (the shared OneDrive folder).

If a newer version is available:
  • A popup appears: "New version available vX.X.X"
  • Click "⬇ Update Now" to download automatically
  • The tool downloads the new exe, shows you the exact path
    where it was saved, then closes
  • Reopen the application from that path — it will now run
    the new version

If no Working folder is set yet:
  • Set the Working folder (File menu) — the version check runs
    immediately after, no restart needed

Note: the version shown in the header is the version of the
exe you are currently running. After updating, the header
will show the new version number on next launch.
"""
        txt.insert("1.0", GUIDE.strip())
        txt.configure(state="disabled")

        # Size and centre
        win.update_idletasks()
        sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
        w, h = 680, min(620, sh - 120)
        win.geometry(f"{w}x{h}+{(sw-w)//2}+{max(0,(sh-80-h)//2)}")

    def _open_text_editor(self, filepath: Path, title: str) -> None:
        """Open a simple text editor for a config file."""
        win = tk.Toplevel(self.root)
        win.title(title)
        win.resizable(True, True)
        win.update_idletasks()
        sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
        w, h = 700, min(500, sh - 120)
        win.geometry(f"{w}x{h}+{(sw-w)//2}+{max(0,(sh-80-h)//2)}")

        # Header
        hdr = tk.Frame(win, bg=BG_HEADER, height=40)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)
        tk.Label(hdr, text=f"◈  {title}", font=("Segoe UI Semibold", 10, "bold"),
                 bg=BG_HEADER, fg="#ffffff").pack(side="left", padx=14, pady=8)
        tk.Frame(win, bg=ACCENT, height=2).pack(fill="x")

        txt = scrolledtext.ScrolledText(win, font=("Consolas", 9), wrap="none",
                                         bg=BG_ENTRY, fg=FG_MAIN, padx=10, pady=10)
        txt.pack(fill="both", expand=True)
        if filepath.exists():
            txt.insert("1.0", read_config_text(filepath))

        btn_frame = tk.Frame(win, bg=BG_PANEL)
        btn_frame.pack(fill="x", pady=6)

        def save_and_reload():
            if read_only or not self._lock_still_ours():
                messagebox.showwarning("Read-only", READ_ONLY_MSG, parent=win)
                return
            try:
                filepath.write_text(txt.get("1.0", "end-1c"), encoding="utf-8")   # Tk adds a trailing newline
                self.users, self.tasks = reload_config()
                reload_holidays()
                self._update_combos()
                self._status(f"Config saved and reloaded — {len(self.users)} users, {len(self.tasks)} tasks, "
                             f"{len(_holidays)} holidays")
                win.destroy()
                if filepath == holidays_file() and holiday_lines_ignored:
                    self._warn_ignored_holidays()
            except Exception as e:
                messagebox.showerror("Save error", str(e), parent=win)

        ttk.Button(btn_frame, text="💾  Save & Reload", command=save_and_reload,
                   style="Accent.TButton").pack(side="left", padx=12)
        ttk.Button(btn_frame, text="✖  Cancel", command=win.destroy).pack(side="left", padx=4)

    def _update_combos(self) -> None:
        """Refresh user and task dropdowns from current self.users/self.tasks."""
        if hasattr(self, "user_cb"):
            self.user_cb["values"] = self.users
            # an entry being edited keeps its user even if not in users.txt
            if self.users and self.user_var.get() not in self.users and self.edit_index is None:
                self.user_var.set(
                    self.last_user if self.last_user in self.users else self.users[0]
                )
        if hasattr(self, "wp_cb"):
            self._populate_wp_cb(keep=True)

    def reload_config_from_files(self) -> None:
        """Reload users, tasks and holidays from config files and refresh UI."""
        if not require_io_dir():
            return
        try:
            self.users, self.tasks = reload_config()
            reload_holidays()
            # Update user combobox
            if hasattr(self, "user_cb"):
                self.user_cb["values"] = self.users
                cur = self.user_var.get()
                if self.users and cur not in self.users and self.edit_index is None:
                    self.user_var.set(self.last_user if self.last_user in self.users else self.users[0])
            # Update WP and task comboboxes
            if hasattr(self, "wp_cb"):
                self._populate_wp_cb(keep=True)
            self._status(
                f"Config reloaded — {len(self.users)} users, "
                f"{len(self.tasks)} tasks, {len(_holidays)} holidays"
            )
            messagebox.showinfo("Config reloaded",
                f"Users: {len(self.users)}\n"
                f"Tasks: {len(self.tasks)}\n"
                f"Holidays: {len(_holidays)}"
                + (f" (by year: {', '.join(f'{y}: {n}' for y, n in sorted(Counter(d.year for d in _holidays).items()))})"
                   if _holidays else "") + "\n\n"
                "Dropdowns updated.")
            if holiday_lines_ignored:
                self._warn_ignored_holidays()
        except Exception as e:
            messagebox.showerror("Config error", str(e))

    def open_report_params(self) -> None:
        if not require_io_dir():
            return
        ReportParamsDialog(self.root, self.template_path, can_write=self._lock_still_ours)

    def open_users_config(self) -> None:
        if not require_io_dir():
            return
        create_default_config()
        self._open_text_editor(users_file(), "Edit Users — config/users.txt")

    def open_tasks_config(self) -> None:
        if not require_io_dir():
            return
        create_default_config()
        self._open_text_editor(tasks_file(), "Edit Tasks — config/tasks.txt")

    def _warn_ignored_holidays(self) -> None:
        shown = holiday_lines_ignored[:15]
        messagebox.showwarning(
            "Holidays not understood",
            f"{len(holiday_lines_ignored)} line(s) of holidays.txt were not understood and are ignored:\n\n"
            + "\n".join(shown) + ("\n…" if len(holiday_lines_ignored) > len(shown) else "")
            + "\n\nWrite them as 2027-12-25 | Christmas Day, or as \"Friday, 25 December  Christmas Day\" "
              "under a line # 2027 giving the year.")

    def open_holidays_config(self) -> None:
        if not require_io_dir():
            return
        create_default_config()
        self._open_text_editor(holidays_file(), "Edit Holidays — config/holidays.txt")

    def view_log(self) -> None:
        win = tk.Toplevel(self.root)
        win.title("Application Log")
        win.geometry(f"900x{min(500, self.root.winfo_screenheight()-120)}")
        txt = scrolledtext.ScrolledText(win, font=("Consolas", 9), wrap="none")
        txt.pack(fill="both", expand=True, padx=8, pady=8)
        log_path = log_file()
        if log_path.exists():
            txt.insert("1.0", log_path.read_text(encoding="utf-8", errors="replace"))
        else:
            txt.insert("1.0", "(Log file not found — no warnings or errors recorded yet.)")
        txt.configure(state="disabled")
        ttk.Button(win, text="Refresh",
                   command=lambda: [
                       txt.configure(state="normal"),
                       txt.delete("1.0", "end"),
                       txt.insert("1.0", log_file().read_text(encoding="utf-8", errors="replace") if log_file().exists() else "(empty)"),
                       txt.configure(state="disabled"),
                   ]).pack(pady=(0, 8))

    def _periodic_update_check(self) -> None:
        latest, available = check_version()
        if available and latest != getattr(self, "_notified_version", None):
            self._show_update_notice(latest, APP_VERSION)
        self.root.after(UPDATE_CHECK_MS, self._periodic_update_check)

    def _show_update_notice(self, latest: str, current: str) -> None:
        """Show update dialog with auto-update button."""
        self._notified_version = latest
        import threading
        win = tk.Toplevel(self.root)
        win.title("Update available")
        win.resizable(False, False)
        win.attributes("-topmost", True)
        win.configure(bg=BG_PANEL)
        w, h = 460, 240
        sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
        win.geometry(f"{w}x{h}+{(sw-w)//2}+{max(0,(sh-80-h)//2)}")

        tk.Frame(win, bg=ACCENT, height=3).pack(fill="x")
        tk.Label(win, text="🔔  New version available",
                 font=("Segoe UI", 11, "bold"), bg=BG_PANEL, fg=ACCENT).pack(pady=(16, 4))
        tk.Label(win,
                 text=f"Your version:   {current}\nLatest version: {latest}",
                 font=("Consolas", 10), bg=BG_PANEL, fg=FG_MAIN, justify="left").pack(pady=(0, 6))

        status_var = tk.StringVar(value="Click 'Update Now' to download it. The application then "
                                        "closes — reopen it to use the new version.")
        tk.Label(win, textvariable=status_var,
                 font=("Segoe UI", 8), bg=BG_PANEL, fg=FG_DIM,
                 wraplength=400, justify="center").pack(pady=(0, 8))

        btn_frame = tk.Frame(win, bg=BG_PANEL)
        btn_frame.pack()

        def do_update():
            if self._form_dirty() and not messagebox.askyesno(
                    "Unsaved changes",
                    "The form has unsaved changes. The application closes after the "
                    "update and they will be lost.\n\nUpdate anyway?", parent=win):
                return
            btn_update.configure(state="disabled")
            btn_later.configure(state="disabled")
            status_var.set("Downloading… please wait.")
            win.update()

            def _run():
                try:
                    ok, msg = auto_update(
                        on_progress=lambda m: self.root.after(0, lambda: status_var.set(m))
                    )
                except Exception as exc:   # never leave the dialog stuck
                    log.error("auto_update: %s", exc)
                    ok, msg = False, str(exc)
                if ok and msg.startswith("ok_close:"):
                    exe_path = msg.split(":", 1)[1]
                    exe_dir  = str(Path(exe_path).parent)
                    renamed = Path(exe_path).name != Path(sys.executable).name
                    def _finish(p=exe_path, d=exe_dir):
                        messagebox.showinfo(
                            "Update ready",
                            f"New version downloaded successfully!\n\n"
                            f"Saved to:\n{p}\n\n"
                            + (f"It replaces {Path(sys.executable).name}, which is removed: "
                               f"if you start the tool from a shortcut, point it to the new "
                               f"file.\n\n" if renamed else "")
                            + f"The application will now close.\n"
                            f"Reopen it from:\n{d}",
                            parent=win,
                        )
                        self._shutdown()   # unsaved form already confirmed in do_update
                    self.root.after(0, _finish)
                elif not ok:
                    self.root.after(0, lambda: [
                        status_var.set(f"Update failed:\n{msg}"),
                        btn_later.configure(state="normal"),
                    ])

            threading.Thread(target=_run, daemon=True).start()

        btn_update = ttk.Button(btn_frame, text="⬇  Update Now",
                                command=do_update, style="Accent.TButton", width=16)
        btn_update.pack(side="left", padx=(0, 8))

        btn_later = ttk.Button(btn_frame, text="Later",
                               command=win.destroy, width=10)
        btn_later.pack(side="left")

        tk.Frame(win, bg=ACCENT, height=3).pack(fill="x", side="bottom")

    def _about(self) -> None:
        messagebox.showinfo(
            "About",
            f"{APP_TITLE}  v{APP_VERSION}\n\n"
            "A tool for logging daily activities and generating\n"
            "weekly summaries and monthly Word activity reports\n"
            "for the EPS-Sterna and EPS-Aeolus programmes.\n\n"
            "EUMETSAT — System Engineering Service",
        )


# ---------------------------------------------------------------------------

if __name__ == "__main__":
    root = tk.Tk()
    app  = App(root)
    root.mainloop()