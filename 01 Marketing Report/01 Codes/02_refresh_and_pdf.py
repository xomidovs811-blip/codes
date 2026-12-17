# -*- coding: utf-8 -*-
r"""
Step 2 of the Marketing Report: update the latest Excel report and save it as PDF.

  1. Finds the LAST (newest) Excel file in
         D:\audit automation\01 Marketing Report\02 Reports
  2. Makes a COPY of it with TODAY's date, e.g.
         "Записы Кол центр за 16-12-2026.xlsx" -> "Записы Кол центр за 17-12-2026.xlsx"
     (the old file stays in the folder as the archive of its day; if today's file
     already exists - the script runs twice a day - that file is used again)
     and opens it in Excel, with editing allowed
     ("Разрешить редактирование" - the Protected View / "blocked file" mark
     is removed automatically).
  3. Writes TODAY's date into the "Дата" field (the cell to the right of
     the "Дата" label at the top of the report).
  4. Data -> Refresh All, and waits until every query / connection / pivot
     table has finished refreshing and Excel has finished calculating.
  5. Saves the file.
  6. Makes a LANDSCAPE PDF of only the "Таблица" sheet (only the area with
     data - no empty cells, no other sheets), the whole table on one page, in
         D:\audit automation\01 Marketing Report\03 PDF
     named like today's report: "Записы Кол центр за 17-12-2026.pdf"
     (one PDF per day - the older PDFs stay as the archive)
  7. Closes the file and Excel.

The page settings used for the PDF are NOT saved into the Excel file.

Needs: Windows, Microsoft Excel, Python 3 and the "pywin32" package
       (installed automatically if it is missing).

Command line options (all optional):
  --file PATH        use this Excel file instead of the newest one
  --date DD.MM.YYYY  report date to write into "Дата" (default: today)
  --no-rename        do not make a dated copy, update the newest file itself
  --no-date          do not change the "Дата" field
  --no-refresh       do not refresh, only make the PDF
  --no-pdf           only update and save, no PDF
  --show             show the Excel window while working (default)
  --hidden           Excel works hidden
  --one-by-one       refresh the connections one by one (to find a problem)
  --no-pause         do not wait for Enter at the end (for Task Scheduler)
"""

import argparse
import os
import re
import shutil
import subprocess
import sys
import threading
import time
import traceback
from datetime import date, datetime, timedelta

# ========================= SETTINGS =========================
REPORTS_DIR = r"D:\audit automation\01 Marketing Report\02 Reports"
PDF_DIR = r"D:\audit automation\01 Marketing Report\03 PDF"

# Which files count as reports
REPORT_EXTENSIONS = (".xlsx", ".xlsm", ".xlsb", ".xls")

# Report date = today minus this many days (0 = today, 1 = yesterday)
REPORT_DAYS_BACK = 0
DATE_FORMAT = "%d.%m.%Y"                 # 16.12.2026

# The "Дата" field: the script finds the cell with this text and writes the
# date into the cell to the right of it.
DATE_LABEL = "Дата"
# Or give the exact cell, e.g. "C2" or "Отчет!C2". Empty = find it by DATE_LABEL.
DATE_CELL = ""

# True = make a copy of the newest Excel file with the report date in its name
#        ("... за 16-12-2026.xlsx" -> new file "... за 17-12-2026.xlsx") and update
#        the copy. The older files are kept untouched as the daily archive.
RENAME_REPORT = True

# File name (Excel and PDF) when the name has NO date in it yet:
# {name} = file name without extension, {date} = report date.
# If the name already has a date (like "за 15-12-2026"), that date is
# replaced with the report date instead.
PDF_NAME_TEMPLATE = "{name} {date}"

# Which sheets go into the PDF (if none of them is found, the sheet with the
# "Дата" field is used).
#   ["Таблица"]            = only this sheet
#   ["Таблица", "Итоги"]   = these sheets, in the workbook's order
#   []                     = the sheet with the "Дата" field
PDF_SHEETS = ["Таблица"]

# True  = PDF shows only the area with data (the table, as on screen)
# False = use the sheet's own print area / everything Excel would print
PDF_ONLY_TABLE = True

# How to fit the table on the landscape page:
#   "page"  = the whole table on ONE page (best for Telegram / phone - a PDF
#             stays sharp when you zoom in)
#   "auto"  = one page if it stays readable on paper, otherwise fit the width
#             and continue on more pages
#   "width" = always fit the width only (as many pages tall as needed)
PDF_FIT = "page"

PAPER_SIZE = 9          # 9 = A4, 8 = A3
MARGIN_CM = 0.7         # page margins in centimetres

# Give up waiting for the refresh after this many minutes (all connections together)
REFRESH_TIMEOUT_MINUTES = 30

# How to refresh:
#   "all"        = like pressing Data -> Refresh All yourself (recommended)
#   "one_by_one" = each connection separately, one after another (slower; only
#                  to find out which connection is the problem)
REFRESH_MODE = "all"

# True  = if a data connection fails to refresh, stop (no PDF with old data is made)
# False = only write a warning and continue
STOP_IF_CONNECTION_FAILS = True

# True = allow macros in the report (only if the report needs them)
ENABLE_MACROS = False

# True  = Excel window is shown while the script works - Excel then works exactly
#         like when you do it by hand (recommended: Power Query can get stuck in a
#         hidden Excel). Do not close that window - the script closes it at the end.
# False = Excel works hidden. If it gets stuck, the script shows it after
#         QUESTION_WINDOW_AFTER_SECONDS so you can see / answer its question.
SHOW_EXCEL = True
QUESTION_WINDOW_AFTER_SECONDS = 60

# True = wait for Enter at the end (useful when you double-click the script)
PAUSE_AT_END = True
# All log files go into this folder
LOG_DIR = r"D:\audit automation\01 Marketing Report\01 Codes\00_Logs"
# ============================================================

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

def _resolve_log_dir(wanted):
    """Use LOG_DIR; if it cannot be created, use a 00_Logs folder next to the script."""
    for d in (wanted, os.path.join(SCRIPT_DIR, "00_Logs")):
        if d and os.path.isabs(d):
            try:
                os.makedirs(d, exist_ok=True)
                return d
            except OSError:
                pass
    return SCRIPT_DIR


LOG_DIR = _resolve_log_dir(LOG_DIR)
LOG_FILE = os.path.join(LOG_DIR, "refresh_pdf_log.txt")
MAX_LOG_SIZE_MB = 5

# Excel constants
XL_LANDSCAPE = 2
XL_SHEET_VISIBLE = -1
XL_SHEET_HIDDEN = 0
XL_CALC_DONE = 0
XL_TYPE_PDF = 0
XL_QUALITY_STANDARD = 0
XL_CONN_OLEDB = 1
XL_CONN_ODBC = 2
XL_VALUES = -4163
XL_WHOLE = 1
XL_PART = 2
XL_BY_ROWS = 1
XL_BY_COLUMNS = 2
XL_NEXT = 1
XL_PREVIOUS = 2
MSO_SECURITY_LOW = 1            # macros allowed
MSO_SECURITY_FORCE_DISABLE = 3  # macros off, no questions

CM_TO_POINTS = 28.3465
PAPER_CM = {9: (29.7, 21.0), 8: (42.0, 29.7)}   # landscape width x height
# "auto" fit: put the table on one page if that shrinks it no more than this
AUTO_ONE_PAGE_MAX_PAGES = 1.6

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass


# ----------------------------------------------------------------- logging --
def rotate_log():
    try:
        if os.path.getsize(LOG_FILE) > MAX_LOG_SIZE_MB * 1024 * 1024:
            old = os.path.join(LOG_DIR, "refresh_pdf_log.old.txt")
            if os.path.exists(old):
                os.remove(old)
            os.rename(LOG_FILE, old)
    except OSError:
        pass


def log(message):
    line = f"{datetime.now():%Y-%m-%d %H:%M:%S}  {message}"
    print(line, flush=True)
    try:
        with open(LOG_FILE, "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except OSError:
        pass


# ------------------------------------------------------------ file helpers --
# A date inside a file name: 15-12-2026, 15.12.2026, 15_12_2026, 15 12 2026
_DATE_IN_NAME = re.compile(r"(?<!\d)(\d{1,2})([.\-_ ])(\d{1,2})\2(\d{4})(?!\d)")


def date_from_name(file_name):
    """The last valid date written in a file name, or None."""
    found = None
    for m in _DATE_IN_NAME.finditer(file_name):
        try:
            found = date(int(m.group(4)), int(m.group(3)), int(m.group(1)))
        except ValueError:
            pass
    return found


def find_last_report(folder):
    """The newest Excel report: the latest date in the file name,
    or - for files without a date in the name - the latest 'Date modified'."""
    candidates = []
    for name in os.listdir(folder):
        path = os.path.join(folder, name)
        if (name.lower().endswith(REPORT_EXTENSIONS)
                and not name.startswith("~$")          # Excel's temporary lock files
                and os.path.isfile(path)):
            candidates.append(path)
    if not candidates:
        return None
    return max(candidates, key=lambda p: (date_from_name(os.path.basename(p)) or date.min,
                                          os.path.getmtime(p)))


def unblock_file(path):
    """Remove the 'downloaded from another computer' mark, which makes Excel
    open the file in Protected View ('Разрешить редактирование')."""
    try:
        os.remove(path + ":Zone.Identifier")
        log("   Removed the 'blocked file' mark (Protected View).")
    except OSError:
        pass


def name_with_date(name, report_date):
    """'Записы Кол центр за 15-12-2026' + 16.12.2026 -> 'Записы Кол центр за 16-12-2026'
    (a name without a date gets the date added at the end)."""
    matches = [m for m in _DATE_IN_NAME.finditer(name) if date_from_name(m.group(0))]
    if matches:
        m = matches[-1]
        sep = m.group(2)
        new_date = sep.join([f"{report_date.day:02d}", f"{report_date.month:02d}",
                             str(report_date.year)])
        new_name = name[:m.start()] + new_date + name[m.end():]
    else:
        new_name = PDF_NAME_TEMPLATE.format(name=name, date=report_date.strftime(DATE_FORMAT))
    return "".join("_" if c in '<>:"/\\|?*' else c for c in new_name).strip(" .")


def pdf_path_for(report_path, report_date):
    name = os.path.splitext(os.path.basename(report_path))[0].strip()
    return os.path.join(PDF_DIR, name_with_date(name, report_date) + ".pdf")


def copy_to_report_date(report_path, report_date):
    """Today's report file: a COPY of the newest report, named with the report
    date. The newest report itself is not changed (it is the archive of its day).
    Returns the path of the file to update."""
    folder = os.path.dirname(report_path)
    name, ext = os.path.splitext(os.path.basename(report_path))
    new_path = os.path.join(folder, name_with_date(name.strip(), report_date) + ext)
    if os.path.normcase(new_path) == os.path.normcase(report_path):
        log("   Today's report file already exists - updating it again.")
        return report_path
    if os.path.exists(new_path):
        log(f"   Today's report file already exists - updating it again: {os.path.basename(new_path)}")
        return new_path
    tmp = new_path + ".copying"
    try:
        shutil.copyfile(report_path, tmp)
        os.replace(tmp, new_path)
    except OSError as e:
        try:
            os.remove(tmp)
        except OSError:
            pass
        raise RuntimeError(f"cannot make today's copy of the report: {e}")
    log(f"   New file for today: {os.path.basename(new_path)}")
    log(f"   (kept as archive: {os.path.basename(report_path)})")
    return new_path


def is_file_locked(path):
    """True if another program (Excel of another user, etc.) holds the file open."""
    try:
        with open(path, "r+b"):
            return False
    except PermissionError:
        return True
    except OSError:
        return False


def excel_processes():
    """PIDs of all running EXCEL.EXE processes."""
    try:
        out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq EXCEL.EXE", "/FO", "CSV", "/NH"],
                             capture_output=True, text=True, timeout=30,
                             # tasklist prints in the console code page (cp866), not UTF-8
                             encoding="oem" if os.name == "nt" else None,
                             errors="replace").stdout or ""
    except (OSError, subprocess.TimeoutExpired, ValueError):
        return []
    pids = []
    for line in out.splitlines():
        parts = [x.strip('"') for x in line.split('","')]
        if len(parts) > 1 and parts[0].lower() == "excel.exe" and parts[1].isdigit():
            pids.append(int(parts[1]))
    return pids


def has_visible_window(pid):
    """True if the process shows a window on screen (= an Excel you use yourself)."""
    try:
        import win32gui
        import win32process
    except ImportError:
        return True          # cannot check - treat as yours, do not touch it
    found = []

    def callback(hwnd, _):
        try:
            if (win32gui.IsWindowVisible(hwnd)
                    and win32process.GetWindowThreadProcessId(hwnd)[1] == pid):
                found.append(hwnd)
        except Exception:
            pass
        return True

    try:
        win32gui.EnumWindows(callback, None)
    except Exception:
        return True
    return bool(found)


def owner_files(path):
    """Excel's '~$...' lock files that show "file is used by <name>"."""
    folder, name = os.path.split(path)
    return [os.path.join(folder, "~$" + name[2:]), os.path.join(folder, "~$" + name)]


def free_locked_file(path):
    """The report is locked. If the lock comes from a HIDDEN Excel left over from
    an earlier (stuck / crashed) run, close that Excel. Excel windows you have
    open on screen are never touched. Returns True if the file is free now."""
    hidden = [pid for pid in excel_processes() if not has_visible_window(pid)]
    if hidden:
        log(f"   Found {len(hidden)} hidden Excel left over from an earlier run - closing it.")
        for pid in hidden:
            try:
                os.kill(pid, 9)
            except OSError:
                pass
        time.sleep(3)
    if is_file_locked(path):
        return False
    for owner in owner_files(path):           # stale "used by" note
        try:
            if os.path.exists(owner):
                os.remove(owner)
        except OSError:
            pass
    return True


def excel_serial(d):
    """Date as Excel's day number (avoids any time-zone shift when writing)."""
    return (d - date(1899, 12, 30)).days


# ------------------------------------------------------------- COM helpers --
def com_retry(action, tries=30, wait=1.0):
    """Excel rejects calls while it is busy ('Call was rejected by callee').
    Wait a moment and try again."""
    import pywintypes
    busy_codes = (-2147418111, -2147417846)   # RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER
    for attempt in range(tries):
        try:
            return action()
        except pywintypes.com_error as e:
            if e.hresult in busy_codes and attempt < tries - 1:
                time.sleep(wait)
                continue
            raise


def com_message(e):
    """Readable text from a COM error."""
    try:
        details = e.excepinfo[2] if e.excepinfo else None
        return details or e.strerror or str(e)
    except Exception:
        return str(e)


class Excel:
    """Hidden, separate Excel instance that is always closed at the end,
    so it does not touch Excel windows you have open yourself."""

    def __init__(self):
        import pythoncom
        import win32com.client
        pythoncom.CoInitialize()
        self.app = win32com.client.DispatchEx("Excel.Application")
        self.pid = None
        self.hwnd = None
        try:
            import win32process
            self.hwnd = self.app.Hwnd
            self.pid = win32process.GetWindowThreadProcessId(self.hwnd)[1]
        except Exception:
            pass
        app = self.app
        app.Visible = bool(SHOW_EXCEL)
        app.DisplayAlerts = False
        app.AskToUpdateLinks = False
        app.ScreenUpdating = bool(SHOW_EXCEL)
        app.AutomationSecurity = MSO_SECURITY_LOW if ENABLE_MACROS else MSO_SECURITY_FORCE_DISABLE
        if SHOW_EXCEL:
            try:
                app.WindowState = -4140      # minimized - visible in the taskbar, not in the way
            except Exception:
                pass

    def describe(self):
        """'Excel 16.0, 64-bit' - 32-bit Excel can run out of memory on big queries."""
        try:
            bits = "32-bit" if "(x86)" in str(self.app.Path) else "64-bit"
            return f"Excel {self.app.Version}, {bits}"
        except Exception:
            return "Excel"

    def quit(self):
        try:
            self.app.Quit()
        except Exception:
            pass
        self.app = None
        if self.pid:  # make sure no hidden EXCEL.EXE stays in memory
            time.sleep(3)
            try:
                os.kill(self.pid, 9)
            except OSError:
                pass  # already closed - good
        try:
            import pythoncom
            pythoncom.CoUninitialize()
        except Exception:
            pass


# What Excel is busy with right now (shown by the watchdog's "still ..." lines)
CURRENT_TASK = {"name": ""}


class Watchdog:
    """Watches Excel while it works (from a separate thread, without COM).

    * every minute it writes "still working ..." so you know it is alive
    * if Excel is stuck on a question window (login, privacy levels, ...),
      it shows that window and the Excel window on screen so you can answer
    * after REFRESH_TIMEOUT_MINUTES it closes Excel, so the script never
      hangs forever
    """

    def __init__(self, excel, what):
        self.excel = excel
        self.what = what
        self.stop_event = threading.Event()
        self.timed_out = False
        self.thread = threading.Thread(target=self._run, daemon=True)

    def __enter__(self):
        self.thread.start()
        return self

    def __exit__(self, *exc):
        self.stop_event.set()
        self.thread.join(timeout=5)
        return False

    def _excel_windows(self):
        """Visible windows of our Excel, except its main window: question windows."""
        try:
            import win32gui
            import win32process
        except ImportError:
            return []
        found = []

        def callback(hwnd, _):
            try:
                if (hwnd != self.excel.hwnd and win32gui.IsWindowVisible(hwnd)
                        and win32process.GetWindowThreadProcessId(hwnd)[1] == self.excel.pid):
                    title = win32gui.GetWindowText(hwnd).strip()
                    if title:
                        found.append((hwnd, title))
            except Exception:
                pass
            return True

        try:
            win32gui.EnumWindows(callback, None)
        except Exception:
            pass
        return found

    def _show(self, hwnd):
        try:
            import win32gui
            win32gui.ShowWindow(hwnd, 5)          # SW_SHOW
            win32gui.ShowWindow(hwnd, 9)          # SW_RESTORE
            win32gui.SetForegroundWindow(hwnd)
        except Exception:
            pass

    def _run(self):
        started = time.time()
        shown = False
        last_note = 0
        while not self.stop_event.wait(5):
            waited = time.time() - started
            if waited - last_note >= 60 and REFRESH_MODE == "one_by_one":
                last_note = waited
                busy = CURRENT_TASK["name"]
                log(f"   ... still {self.what}" + (f" '{busy}'" if busy else "")
                    + f" ({waited / 60:.0f} min)")

            if not shown and waited >= QUESTION_WINDOW_AFTER_SECONDS:
                shown = True
                windows = self._excel_windows()
                if windows:
                    titles = ", ".join(f"'{t}'" for _h, t in windows)
                    log(f"   Excel shows a window: {titles}")
                # A hidden Excel also hides its question windows - show Excel on screen
                if not SHOW_EXCEL and self.excel.hwnd:
                    log("   >>> Excel is now shown on screen. If it asks a question (login,")
                    log("   >>> privacy level, OK), answer it - the script then continues.")
                    log("   >>> If there is no question, Excel is still working - just wait.")
                    self._show(self.excel.hwnd)
                for hwnd, _t in windows:
                    self._show(hwnd)

            if waited > REFRESH_TIMEOUT_MINUTES * 60:
                self.timed_out = True
                log(f"   Excel did not finish in {REFRESH_TIMEOUT_MINUTES} min - closing Excel.")
                if self.excel.pid:
                    try:
                        os.kill(self.excel.pid, 9)
                    except OSError:
                        pass
                return


# --------------------------------------------------------- open / refresh --
def open_workbook(app, path):
    wb = com_retry(lambda: app.Workbooks.Open(
        path, UpdateLinks=0, ReadOnly=False, IgnoreReadOnlyRecommended=True,
        Notify=False, AddToMru=False))

    # If Excel still opened it in Protected View - press "Разрешить редактирование"
    try:
        if app.ProtectedViewWindows.Count > 0:
            wb = app.ProtectedViewWindows(1).Edit()
            log("   Protected View: editing enabled.")
    except Exception:
        pass

    if wb.ReadOnly:
        wb.Close(SaveChanges=False)
        raise RuntimeError("the file opened READ-ONLY (is it open on another computer?). "
                           "Close it everywhere and run again.")
    return wb


# COM errors that mean Excel itself is gone (closed, crashed, killed)
EXCEL_GONE = (-2147023170,   # 0x800706BE  remote procedure call failed
              -2147023174,   # 0x800706BA  RPC server is unavailable
              -2147417848)   # 0x80010108  object disconnected from its clients


def connection_list(wb):
    """Every data connection: (name, connection, OLEDB/ODBC part or None)."""
    result = []
    for i in range(1, wb.Connections.Count + 1):
        conn = wb.Connections(i)
        part = None
        try:
            if conn.Type == XL_CONN_OLEDB:
                part = conn.OLEDBConnection
            elif conn.Type == XL_CONN_ODBC:
                part = conn.ODBCConnection
        except Exception:
            part = None
        result.append((conn.Name, conn, part))
    return result


def refresh_workbook(app, wb):
    if REFRESH_MODE == "one_by_one":
        return refresh_one_by_one(app, wb)
    return refresh_all(app, wb)


def _check_excel_alive(e, what):
    if e.hresult in EXCEL_GONE:
        raise RuntimeError(f"Excel was closed (or crashed) while {what}. Do not close the "
                           "Excel window while the script works. If nobody closed it, Excel "
                           "probably ran out of memory - see the Excel version line above.")


def _refresh_dates(conns):
    dates = {}
    for name, _conn, part in conns:
        try:
            r = part.RefreshDate
            dates[name] = datetime(r.year, r.month, r.day, r.hour, r.minute, r.second)
        except Exception:
            dates[name] = None
    return dates


def _finish_refresh(app, wb):
    """Pivot tables (they use the refreshed data) and final calculation."""
    CURRENT_TASK["name"] = "pivot tables"
    pivots = 0
    try:
        count = wb.PivotCaches().Count
    except Exception:
        count = 0
    for i in range(1, count + 1):
        try:
            com_retry(lambda: wb.PivotCaches(i).Refresh())
            pivots += 1
        except Exception:
            pass
    if pivots:
        log(f"   Pivot tables refreshed: {pivots}")
    CURRENT_TASK["name"] = "calculation"
    for _ in range(600):
        try:
            if com_retry(lambda: app.CalculationState) == XL_CALC_DONE:
                break
        except Exception:
            break
        time.sleep(1)
    try:
        com_retry(lambda: app.Calculate())
    except Exception:
        pass
    CURRENT_TASK["name"] = ""


def refresh_all(app, wb):
    """Exactly like pressing Data -> Refresh All: queries run in the background
    as usual, the script waits until every one of them is finished."""
    import pywintypes
    conns = connection_list(wb)
    log(f"   Data connections found: {len(conns)}")
    skipped = []
    for name, conn, _part in conns:
        try:
            if not conn.RefreshWithRefreshAll:
                skipped.append(name)
        except Exception:
            pass
    if skipped:
        log(f"   Not part of Refresh All (set in Excel): {', '.join(skipped)}")
    conns = [c for c in conns if c[0] not in skipped]
    before = _refresh_dates(conns)
    started = datetime.now()
    t0 = time.time()
    deadline = t0 + REFRESH_TIMEOUT_MINUTES * 60

    log("   Refresh All ...")
    CURRENT_TASK["name"] = "Refresh All"
    try:
        com_retry(lambda: wb.RefreshAll())
    except pywintypes.com_error as e:
        _check_excel_alive(e, "starting Refresh All")
        raise

    # Wait: no connection refreshing and calculation done, twice in a row
    idle_in_row = 0
    last_note = time.time()
    time.sleep(3)
    while True:
        try:
            busy = [name for name, _c, part in conns
                    if part is not None and com_retry(lambda: part.Refreshing)]
            calculating = com_retry(lambda: app.CalculationState) != XL_CALC_DONE
        except pywintypes.com_error as e:
            _check_excel_alive(e, "refreshing")
            raise
        if busy:
            CURRENT_TASK["name"] = ", ".join(busy)
        idle_in_row = idle_in_row + 1 if not busy and not calculating else 0
        if idle_in_row >= 2:
            break
        if time.time() - last_note >= 60:
            last_note = time.time()
            log(f"   ... {len(busy)} of {len(conns)} still refreshing: {', '.join(busy) or 'calculation'}"
                f" ({(time.time() - t0) / 60:.0f} min)")
        if time.time() > deadline:
            raise TimeoutError(f"refresh did not finish in {REFRESH_TIMEOUT_MINUTES} min "
                               f"(still busy: {', '.join(busy) or 'calculation'})")
        time.sleep(2)

    _finish_refresh(app, wb)
    log(f"   Refresh finished in {time.time() - t0:.0f} s.")

    # Which connections did NOT get a new refresh time (= failed)?
    after = _refresh_dates(conns)
    failed = []
    for name, _c, part in conns:
        new = after.get(name)
        if part is None or new is None:
            continue
        if new < started - timedelta(minutes=1) or new == before.get(name):
            failed.append(name)
    # Only a warning: some connections (e.g. "connection only" queries) do not
    # update their refresh time even when everything is fine.
    for name in failed:
        log(f"   WARNING: '{name}' shows no new refresh time (last {after[name]:%d.%m.%Y %H:%M}) "
            "- check this query in Excel if the report looks wrong.")


def refresh_one_by_one(app, wb):
    """Refresh every data connection ONE BY ONE (so the log shows which one is
    slow or fails), then the pivot tables, then recalculate."""
    import pywintypes
    conns = connection_list(wb)
    log(f"   Data connections found: {len(conns)}")

    # Background refresh OFF, so each Refresh() waits until that query is finished.
    # (The original settings are put back before saving.)
    original = []
    for _name, _conn, part in conns:
        if part is None:
            continue
        try:
            original.append((part, part.BackgroundQuery))
            part.BackgroundQuery = False
        except Exception:
            pass

    t0 = time.time()
    failed = []
    try:
        for i, (name, conn, _part) in enumerate(conns, 1):
            CURRENT_TASK["name"] = name
            log(f"   [{i}/{len(conns)}] {name} ...")
            t = time.time()
            try:
                com_retry(lambda: conn.Refresh())
                log(f"         OK in {time.time() - t:.0f} s")
            except pywintypes.com_error as e:
                if e.hresult in EXCEL_GONE:
                    raise RuntimeError(
                        f"Excel was closed (or crashed) while refreshing '{name}' after "
                        f"{time.time() - t:.0f} s. Do not close the Excel window while the "
                        "script works - run the script again.")
                failed.append(name)
                log(f"         ERROR after {time.time() - t:.0f} s: {com_message(e)}")

        # Pivot tables use the refreshed data - refresh them afterwards
        CURRENT_TASK["name"] = "pivot tables"
        pivots = 0
        for i in range(1, wb.PivotCaches().Count + 1):
            try:
                com_retry(lambda: wb.PivotCaches(i).Refresh())
                pivots += 1
            except Exception:
                pass
        if pivots:
            log(f"   Pivot tables refreshed: {pivots}")

        CURRENT_TASK["name"] = "calculation"
        try:
            com_retry(lambda: app.CalculateUntilAsyncQueriesDone())
        except Exception:
            pass
        while True:
            try:
                if com_retry(lambda: app.CalculationState) == XL_CALC_DONE:
                    break
            except Exception:
                break
            time.sleep(2)
        try:
            com_retry(lambda: app.Calculate())
        except Exception:
            pass
    finally:
        CURRENT_TASK["name"] = ""
        for part, value in original:
            try:
                part.BackgroundQuery = value
            except Exception:
                pass

    log(f"   Refresh finished in {time.time() - t0:.0f} s.")
    if failed:
        msg = f"{len(failed)} connection(s) failed to refresh: {', '.join(failed)}"
        if STOP_IF_CONNECTION_FAILS:
            raise RuntimeError(msg + ". Open the report, press Refresh All and see the error.")
        log(f"   WARNING: {msg}")


# ------------------------------------------------------------ "Дата" field --
def all_sheets(wb):
    return [wb.Sheets(i) for i in range(1, wb.Sheets.Count + 1)]


def find_date_cell(wb):
    """Returns (sheet, cell) of the 'Дата' value cell, or (None, None)."""
    if DATE_CELL:
        if "!" in DATE_CELL:
            sheet_name, address = DATE_CELL.rsplit("!", 1)
            sheet = wb.Sheets(sheet_name.strip("'"))
        else:
            sheet, address = wb.ActiveSheet, DATE_CELL
        return sheet, sheet.Range(address)

    # Search the active sheet first, then the other visible sheets
    # Search the PDF sheet ("Таблица") first, then the active sheet, then the rest
    wanted = [n.strip().lower() for n in PDF_SHEETS]
    others = [s for s in all_sheets(wb) if s.Visible == XL_SHEET_VISIBLE]
    sheets = ([s for s in others if s.Name.strip().lower() in wanted]
              + [wb.ActiveSheet] + others)
    seen, unique = set(), []
    for s in sheets:
        if s.Name not in seen:
            seen.add(s.Name)
            unique.append(s)
    sheets = unique
    # 1st try: a cell that is exactly "Дата"; 2nd try: a cell containing it ("Дата:")
    for look_at in (XL_WHOLE, XL_PART):
        for sheet in sheets:
            cell = _find_label(sheet, look_at)
            if cell is not None:
                return sheet, cell
    return None, None


def _find_label(sheet, look_at):
    """Value cell to the right of the first (top-left) DATE_LABEL cell on the sheet."""
    try:
        cells = sheet.Cells
        last = cells(sheet.Rows.Count, sheet.Columns.Count)
        # Search starts after the very last cell, so the FIRST (top-left)
        # "Дата" is found - the field at the top, not the table header below.
        label = cells.Find(DATE_LABEL, last, XL_VALUES, look_at, XL_BY_ROWS, XL_NEXT, False)
        if label is None:
            return None
        if look_at == XL_PART and len(str(label.Text).strip()) > len(DATE_LABEL) + 2:
            return None      # a longer text that only mentions "Дата" - not the field
    except Exception:
        return None
    area = label.MergeArea               # the label may be several merged cells
    return sheet.Cells(area.Row, area.Column + area.Columns.Count)


def write_report_date(wb, report_date):
    """Write the report date into the 'Дата' field. Returns the report sheet."""
    sheet, cell = find_date_cell(wb)
    if cell is None:
        raise RuntimeError(f"could not find the '{DATE_LABEL}' field in the report. "
                           "Set DATE_CELL in the settings (e.g. \"C2\").")
    address = cell.Address.replace("$", "")
    old_text = cell.Text
    if cell.HasFormula:
        log(f"   Note: '{DATE_LABEL}' cell {address} had a formula ({cell.Formula}) - "
            "it is replaced with the date.")
    cell.Value = excel_serial(report_date)
    if str(cell.NumberFormat).lower() in ("general", "@", ""):
        cell.NumberFormat = "dd.mm.yyyy"
    log(f"   '{DATE_LABEL}' on sheet '{sheet.Name}', cell {address}: "
        f"{old_text or '(empty)'}  ->  {cell.Text}")
    return sheet


# --------------------------------------------------------------------- PDF --
def table_range(sheet):
    """The area of the sheet that really holds data (first to last filled
    row and column), widened to cover merged title cells."""
    cells = sheet.Cells
    last = cells(sheet.Rows.Count, sheet.Columns.Count)
    first = cells(1, 1)
    top = cells.Find("*", last, XL_VALUES, XL_PART, XL_BY_ROWS, XL_NEXT, False)
    if top is None:
        return None
    left = cells.Find("*", last, XL_VALUES, XL_PART, XL_BY_COLUMNS, XL_NEXT, False)
    bottom = cells.Find("*", first, XL_VALUES, XL_PART, XL_BY_ROWS, XL_PREVIOUS, False)
    right = cells.Find("*", first, XL_VALUES, XL_PART, XL_BY_COLUMNS, XL_PREVIOUS, False)
    r1, c1, r2, c2 = top.Row, left.Column, bottom.Row, right.Column

    # Merged title bars ("Показатели за 30 дней...") can be wider than the data
    for r in range(r1, min(r2, r1 + 500) + 1):
        for c in (c1, c2):
            try:
                area = cells(r, c).MergeArea
                c1 = min(c1, area.Column)
                c2 = max(c2, area.Column + area.Columns.Count - 1)
                r2 = max(r2, area.Row + area.Rows.Count - 1)
            except Exception:
                pass
    return sheet.Range(cells(r1, c1), cells(r2, c2))


def choose_sheets(wb, report_sheet):
    """Sheets that go into the PDF."""
    sheets = all_sheets(wb)
    if PDF_SHEETS:
        wanted = [n.strip().lower() for n in PDF_SHEETS]
        chosen = [s for s in sheets if s.Name.strip().lower() in wanted]
        found = {s.Name.strip().lower() for s in chosen}
        for n in PDF_SHEETS:
            if n.strip().lower() not in found:
                log(f"   WARNING: sheet '{n}' not found in the report.")
    else:
        chosen = []
    if not chosen:
        chosen = [report_sheet if report_sheet is not None else wb.ActiveSheet]
        if PDF_SHEETS:
            log(f"   Using sheet '{chosen[0].Name}' instead.")
    if not chosen:
        raise RuntimeError("no sheets to put into the PDF - check PDF_SHEETS in the settings.")
    return chosen


def set_page_setup(app, sheet):
    """Landscape, only the table, scaled to fit. Returns a short description."""
    paper_w, paper_h = PAPER_CM.get(PAPER_SIZE, PAPER_CM[9])
    page_w = (paper_w - 2 * MARGIN_CM) * CM_TO_POINTS
    page_h = (paper_h - 2 * MARGIN_CM - 0.6) * CM_TO_POINTS

    rng = None
    if PDF_ONLY_TABLE:
        try:
            rng = table_range(sheet)
        except Exception:
            rng = None
    if rng is None:
        try:
            area = sheet.PageSetup.PrintArea
            rng = sheet.Range(area.split(",")[0]) if area else sheet.UsedRange
        except Exception:
            rng = None

    fit_one_page = PDF_FIT == "page"
    if PDF_FIT == "auto" and rng is not None:
        try:
            scale = min(1.0, page_w / max(rng.Width, 1))
            fit_one_page = rng.Height * scale / page_h <= AUTO_ONE_PAGE_MAX_PAGES
        except Exception:
            fit_one_page = False

    try:
        app.PrintCommunication = False   # much faster page setup
    except Exception:
        pass
    ps = sheet.PageSetup
    if PDF_ONLY_TABLE and rng is not None:
        ps.PrintArea = rng.Address
    ps.Orientation = XL_LANDSCAPE
    try:
        ps.PaperSize = PAPER_SIZE
    except Exception:
        pass   # printer does not know this paper size - keep its default
    margin = MARGIN_CM * CM_TO_POINTS
    ps.LeftMargin = ps.RightMargin = margin
    ps.TopMargin = ps.BottomMargin = margin
    ps.HeaderMargin = ps.FooterMargin = 0.3 * CM_TO_POINTS
    ps.CenterHorizontally = True
    ps.CenterVertically = False
    ps.Zoom = False
    ps.FitToPagesWide = 1
    ps.FitToPagesTall = 1 if fit_one_page else False
    try:
        app.PrintCommunication = True
    except Exception:
        pass

    where = rng.Address.replace("$", "") if rng is not None else "print area"
    return f"{where}, landscape, " + ("whole table on one page" if fit_one_page else "fit to width")


def export_pdf(app, wb, report_sheet, pdf_path):
    chosen = choose_sheets(wb, report_sheet)
    chosen_names = {s.Name for s in chosen}

    for sheet in chosen:
        if sheet.Visible != XL_SHEET_VISIBLE:
            sheet.Visible = XL_SHEET_VISIBLE   # a hidden sheet named in PDF_SHEETS
        log(f"   Sheet '{sheet.Name}': {set_page_setup(app, sheet)}")

    # Hide the sheets that should not be in the PDF (not saved - file is already saved)
    for s in all_sheets(wb):
        if s.Name not in chosen_names and s.Visible == XL_SHEET_VISIBLE:
            try:
                s.Visible = XL_SHEET_HIDDEN
            except Exception:
                log(f"   WARNING: could not leave out sheet '{s.Name}' "
                    "(workbook structure is protected) - it will be in the PDF.")

    os.makedirs(PDF_DIR, exist_ok=True)
    if os.path.exists(pdf_path):
        try:
            os.remove(pdf_path)
        except OSError:
            raise RuntimeError(f"the old PDF is open in another program - close it: {pdf_path}")

    com_retry(lambda: wb.ExportAsFixedFormat(
        XL_TYPE_PDF, pdf_path, XL_QUALITY_STANDARD, True, False))

    if not os.path.isfile(pdf_path) or os.path.getsize(pdf_path) == 0:
        raise RuntimeError("Excel did not create the PDF file.")
    log(f"   PDF saved: {pdf_path}  ({os.path.getsize(pdf_path) / 1024:.0f} KB)")


# ----------------------------------------------------------------- pywin32 --
class RestartNeeded(Exception):
    """pywin32 was just installed - the script is run again to load it."""


def ensure_pywin32():
    """pywin32 lets Python control Excel. Install it automatically if missing."""
    try:
        import win32com.client  # noqa: F401
        return True
    except ImportError:
        pass
    if os.environ.get("REFRESH_PDF_RESTARTED"):
        log("ERROR: pywin32 was installed but still cannot be loaded. "
            "Restart the PC and run again.")
        return False
    log("The 'pywin32' package is missing - installing it now (needs internet) ...")
    result = subprocess.run([sys.executable, "-m", "pip", "install", "--user", "pywin32"])
    if result.returncode != 0:
        log("ERROR: could not install pywin32. Run this in a command window:")
        log("   py -m pip install pywin32")
        return False
    log("pywin32 installed. Starting the script again ...")
    raise RestartNeeded()


# -------------------------------------------------------------------- main --
def main(opts):
    global SHOW_EXCEL, REFRESH_MODE
    if getattr(opts, "show", False):
        SHOW_EXCEL = True
    if getattr(opts, "hidden", False):
        SHOW_EXCEL = False
    if getattr(opts, "one_by_one", False):
        REFRESH_MODE = "one_by_one"
    rotate_log()
    log("=" * 60)
    log("Start: update report and make PDF")

    # --- which report ---
    if opts.file:
        report = os.path.abspath(opts.file)
        if not os.path.isfile(report):
            log(f"ERROR: file not found: {report}")
            return 1
    else:
        if not os.path.isdir(REPORTS_DIR):
            log(f"ERROR: folder not found: {REPORTS_DIR}")
            return 1
        report = find_last_report(REPORTS_DIR)
        if not report:
            log(f"ERROR: no Excel files in {REPORTS_DIR}")
            return 1
    modified = datetime.fromtimestamp(os.path.getmtime(report))
    log(f"Report: {report}  (modified {modified:%d.%m.%Y %H:%M})")

    # --- report date ---
    if opts.date:
        try:
            report_date = datetime.strptime(opts.date, "%d.%m.%Y").date()
        except ValueError:
            log("ERROR: --date must look like 16.12.2026")
            return 1
    else:
        report_date = date.today() - timedelta(days=REPORT_DAYS_BACK)
    log(f"Report date: {report_date.strftime(DATE_FORMAT)}")

    if not ensure_pywin32():
        return 1
    import pywintypes

    if RENAME_REPORT and not opts.no_rename:
        log("0. Making today's report file ...")
        try:
            report = copy_to_report_date(report, report_date)
        except RuntimeError as e:
            log(f"ERROR: {e}")
            return 1

    if is_file_locked(report) and not free_locked_file(report):
        log("ERROR: the report is open in Excel. Close it (save first if needed) and run again.")
        return 1

    pdf_path = pdf_path_for(report, report_date)

    unblock_file(report)

    excel = None
    wb = None
    t0 = time.time()
    try:
        log("1. Opening the report in Excel ...")
        excel = Excel()
        log(f"   {excel.describe()}, window {'shown' if SHOW_EXCEL else 'hidden'}, "
            f"refresh mode '{REFRESH_MODE}'")
        wb = open_workbook(excel.app, report)

        report_sheet = None
        if not opts.no_date:
            log(f"2. Writing the report date into '{DATE_LABEL}' ...")
            report_sheet = write_report_date(wb, report_date)
        else:
            log(f"2. '{DATE_LABEL}' not changed (--no-date).")
            report_sheet = find_date_cell(wb)[0]

        if not opts.no_refresh:
            log("3. Refreshing data ...")
            with Watchdog(excel, "refreshing") as dog:
                try:
                    refresh_workbook(excel.app, wb)
                except Exception:
                    if dog.timed_out:
                        raise TimeoutError(
                            f"refresh did not finish in {REFRESH_TIMEOUT_MINUTES} min. Open the "
                            "report yourself, press Refresh All and see which question or "
                            "error Excel shows.")
                    raise
        else:
            log("3. Refresh skipped (--no-refresh).")

        log("4. Saving ...")
        com_retry(lambda: wb.Save())
        log("   Saved.")

        if not opts.no_pdf:
            log("5. Making PDF ...")
            export_pdf(excel.app, wb, report_sheet, pdf_path)
        else:
            log("5. PDF skipped (--no-pdf).")

    except pywintypes.com_error as e:
        log(f"ERROR from Excel: {com_message(e)}")
        return 1
    except Exception as e:
        log(f"ERROR: {e}")
        return 1
    finally:
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)   # already saved; PDF page settings are not kept
            except Exception:
                pass
            wb = None
        if excel is not None:
            log("6. Closing Excel.")
            excel.quit()

    log(f"Finished OK in {time.time() - t0:.0f} s.")
    return 0


def parse_args():
    p = argparse.ArgumentParser(description="Update the latest marketing report and save it as PDF.")
    p.add_argument("--file", help="Excel file to use (default: newest file in 02 Reports)")
    p.add_argument("--date", help="report date DD.MM.YYYY (default: today)")
    p.add_argument("--no-rename", action="store_true", help="do not make a dated copy of the Excel file")
    p.add_argument("--no-date", action="store_true", help="do not change the 'Дата' field")
    p.add_argument("--no-refresh", action="store_true", help="do not refresh, only make the PDF")
    p.add_argument("--no-pdf", action="store_true", help="only update and save")
    p.add_argument("--show", action="store_true", help="show the Excel window while working")
    p.add_argument("--hidden", action="store_true", help="Excel works hidden")
    p.add_argument("--one-by-one", action="store_true", help="refresh connections one by one")
    p.add_argument("--no-pause", action="store_true", help="do not wait for Enter at the end")
    return p.parse_args()


if __name__ == "__main__":
    exit_code = 1
    args = None
    try:
        args = parse_args()
        exit_code = main(args)
    except RestartNeeded:
        # A freshly installed package is only loaded by a new Python process
        env = dict(os.environ, REFRESH_PDF_RESTARTED="1")
        exit_code = subprocess.call([sys.executable, os.path.abspath(__file__),
                                     *sys.argv[1:], "--no-pause"], env=env)
    except KeyboardInterrupt:
        log("Stopped by user.")
    except SystemExit:
        raise
    except Exception:
        log("*** UNEXPECTED ERROR ***")
        log(traceback.format_exc())
    if (PAUSE_AT_END and not (args and args.no_pause)
            and sys.stdin and sys.stdin.isatty()):
        input("\nPress Enter to close...")
    sys.exit(exit_code)
