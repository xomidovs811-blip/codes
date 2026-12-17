# -*- coding: utf-8 -*-
r"""
Step 2 of the Marketing Report: refresh the latest Excel report and save it as PDF.

  1. Finds the LAST (newest) Excel file in
         D:\audit automation\01 Marketing Report\02 Reports
  2. Opens it in Excel (hidden), with editing allowed
     ("Разрешить редактирование" - the Protected View / "blocked file" mark
     is removed automatically).
  3. Data -> Refresh All, and waits until every query / connection / pivot
     table has finished refreshing and Excel has finished calculating.
  4. Saves the file.
  5. Exports the report as a LANDSCAPE PDF (A4, scaled to fit the page) to
         D:\audit automation\01 Marketing Report\03 PDF
     named "<report file name> <report date>.pdf", where the report date
     is yesterday (e.g. "Marketing report 16.12.2026.pdf").
  6. Closes the file and Excel.

The page settings used for the PDF are NOT saved into the Excel file.

Needs: Windows, Microsoft Excel, Python 3 and the "pywin32" package
       (the .bat file installs pywin32 automatically if it is missing).

Command line options (all optional):
  --file PATH        use this Excel file instead of the newest one
  --date DD.MM.YYYY  report date for the PDF name (default: yesterday)
  --no-refresh       do not refresh, only make the PDF
  --no-pdf           only refresh and save, no PDF
  --no-pause         do not wait for Enter at the end (for Task Scheduler)
"""

import argparse
import os
import re
import subprocess
import sys
import time
import traceback
from datetime import date, datetime, timedelta

# ========================= SETTINGS =========================
REPORTS_DIR = r"D:\audit automation\01 Marketing Report\02 Reports"
PDF_DIR = r"D:\audit automation\01 Marketing Report\03 PDF"

# Which files count as reports
REPORT_EXTENSIONS = (".xlsx", ".xlsm", ".xlsb", ".xls")

# Report date:
#   1) the date written in the file name, e.g. "... за 15-12-2026.xlsx" -> 15.12.2026
#   2) if the name has no date: today minus this many days (1 = yesterday)
REPORT_DAYS_BACK = 1
DATE_FORMAT = "%d.%m.%Y"                 # 16.12.2026

# PDF file name. {name} = Excel file name without extension, {date} = report date
PDF_NAME_TEMPLATE = "{name} {date}"
# Used when the Excel file name already contains the date (so it is not written twice)
PDF_NAME_TEMPLATE_DATE_IN_NAME = "{name}"

# Which sheets go into the PDF.
#   []                      = all visible sheets
#   ["Отчет"]               = only this sheet
#   ["Отчет", "Итоги"]      = these sheets, in the workbook's order
PDF_SHEETS = []

# How to fit each sheet on the landscape page:
#   "auto"  = whole sheet on ONE page if it stays readable, otherwise
#             fit the width and let it continue on more pages
#   "page"  = always the whole sheet on one page
#   "width" = always fit the width only (as many pages tall as needed)
PDF_FIT = "auto"

PAPER_SIZE = 9          # 9 = A4, 8 = A3
MARGIN_CM = 1.0         # page margins in centimetres

# Give up waiting for the refresh after this many minutes
REFRESH_TIMEOUT_MINUTES = 30

# True = allow macros in the report (only if the report needs them)
ENABLE_MACROS = False

# True = wait for Enter at the end (useful when you double-click the script)
PAUSE_AT_END = True
# ============================================================

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
LOG_FILE = os.path.join(SCRIPT_DIR, "refresh_pdf_log.txt")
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
MSO_SECURITY_LOW = 1            # macros allowed
MSO_SECURITY_FORCE_DISABLE = 3  # macros off, no questions

CM_TO_POINTS = 28.3465
PAPER_CM = {9: (29.7, 21.0), 8: (42.0, 29.7)}   # landscape width x height
# "auto" fit: put the sheet on one page if that shrinks it no more than this
AUTO_ONE_PAGE_MAX_PAGES = 1.6

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass


# ----------------------------------------------------------------- logging --
def rotate_log():
    try:
        if os.path.getsize(LOG_FILE) > MAX_LOG_SIZE_MB * 1024 * 1024:
            old = os.path.join(SCRIPT_DIR, "refresh_pdf_log.old.txt")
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
_DATE_IN_NAME = re.compile(r"(?<!\d)(\d{1,2})[.\-_ ](\d{1,2})[.\-_ ](\d{4})(?!\d)")


def date_from_name(file_name):
    """The last valid date written in a file name (15-12-2026, 15.12.2026, 15_12_2026)."""
    found = None
    for d, m, y in _DATE_IN_NAME.findall(file_name):
        try:
            found = date(int(y), int(m), int(d))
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


def pdf_path_for(report_path, report_date):
    name = os.path.splitext(os.path.basename(report_path))[0].strip()
    template = PDF_NAME_TEMPLATE_DATE_IN_NAME if date_from_name(name) else PDF_NAME_TEMPLATE
    file_name = template.format(name=name, date=report_date.strftime(DATE_FORMAT))
    file_name = "".join("_" if c in '<>:"/\\|?*' else c for c in file_name).strip(" .")
    return os.path.join(PDF_DIR, file_name + ".pdf")


def is_file_locked(path):
    """True if another program (Excel of another user, etc.) holds the file open."""
    try:
        with open(path, "r+b"):
            return False
    except PermissionError:
        return True
    except OSError:
        return False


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
        try:
            import win32process
            self.pid = win32process.GetWindowThreadProcessId(self.app.Hwnd)[1]
        except Exception:
            pass
        app = self.app
        app.Visible = False
        app.DisplayAlerts = False
        app.AskToUpdateLinks = False
        app.ScreenUpdating = False
        app.AutomationSecurity = MSO_SECURITY_LOW if ENABLE_MACROS else MSO_SECURITY_FORCE_DISABLE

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


# ------------------------------------------------------------ main steps --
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


def connection_parts(wb):
    """The OLEDB / ODBC part of every data connection (Power Query, 1C, SQL...)."""
    parts = []
    for i in range(1, wb.Connections.Count + 1):
        conn = wb.Connections(i)
        try:
            if conn.Type == XL_CONN_OLEDB:
                parts.append((conn.Name, conn.OLEDBConnection))
            elif conn.Type == XL_CONN_ODBC:
                parts.append((conn.Name, conn.ODBCConnection))
        except Exception:
            pass
    return parts


def is_refreshing(part):
    try:
        return bool(com_retry(lambda: part.Refreshing))
    except Exception:
        return False


def refresh_workbook(app, wb):
    parts = connection_parts(wb)
    log(f"   Data connections found: {len(parts)}")

    # Background refresh OFF, so RefreshAll waits for each query to finish.
    # (The original settings are put back before saving.)
    original = []
    for name, part in parts:
        try:
            original.append((part, part.BackgroundQuery))
            part.BackgroundQuery = False
        except Exception:
            pass

    started = datetime.now()
    t0 = time.time()
    deadline = t0 + REFRESH_TIMEOUT_MINUTES * 60
    log("   Refresh All ...")
    com_retry(lambda: wb.RefreshAll())
    try:
        com_retry(lambda: app.CalculateUntilAsyncQueriesDone())
    except Exception:
        pass

    # Wait until no connection is refreshing and calculation is finished
    while True:
        busy = [name for name, part in parts if is_refreshing(part)]
        try:
            calculating = com_retry(lambda: app.CalculationState) != XL_CALC_DONE
        except Exception:
            calculating = False
        if not busy and not calculating:
            break
        if time.time() > deadline:
            raise TimeoutError(f"refresh did not finish in {REFRESH_TIMEOUT_MINUTES} min "
                               f"(still busy: {', '.join(busy) or 'calculation'})")
        time.sleep(2)

    try:
        com_retry(lambda: app.Calculate())
    except Exception:
        pass

    for part, value in original:
        try:
            part.BackgroundQuery = value
        except Exception:
            pass

    # Warn about connections that did not get a new refresh date (= probably failed)
    for name, part in parts:
        try:
            refreshed = part.RefreshDate
            refreshed = datetime(refreshed.year, refreshed.month, refreshed.day,
                                 refreshed.hour, refreshed.minute, refreshed.second)
            if refreshed < started - timedelta(minutes=1):
                log(f"   WARNING: connection '{name}' was not refreshed "
                    f"(last refresh {refreshed:%d.%m.%Y %H:%M}). Check it in Excel.")
        except Exception:
            pass

    log(f"   Refresh finished in {time.time() - t0:.0f} s.")


def choose_sheets(wb):
    """Sheets that go into the PDF."""
    sheets = [wb.Sheets(i) for i in range(1, wb.Sheets.Count + 1)]
    if not PDF_SHEETS:
        chosen = [s for s in sheets if s.Visible == XL_SHEET_VISIBLE]
    else:
        wanted = [n.strip().lower() for n in PDF_SHEETS]
        chosen = [s for s in sheets if s.Name.strip().lower() in wanted]
        found = {s.Name.strip().lower() for s in chosen}
        for n in PDF_SHEETS:
            if n.strip().lower() not in found:
                log(f"   WARNING: sheet '{n}' not found in the report.")
    if not chosen:
        raise RuntimeError("no sheets to put into the PDF - check PDF_SHEETS in the settings.")
    return chosen


def print_range(sheet):
    try:
        area = sheet.PageSetup.PrintArea
        if area:
            return sheet.Range(area.split(",")[0])
    except Exception:
        pass
    return sheet.UsedRange


def set_page_setup(app, sheet):
    """Landscape, A4, narrow margins, scaled to fit."""
    paper_w, paper_h = PAPER_CM.get(PAPER_SIZE, PAPER_CM[9])
    page_w = (paper_w - 2 * MARGIN_CM) * CM_TO_POINTS
    page_h = (paper_h - 2 * MARGIN_CM - 1.0) * CM_TO_POINTS   # 1 cm for header/footer

    fit_one_page = PDF_FIT == "page"
    if PDF_FIT == "auto":
        try:
            rng = print_range(sheet)
            scale = min(1.0, page_w / max(rng.Width, 1))
            pages_tall = rng.Height * scale / page_h
            fit_one_page = pages_tall <= AUTO_ONE_PAGE_MAX_PAGES
        except Exception:
            fit_one_page = False   # chart sheets etc.

    try:
        app.PrintCommunication = False   # much faster page setup
    except Exception:
        pass
    ps = sheet.PageSetup
    ps.Orientation = XL_LANDSCAPE
    try:
        ps.PaperSize = PAPER_SIZE
    except Exception:
        pass   # printer does not know this paper size - keep its default
    margin = MARGIN_CM * CM_TO_POINTS
    ps.LeftMargin = ps.RightMargin = margin
    ps.TopMargin = ps.BottomMargin = margin
    ps.HeaderMargin = ps.FooterMargin = 0.5 * CM_TO_POINTS
    ps.CenterHorizontally = True
    ps.Zoom = False
    ps.FitToPagesWide = 1
    ps.FitToPagesTall = 1 if fit_one_page else False
    try:
        app.PrintCommunication = True
    except Exception:
        pass
    return "one page" if fit_one_page else "fit to width"


def export_pdf(app, wb, pdf_path):
    chosen = choose_sheets(wb)
    chosen_names = {s.Name for s in chosen}

    for sheet in chosen:
        if sheet.Visible != XL_SHEET_VISIBLE:
            sheet.Visible = XL_SHEET_VISIBLE   # a hidden sheet named in PDF_SHEETS
        how = set_page_setup(app, sheet)
        log(f"   Sheet '{sheet.Name}': landscape, {how}")

    # Hide the sheets that should not be in the PDF (not saved - file is already saved)
    for i in range(1, wb.Sheets.Count + 1):
        s = wb.Sheets(i)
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


def main(opts):
    rotate_log()
    log("=" * 60)
    log("Start: refresh report and make PDF")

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
        report_date = (date_from_name(os.path.basename(report))
                       or date.today() - timedelta(days=REPORT_DAYS_BACK))
    pdf_path = pdf_path_for(report, report_date)
    log(f"Report date: {report_date.strftime(DATE_FORMAT)}")

    if is_file_locked(report):
        log("ERROR: the report is open in another program (Excel?). Close it and run again.")
        return 1

    if not ensure_pywin32():
        return 1
    import pywintypes

    unblock_file(report)

    excel = None
    wb = None
    t0 = time.time()
    try:
        log("1. Opening the report in Excel ...")
        excel = Excel()
        wb = open_workbook(excel.app, report)

        if not opts.no_refresh:
            log("2. Refreshing data ...")
            refresh_workbook(excel.app, wb)
            log("3. Saving ...")
            com_retry(lambda: wb.Save())
            log("   Saved.")
        else:
            log("2-3. Refresh skipped (--no-refresh).")

        if not opts.no_pdf:
            log("4. Making PDF ...")
            export_pdf(excel.app, wb, pdf_path)
        else:
            log("4. PDF skipped (--no-pdf).")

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
            log("5. Closing Excel.")
            excel.quit()

    log(f"Finished OK in {time.time() - t0:.0f} s.")
    return 0


def parse_args():
    p = argparse.ArgumentParser(description="Refresh the latest marketing report and save it as PDF.")
    p.add_argument("--file", help="Excel file to use (default: newest file in 02 Reports)")
    p.add_argument("--date", help="report date for the PDF name, DD.MM.YYYY (default: yesterday)")
    p.add_argument("--no-refresh", action="store_true", help="do not refresh, only make the PDF")
    p.add_argument("--no-pdf", action="store_true", help="only refresh and save")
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
