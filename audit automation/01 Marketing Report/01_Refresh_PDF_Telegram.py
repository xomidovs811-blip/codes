# -*- coding: utf-8 -*-
r"""
Daily Marketing Report: refresh -> save -> PDF -> Telegram.

  1. Finds the LAST report in  D:\audit automation\01 Marketing Report\02 Reports
     (by the date in the file name, e.g. "Записы_Кол_центр_за_15-12-2026.xlsx";
     if no file has a date in its name - the newest file).
  2. Opens it in Excel, turns on editing ("Разрешить редактирование"),
     runs "Обновить все" (Refresh All) and WAITS until every query is finished,
     then saves the file.
  3. Saves the "Таблица" sheet as a PDF with the same name into
     D:\audit automation\01 Marketing Report\03 PDF  and closes Excel.
  4. Sends the PDF to the Telegram channel with the report name and
     report date (the date in cell C2 of "Таблица" = yesterday).

Only the report sheet goes into the PDF - the sheets with the client list
are NOT exported, so client names are never sent to Telegram.

Needs (install once in cmd):   pip install pywin32 requests
"""

import os
import re
import subprocess
import sys
import time
import traceback
from datetime import date, datetime, timedelta

# ================== SETTINGS ==================
BASE_DIR = r"D:\audit automation\01 Marketing Report"
REPORTS_DIR = os.path.join(BASE_DIR, "02 Reports")
PDF_DIR = os.path.join(BASE_DIR, "03 PDF")

# Sheet that goes into the PDF, and the cell that holds the report date
REPORT_SHEET = "Таблица"
DATE_CELL = "C2"

# True  = write yesterday's date into DATE_CELL before refreshing
#         (so the report is always "for yesterday" without editing it by hand)
# False = keep the date that is already in the file
SET_DATE_TO_YESTERDAY = True

# True = run the unzip script first, so the report gets the newest 1C data
RUN_UNZIP_FIRST = False
UNZIP_SCRIPT = os.path.join(BASE_DIR, "01 Codes file", "00_Run_Unzip.py")

# Stop waiting for the refresh after this many minutes
REFRESH_TIMEOUT_MINUTES = 20

# ---- Telegram ----
# Bot token from @BotFather, e.g. "1234567890:AAH...". Chat ID of the channel,
# e.g. "-1001234567890" (the bot must be an ADMIN of the channel).
# You can also put them in a file "telegram_settings.txt" next to this script:
#     TOKEN=1234567890:AAH...
#     CHAT_ID=-1001234567890
TELEGRAM_BOT_TOKEN = ""
TELEGRAM_CHAT_ID = ""
SEND_TO_TELEGRAM = True

# Text under the PDF in Telegram. {name} = report name, {date} = report date
CAPTION = "📊 {name}\n📅 Отчёт за {date}"

# True = do not send the same report date twice (if the script is run again)
DONT_SEND_TWICE = True

# Optional proxy for Telegram, e.g. "http://user:pass@10.0.0.1:3128". Empty = none
TELEGRAM_PROXY = ""

# True = wait for Enter at the end (useful when you double-click the script)
PAUSE_AT_END = True
# ==============================================

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
LOG_FILE = os.path.join(SCRIPT_DIR, "report_log.txt")
SENT_FILE = os.path.join(SCRIPT_DIR, "sent_reports.txt")
TELEGRAM_FILE = os.path.join(SCRIPT_DIR, "telegram_settings.txt")
LOCK_FILE = os.path.join(SCRIPT_DIR, "report_running.lock")

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass


# ---------------------------------------------------------------- logging
def log(message):
    line = f"{datetime.now():%Y-%m-%d %H:%M:%S}  {message}"
    print(line)
    try:
        with open(LOG_FILE, "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except OSError:
        pass


# ---------------------------------------------------------------- step 1: find file
DATE_IN_NAME = re.compile(r"(\d{1,2})[-._](\d{1,2})[-._](\d{4})")


def date_from_name(name):
    m = DATE_IN_NAME.search(name)
    if not m:
        return None
    d, mth, y = map(int, m.groups())
    try:
        return date(y, mth, d)
    except ValueError:
        return None


def find_last_report(folder):
    files = [f for f in os.listdir(folder)
             if f.lower().endswith((".xlsx", ".xlsm", ".xlsb", ".xls"))
             and not f.startswith("~$")            # Excel's temporary lock files
             and os.path.isfile(os.path.join(folder, f))]
    if not files:
        return None

    def sort_key(f):
        d = date_from_name(f) or date.min
        return (d, os.path.getmtime(os.path.join(folder, f)))

    return os.path.join(folder, max(files, key=sort_key))


def unblock_file(path):
    """Remove the 'downloaded from the internet / network' mark,
    so Excel does not open the file in Protected View."""
    try:
        os.remove(path + ":Zone.Identifier")
    except OSError:
        pass


# ---------------------------------------------------------------- step 2-3: Excel
def open_excel():
    import win32com.client
    import pythoncom
    pythoncom.CoInitialize()
    # DispatchEx = a separate, hidden Excel - your own open Excel windows are not touched
    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False       # no "Do you want to save?" pop-ups
    excel.AskToUpdateLinks = False
    excel.ScreenUpdating = False
    try:
        excel.AutomationSecurity = 1  # allow macros/connections (msoAutomationSecurityLow)
    except Exception:
        pass
    return excel


def open_workbook(excel, path):
    try:
        wb = excel.Workbooks.Open(path, UpdateLinks=0, ReadOnly=False)
    except Exception:
        wb = None

    # File opened in Protected View -> press "Разрешить редактирование"
    if wb is None or excel.ProtectedViewWindows.Count > 0:
        for i in range(excel.ProtectedViewWindows.Count, 0, -1):
            pv = excel.ProtectedViewWindows(i)
            log("   Protected View -> enabling editing")
            wb = pv.Edit()
    if wb is None:
        raise RuntimeError("Excel could not open the file")

    if wb.ReadOnly:
        wb.Close(SaveChanges=False)
        raise RuntimeError("the file is open READ-ONLY - probably someone else has it "
                           "open. Close it everywhere and run again.")
    return wb


def is_refreshing(wb):
    for conn in wb.Connections:
        for attr in ("OLEDBConnection", "ODBCConnection"):
            try:
                if getattr(conn, attr).Refreshing:
                    return True
            except Exception:
                pass
    for ws in wb.Worksheets:
        for lo in ws.ListObjects:
            try:
                if lo.QueryTable.Refreshing:
                    return True
            except Exception:
                pass
    return False


def refresh_all(excel, wb):
    # Background refresh OFF = RefreshAll waits until the queries are done
    for conn in wb.Connections:
        for attr in ("OLEDBConnection", "ODBCConnection"):
            try:
                getattr(conn, attr).BackgroundQuery = False
            except Exception:
                pass

    started = time.time()
    wb.RefreshAll()
    try:
        excel.CalculateUntilAsyncQueriesDone()
    except Exception:
        pass

    # Extra safety: wait while anything is still refreshing
    deadline = started + REFRESH_TIMEOUT_MINUTES * 60
    while is_refreshing(wb):
        if time.time() > deadline:
            raise TimeoutError(f"refresh did not finish in {REFRESH_TIMEOUT_MINUTES} minutes")
        time.sleep(2)

    excel.CalculateFull()
    log(f"   Refresh finished in {time.time() - started:.0f} s")


def read_report_date(ws):
    value = ws.Range(DATE_CELL).Value
    if hasattr(value, "year"):
        return date(value.year, value.month, value.day)
    try:
        return datetime.strptime(str(value).strip()[:10], "%d.%m.%Y").date()
    except ValueError:
        return None


def export_pdf(ws, pdf_path):
    if os.path.exists(pdf_path):
        try:
            os.remove(pdf_path)
        except OSError:
            raise RuntimeError(f"cannot overwrite the PDF - close it first: {pdf_path}")
    # 0 = xlTypePDF; uses the sheet's own print settings (landscape, scale, area)
    ws.ExportAsFixedFormat(0, pdf_path, Quality=0, IncludeDocProperties=True,
                           IgnorePrintAreas=False, OpenAfterPublish=False)
    if not os.path.exists(pdf_path):
        raise RuntimeError("Excel did not create the PDF")


def refresh_and_export(xlsx_path, pdf_path):
    """Returns the report date. Excel is always closed at the end."""
    excel = open_excel()
    wb = None
    try:
        log("   Opening in Excel...")
        wb = open_workbook(excel, xlsx_path)
        ws = wb.Worksheets(REPORT_SHEET)

        if SET_DATE_TO_YESTERDAY:
            y = date.today() - timedelta(days=1)
            ws.Range(DATE_CELL).Value = datetime(y.year, y.month, y.day)
            log(f"   {REPORT_SHEET}!{DATE_CELL} set to {y:%d.%m.%Y}")

        log("   Refresh All (Обновить все)...")
        refresh_all(excel, wb)

        wb.Save()
        log("   Saved")

        report_date = read_report_date(ws)
        log("   Saving PDF...")
        export_pdf(ws, pdf_path)
        log(f"   PDF: {pdf_path}")
        return report_date
    finally:
        try:
            if wb is not None:
                wb.Close(SaveChanges=False)   # already saved above
        except Exception:
            pass
        try:
            excel.Quit()
        except Exception:
            pass
        del excel


# ---------------------------------------------------------------- step 4: Telegram
def load_telegram_settings():
    token, chat = TELEGRAM_BOT_TOKEN.strip(), str(TELEGRAM_CHAT_ID).strip()
    try:
        with open(TELEGRAM_FILE, encoding="utf-8-sig") as f:
            for line in f:
                key, _, value = line.partition("=")
                key, value = key.strip().upper(), value.strip()
                if key == "TOKEN" and value:
                    token = value
                elif key == "CHAT_ID" and value:
                    chat = value
    except OSError:
        pass
    return token, chat


def already_sent(key):
    try:
        with open(SENT_FILE, encoding="utf-8") as f:
            return key in (line.strip() for line in f)
    except OSError:
        return False


def mark_sent(key):
    with open(SENT_FILE, "a", encoding="utf-8") as f:
        f.write(key + "\n")


def send_to_telegram(pdf_path, caption):
    import requests
    token, chat = load_telegram_settings()
    if not token or not chat:
        log("   Telegram: bot token / chat ID are not set - not sent")
        return False

    url = f"https://api.telegram.org/bot{token}/sendDocument"
    proxies = {"https": TELEGRAM_PROXY, "http": TELEGRAM_PROXY} if TELEGRAM_PROXY else None
    for attempt in range(1, 4):
        try:
            with open(pdf_path, "rb") as f:
                r = requests.post(url, data={"chat_id": chat, "caption": caption[:1024]},
                                  files={"document": (os.path.basename(pdf_path), f,
                                                      "application/pdf")},
                                  proxies=proxies, timeout=120)
            answer = r.json()
            if answer.get("ok"):
                log("   Telegram: sent")
                return True
            # wrong token / chat id / bot not admin - retrying will not help
            raise RuntimeError(f"Telegram refused: {answer.get('description')}")
        except (requests.RequestException, ValueError) as e:
            if attempt == 3:
                raise RuntimeError(f"Telegram is not reachable: {e}")
            log(f"   Telegram error ({e}), retry {attempt}/2 in 10 s...")
            time.sleep(10)


# ---------------------------------------------------------------- run once
def acquire_lock():
    try:
        if os.path.exists(LOCK_FILE) and time.time() - os.path.getmtime(LOCK_FILE) < 3 * 3600:
            return False
        with open(LOCK_FILE, "w") as f:
            f.write(str(os.getpid()))
    except OSError:
        pass
    return True


def release_lock():
    try:
        os.remove(LOCK_FILE)
    except OSError:
        pass


# ---------------------------------------------------------------- main
def main():
    log("=" * 60)
    log("Start: refresh report -> PDF -> Telegram")

    if not acquire_lock():
        log(f"Another copy is already running. (If not, delete {LOCK_FILE})")
        return 1
    try:
        if RUN_UNZIP_FIRST:
            if os.path.exists(UNZIP_SCRIPT):
                log("Running the unzip script first...")
                subprocess.run([sys.executable, UNZIP_SCRIPT], stdin=subprocess.DEVNULL)
            else:
                log(f"WARNING: unzip script not found: {UNZIP_SCRIPT}")

        # 1. Last report
        xlsx_path = find_last_report(REPORTS_DIR)
        if not xlsx_path:
            log(f"ERROR: no Excel files in {REPORTS_DIR}")
            return 1
        log(f"Report: {os.path.basename(xlsx_path)}")
        unblock_file(xlsx_path)

        # 2-3. Refresh, save, PDF
        os.makedirs(PDF_DIR, exist_ok=True)
        name = os.path.splitext(os.path.basename(xlsx_path))[0]
        pdf_path = os.path.join(PDF_DIR, name + ".pdf")
        report_date = refresh_and_export(xlsx_path, pdf_path)

        yesterday = date.today() - timedelta(days=1)
        if report_date is None:
            log(f"WARNING: no date found in {REPORT_SHEET}!{DATE_CELL}")
            report_date = yesterday
        elif report_date != yesterday:
            log(f"WARNING: report date is {report_date:%d.%m.%Y}, "
                f"not yesterday ({yesterday:%d.%m.%Y})")

        # 4. Telegram
        if SEND_TO_TELEGRAM:
            sent_key = f"{name}|{report_date:%Y-%m-%d}"
            if DONT_SEND_TWICE and already_sent(sent_key):
                log("   Telegram: this report was already sent - skipped")
            else:
                pretty_name = name.replace("_", " ")
                caption = CAPTION.format(name=pretty_name, date=f"{report_date:%d.%m.%Y}")
                if send_to_telegram(pdf_path, caption):
                    mark_sent(sent_key)

        log("Finished OK")
        return 0
    except Exception as e:
        log(f"ERROR: {e}")
        traceback.print_exc()
        return 1
    finally:
        release_lock()


if __name__ == "__main__":
    code = main()
    if PAUSE_AT_END and sys.stdin and sys.stdin.isatty():
        try:
            input("\nPress Enter to close...")
        except EOFError:  # started from a .bat file with no keyboard input
            pass
    sys.exit(code)
