# -*- coding: utf-8 -*-
r"""
Step 3 of the Marketing Report: send yesterday's PDF report to the Telegram channel.

  1. Finds the PDF of the report date (yesterday) in
         D:\audit automation\01 Marketing Report\03 PDF
     e.g. "Записы Кол центр за 16-12-2026.pdf"
  2. Sends it to the Telegram channel with the message:
         Здравствуйте, коллеги!

         Колл-центр бўйича 16.12.2026 кунги ҳисобот юборилмоқда.
  3. Remembers what was sent, so the same PDF is not sent twice by mistake
     (use --force to send it again).

The bot must be an ADMIN of the channel with the right to post messages.

Uses only standard Python - nothing to install.

Command line options (all optional):
  --file PATH        send this PDF instead of yesterday's
  --date DD.MM.YYYY  send the PDF of this date (default: yesterday)
  --force            send again even if it was already sent
  --test             only send a short test message (checks token / chat id)
  --no-pause         do not wait for Enter at the end (for Task Scheduler)
"""

import argparse
import json
import os
import re
import sys
import time
import traceback
import urllib.error
import urllib.request
import uuid
from datetime import date, datetime, timedelta

# ========================= SETTINGS =========================
PDF_DIR = r"D:\audit automation\01 Marketing Report\03 PDF"

# Telegram bot token (from @BotFather) and the channel's chat id.
# Keep this file private - anyone with the token can post as your bot.
TELEGRAM_BOT_TOKEN = ""
TELEGRAM_CHAT_ID = ""

# Message sent with the PDF. {date} = report date (16.12.2026)
CAPTION_TEMPLATE = (
    "Здравствуйте, коллеги!\n"
    "\n"
    "Колл-центр бўйича {date} кунги ҳисобот юборилмоқда."
)

# Report date = today minus this many days (1 = yesterday)
REPORT_DAYS_BACK = 1
DATE_FORMAT = "%d.%m.%Y"

# True = do not send the same PDF twice (unless --force)
SKIP_ALREADY_SENT = True

# How many times to try if the internet / Telegram does not answer
SEND_RETRIES = 3
RETRY_WAIT_SECONDS = 10
TIMEOUT_SECONDS = 120

# True = wait for Enter at the end (useful when you double-click the script)
PAUSE_AT_END = True
# ============================================================

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
LOG_FILE = os.path.join(SCRIPT_DIR, "telegram_log.txt")
SENT_FILE = os.path.join(SCRIPT_DIR, "telegram_sent.txt")
MAX_LOG_SIZE_MB = 5
API_URL = "https://api.telegram.org"
MAX_FILE_MB = 50            # Telegram limit for bots
MAX_CAPTION = 1024          # Telegram limit for a caption

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass


# ----------------------------------------------------------------- logging --
def rotate_log():
    try:
        if os.path.getsize(LOG_FILE) > MAX_LOG_SIZE_MB * 1024 * 1024:
            old = os.path.join(SCRIPT_DIR, "telegram_log.old.txt")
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


# --------------------------------------------------------------- find PDF --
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


def find_pdf_for(report_date):
    """The PDF in PDF_DIR whose name has the report date (newest if several)."""
    matches = []
    for name in os.listdir(PDF_DIR):
        path = os.path.join(PDF_DIR, name)
        if (name.lower().endswith(".pdf") and os.path.isfile(path)
                and date_from_name(name) == report_date):
            matches.append(path)
    if not matches:
        return None
    return max(matches, key=os.path.getmtime)


# -------------------------------------------------------- "already sent" --
def file_signature(path):
    st = os.stat(path)
    return f"{os.path.basename(path)}|{st.st_size}|{int(st.st_mtime)}"


def already_sent(path):
    try:
        with open(SENT_FILE, encoding="utf-8") as f:
            sig = file_signature(path)
            return any(line.split("\t")[0] == sig for line in f)
    except OSError:
        return False


def remember_sent(path):
    try:
        with open(SENT_FILE, "a", encoding="utf-8") as f:
            f.write(f"{file_signature(path)}\t{datetime.now():%Y-%m-%d %H:%M:%S}\n")
    except OSError:
        pass


# --------------------------------------------------------------- Telegram --
class TelegramError(Exception):
    pass


def _multipart(fields, file_field=None, file_path=None):
    """Build a multipart/form-data body (what a browser sends when uploading)."""
    boundary = uuid.uuid4().hex
    out = []
    for key, value in fields.items():
        out.append(f"--{boundary}\r\n"
                   f'Content-Disposition: form-data; name="{key}"\r\n\r\n'
                   f"{value}\r\n".encode("utf-8"))
    if file_path:
        name = os.path.basename(file_path).replace('"', "'")
        out.append(f"--{boundary}\r\n"
                   f'Content-Disposition: form-data; name="{file_field}"; filename="{name}"\r\n'
                   f"Content-Type: application/pdf\r\n\r\n".encode("utf-8"))
        with open(file_path, "rb") as f:
            out.append(f.read())
        out.append(b"\r\n")
    out.append(f"--{boundary}--\r\n".encode("utf-8"))
    return b"".join(out), f"multipart/form-data; boundary={boundary}"


def explain_error(code, description):
    """Telegram's error in plain words."""
    d = (description or "").lower()
    if code == 401 or "unauthorized" in d:
        return "the bot token is wrong (check TELEGRAM_BOT_TOKEN)."
    if "chat not found" in d:
        return ("chat not found - check TELEGRAM_CHAT_ID, and that the bot was added "
                "to the channel.")
    if code == 403 or "not enough rights" in d or "bot is not a member" in d:
        return ("the bot cannot post in this channel - add the bot to the channel as "
                "ADMIN with the right 'Post messages'.")
    if "too big" in d:
        return f"the file is too big for Telegram (max {MAX_FILE_MB} MB)."
    return description or f"HTTP error {code}"


def telegram_call(method, fields, file_field=None, file_path=None):
    """Call a Telegram Bot API method. Returns the 'result' part of the answer."""
    url = f"{API_URL}/bot{TELEGRAM_BOT_TOKEN}/{method}"
    for attempt in range(1, SEND_RETRIES + 1):
        body, content_type = _multipart(fields, file_field, file_path)
        request = urllib.request.Request(url, data=body, method="POST",
                                         headers={"Content-Type": content_type})
        try:
            with urllib.request.urlopen(request, timeout=TIMEOUT_SECONDS) as response:
                answer = json.loads(response.read().decode("utf-8"))
            if answer.get("ok"):
                return answer.get("result")
            raise TelegramError(explain_error(answer.get("error_code"), answer.get("description")))

        except urllib.error.HTTPError as e:
            try:
                answer = json.loads(e.read().decode("utf-8"))
            except Exception:
                answer = {}
            wait = (answer.get("parameters") or {}).get("retry_after")
            if e.code == 429 and wait and attempt < SEND_RETRIES:      # too many messages
                log(f"   Telegram asks to wait {wait} s ...")
                time.sleep(int(wait) + 1)
                continue
            if e.code >= 500 and attempt < SEND_RETRIES:               # Telegram problem
                log(f"   Telegram server error {e.code}, retry in {RETRY_WAIT_SECONDS} s ...")
                time.sleep(RETRY_WAIT_SECONDS)
                continue
            raise TelegramError(explain_error(e.code, answer.get("description")))

        except (urllib.error.URLError, TimeoutError, ConnectionError, OSError) as e:
            if attempt < SEND_RETRIES:
                log(f"   No connection to Telegram ({getattr(e, 'reason', e)}), "
                    f"retry {attempt}/{SEND_RETRIES - 1} in {RETRY_WAIT_SECONDS} s ...")
                time.sleep(RETRY_WAIT_SECONDS)
                continue
            raise TelegramError(f"no connection to Telegram: {getattr(e, 'reason', e)}. "
                                "Check the internet (api.telegram.org may be blocked "
                                "on the company network).")


# -------------------------------------------------------------------- main --
def main(opts):
    rotate_log()
    log("=" * 60)
    log("Start: send report to Telegram")

    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID:
        log("ERROR: fill in TELEGRAM_BOT_TOKEN and TELEGRAM_CHAT_ID at the top of this script.")
        return 1

    if opts.test:
        log("Sending a test message ...")
        try:
            telegram_call("sendMessage", {"chat_id": TELEGRAM_CHAT_ID,
                                          "text": "Тест: бот ишлаяпти ✅"})
        except TelegramError as e:
            log(f"ERROR: {e}")
            return 1
        log("OK: test message sent - token and chat id are correct.")
        return 0

    # --- which PDF ---
    if opts.date:
        try:
            report_date = datetime.strptime(opts.date, "%d.%m.%Y").date()
        except ValueError:
            log("ERROR: --date must look like 16.12.2026")
            return 1
    else:
        report_date = date.today() - timedelta(days=REPORT_DAYS_BACK)

    if opts.file:
        pdf = os.path.abspath(opts.file)
        if not os.path.isfile(pdf):
            log(f"ERROR: file not found: {pdf}")
            return 1
        report_date = date_from_name(os.path.basename(pdf)) or report_date
    else:
        if not os.path.isdir(PDF_DIR):
            log(f"ERROR: folder not found: {PDF_DIR}")
            return 1
        pdf = find_pdf_for(report_date)
        if not pdf:
            log(f"ERROR: no PDF for {report_date.strftime(DATE_FORMAT)} in {PDF_DIR}")
            log("   Run step 2 (02_refresh_and_pdf) first.")
            return 1

    size_mb = os.path.getsize(pdf) / 1024 / 1024
    log(f"PDF: {pdf}  ({size_mb:.1f} MB)")
    log(f"Report date: {report_date.strftime(DATE_FORMAT)}")
    if size_mb > MAX_FILE_MB:
        log(f"ERROR: the PDF is bigger than {MAX_FILE_MB} MB - Telegram does not accept it.")
        return 1

    if SKIP_ALREADY_SENT and not opts.force and already_sent(pdf):
        log("Already sent to Telegram earlier - not sending again (use --force to resend).")
        return 0

    caption = CAPTION_TEMPLATE.format(date=report_date.strftime(DATE_FORMAT))[:MAX_CAPTION]

    log("Sending to Telegram ...")
    try:
        result = telegram_call("sendDocument",
                               {"chat_id": TELEGRAM_CHAT_ID, "caption": caption},
                               "document", pdf)
    except TelegramError as e:
        log(f"ERROR: {e}")
        return 1

    remember_sent(pdf)
    chat = (result or {}).get("chat", {})
    where = chat.get("title") or TELEGRAM_CHAT_ID
    log(f"OK: sent to '{where}'.")
    return 0


def parse_args():
    p = argparse.ArgumentParser(description="Send yesterday's PDF report to Telegram.")
    p.add_argument("--file", help="PDF to send (default: yesterday's PDF in 03 PDF)")
    p.add_argument("--date", help="send the PDF of this date, DD.MM.YYYY (default: yesterday)")
    p.add_argument("--force", action="store_true", help="send again even if already sent")
    p.add_argument("--test", action="store_true", help="only send a test message")
    p.add_argument("--no-pause", action="store_true", help="do not wait for Enter at the end")
    return p.parse_args()


if __name__ == "__main__":
    exit_code = 1
    args = None
    try:
        args = parse_args()
        exit_code = main(args)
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
