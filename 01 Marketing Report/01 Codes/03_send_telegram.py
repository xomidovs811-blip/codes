# -*- coding: utf-8 -*-
r"""
Step 3 of the Marketing Report: send today's PDF report to the Telegram channel.

  1. Finds the PDF of the report date (today) in
         D:\audit automation\01 Marketing Report\03 PDF
     e.g. "Записы Кол центр за 17-12-2026.pdf"
  2. Sends it to the Telegram channel with the message (CAPTION_TEMPLATE):
         Доброе утро, коллеги!

         В утреннюю рассылку добавлен новый отчёт.

         Он показывает количество записей на сегодня и на последующие дни ...
  3. Remembers what was sent, so the same PDF is not sent twice by mistake
     (use --force to send it again).

The bot must be an ADMIN of the channel with the right to post messages.

Uses only standard Python - nothing to install.

Command line options (all optional):
  --file PATH        send this PDF instead of today's
  --date DD.MM.YYYY  send the PDF of this date (default: today)
  --force            send again even if it was already sent
  --test             only send a short test message (checks token / chat id)
  --find-chat        show the chats (and their ids) the bot can see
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
import urllib.parse
import urllib.request
import uuid
from datetime import date, datetime, timedelta

# ========================= SETTINGS =========================
PDF_DIR = r"D:\audit automation\01 Marketing Report\03 PDF"

# Telegram bot token (from @BotFather) and the channel's chat id.
# Keep this file private - anyone with the token can post as your bot.
TELEGRAM_BOT_TOKEN = ""
TELEGRAM_CHAT_ID = ""      # e.g. "-1004354365533", or a public chat's "@name"

# Message sent with the PDF (max 1024 characters).
# You may write {date} anywhere in it - it is replaced with the report date (17.12.2026).
CAPTION_TEMPLATE = (
    "Доброе утро, коллеги!\n"
    "\n"
    "В утреннюю рассылку добавлен новый отчёт.\n"
    "\n"
    "Он показывает количество записей на сегодня и на последующие дни "
    "по каждому направлению, с разбивкой по источникам записи — "
    "колл-центр и другие каналы."
)

# Report date = today minus this many days (0 = today, 1 = yesterday)
REPORT_DAYS_BACK = 0
DATE_FORMAT = "%d.%m.%Y"

# True = do not send the same PDF twice (unless --force)
SKIP_ALREADY_SENT = True

# How many times to try if the internet / Telegram does not answer
SEND_RETRIES = 3
RETRY_WAIT_SECONDS = 10
TIMEOUT_SECONDS = 120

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
LOG_FILE = os.path.join(LOG_DIR, "telegram_log.txt")
SENT_FILE = os.path.join(LOG_DIR, "telegram_sent.txt")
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
            old = os.path.join(LOG_DIR, "telegram_log.old.txt")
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
    def __init__(self, message, chat_not_found=False):
        super().__init__(message)
        self.chat_not_found = chat_not_found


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
        return ("chat not found. Add the bot to the channel/group as ADMIN, write any "
                "message there, then run:  03_send_telegram.bat --find-chat  "
                "to see the correct chat id.")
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
        if file_path:
            # uploading the PDF: multipart form (like a browser upload)
            body, content_type = _multipart(fields, file_field, file_path)
            request = urllib.request.Request(url, data=body, method="POST",
                                             headers={"Content-Type": content_type})
        elif fields:
            # plain text fields: normal web form
            body = urllib.parse.urlencode(fields).encode("utf-8")
            request = urllib.request.Request(
                url, data=body, method="POST",
                headers={"Content-Type": "application/x-www-form-urlencoded; charset=utf-8"})
        else:
            request = urllib.request.Request(url, method="GET")
        try:
            with urllib.request.urlopen(request, timeout=TIMEOUT_SECONDS) as response:
                answer = json.loads(response.read().decode("utf-8"))
            if answer.get("ok"):
                return answer.get("result")
            raise TelegramError(explain_error(answer.get("error_code"), answer.get("description")),
                                "chat not found" in (answer.get("description") or "").lower())

        except urllib.error.HTTPError as e:
            raw = ""
            try:
                raw = e.read().decode("utf-8", errors="replace")
                answer = json.loads(raw)
            except Exception:
                answer = {"description": raw.strip()[:300] or None}
            wait = (answer.get("parameters") or {}).get("retry_after")
            if e.code == 429 and wait and attempt < SEND_RETRIES:      # too many messages
                log(f"   Telegram asks to wait {wait} s ...")
                time.sleep(int(wait) + 1)
                continue
            if e.code >= 500 and attempt < SEND_RETRIES:               # Telegram problem
                log(f"   Telegram server error {e.code}, retry in {RETRY_WAIT_SECONDS} s ...")
                time.sleep(RETRY_WAIT_SECONDS)
                continue
            raise TelegramError(explain_error(e.code, answer.get("description")),
                                "chat not found" in (answer.get("description") or "").lower())

        except (urllib.error.URLError, TimeoutError, ConnectionError, OSError) as e:
            if attempt < SEND_RETRIES:
                log(f"   No connection to Telegram ({getattr(e, 'reason', e)}), "
                    f"retry {attempt}/{SEND_RETRIES - 1} in {RETRY_WAIT_SECONDS} s ...")
                time.sleep(RETRY_WAIT_SECONDS)
                continue
            raise TelegramError(f"no connection to Telegram: {getattr(e, 'reason', e)}. "
                                "Check the internet (api.telegram.org may be blocked "
                                "on the company network).")


def chat_id_variants(chat_id):
    """Groups have ids like -4354365533, channels and supergroups -1004354365533.
    People often mix them up, so the other form is tried too."""
    cid = str(chat_id).strip()
    variants = [cid]
    if cid.startswith("@") or not cid.lstrip("-").isdigit():
        return variants          # public @username - nothing to convert
    if cid.startswith("-100") and len(cid) > 5:
        variants.append("-" + cid[4:])
    elif cid.startswith("-") and cid[1:].isdigit():
        variants.append("-100" + cid[1:])
    return variants


def send_to_chat(method, fields, file_field=None, file_path=None):
    """Send to TELEGRAM_CHAT_ID; on 'chat not found' try the other id form."""
    variants = chat_id_variants(TELEGRAM_CHAT_ID)
    for i, cid in enumerate(variants):
        try:
            result = telegram_call(method, dict(fields, chat_id=cid), file_field, file_path)
            if cid != str(TELEGRAM_CHAT_ID).strip():
                log(f"   NOTE: the correct chat id is {cid} (not {TELEGRAM_CHAT_ID}).")
                log(f'   Please change it at the top of the script: TELEGRAM_CHAT_ID = "{cid}"')
            return result
        except TelegramError as e:
            if e.chat_not_found and i < len(variants) - 1:
                log(f"   Chat {cid} not found - trying {variants[i + 1]} ...")
                continue
            raise


def find_chats():
    """List the chats where the bot recently got messages / was added."""
    log("Looking for chats the bot can see ...")
    try:
        updates = telegram_call("getUpdates", {"limit": "100"})
    except TelegramError as e:
        log(f"ERROR: {e}")
        return 1
    chats = {}
    for u in updates or []:
        for key in ("message", "channel_post", "my_chat_member", "edited_message",
                    "edited_channel_post", "chat_member"):
            chat = (u.get(key) or {}).get("chat")
            if chat:
                chats[chat["id"]] = chat
    if not chats:
        log("The bot sees no chats yet. Do this, then run --find-chat again:")
        log("   1. Add the bot to the channel/group as ADMIN (right 'Post messages').")
        log("   2. Write any message in that channel/group (e.g. 'test').")
        return 1
    log("Chats the bot can see (copy the id into TELEGRAM_CHAT_ID):")
    for cid, chat in chats.items():
        name = chat.get("title") or chat.get("username") or chat.get("first_name") or ""
        log(f"   id = {cid}    type = {chat.get('type')}    name = {name}")
    return 0


# -------------------------------------------------------------------- main --
def main(opts):
    rotate_log()
    log("=" * 60)
    log("Start: send report to Telegram")

    if not TELEGRAM_BOT_TOKEN:
        log("ERROR: fill in TELEGRAM_BOT_TOKEN at the top of this script.")
        return 1

    # Which bot does the token belong to? (it must be the bot added to the chat)
    try:
        me = telegram_call("getMe", {}) or {}
        log(f"Bot: {me.get('first_name', '')} (@{me.get('username', '?')})  - this bot must be "
            "an admin of the channel/group.")
    except TelegramError as e:
        log(f"ERROR: {e}")
        return 1

    if opts.find_chat:
        return find_chats()
    if not TELEGRAM_CHAT_ID:
        log("ERROR: fill in TELEGRAM_CHAT_ID at the top of this script "
            "(run with --find-chat to see it).")
        return 1

    if opts.test:
        log("Sending a test message ...")
        try:
            send_to_chat("sendMessage", {"text": "Тест: бот работает ✅"})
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
        result = send_to_chat("sendDocument", {"caption": caption}, "document", pdf)
    except TelegramError as e:
        log(f"ERROR: {e}")
        return 1

    remember_sent(pdf)
    chat = (result or {}).get("chat", {})
    where = chat.get("title") or TELEGRAM_CHAT_ID
    log(f"OK: sent to '{where}'.")
    return 0


def parse_args():
    p = argparse.ArgumentParser(description="Send today's PDF report to Telegram.")
    p.add_argument("--file", help="PDF to send (default: today's PDF in 03 PDF)")
    p.add_argument("--date", help="send the PDF of this date, DD.MM.YYYY (default: today)")
    p.add_argument("--force", action="store_true", help="send again even if already sent")
    p.add_argument("--find-chat", action="store_true", help="show the chat ids the bot can see")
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
