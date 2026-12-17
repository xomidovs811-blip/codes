# -*- coding: utf-8 -*-
r"""
Marketing Report - run all steps in order (for Windows Task Scheduler).

  01_unzip_reports.py    unzip the 1C reports from the server
  02_refresh_and_pdf.py  rename + update the newest report, make the PDF
  03_send_telegram.py    send yesterday's PDF to the Telegram group

Rules:
  * Step 01 failing (e.g. the server is down) does NOT stop the run: the
    report in "02 Reports" can still be updated.
  * Step 02 failing STOPS the run, so no old / missing PDF is sent.
  * Every step has a time limit, so the task never hangs forever.

All logs are written to
    D:\audit automation\01 Marketing Report\01 Codes\00_Logs
  run_all_log.txt       one summary of every run (what ran, how long, OK / ERROR)
                        plus everything the steps printed
  unzip_log.txt, refresh_pdf_log.txt, telegram_log.txt  - each step's own log

Keep this file in the same folder as the three step scripts.

Command line options (all optional):
  --only 2,3     run only these steps (e.g. "2,3" or "3")
  --no-pause     do not wait for Enter at the end (used by Task Scheduler)
"""

import argparse
import os
import subprocess
import sys
import threading
import time
import traceback
from datetime import datetime

# ========================= SETTINGS =========================
# All log files go into this folder
LOG_DIR = r"D:\audit automation\01 Marketing Report\01 Codes\00_Logs"

# The steps, in order:  (number, script, what it does, stop the run if it fails?, time limit in minutes)
STEPS = [
    (1, "01_unzip_reports.py",   "Unzip 1C reports from the server", False, 30),
    (2, "02_refresh_and_pdf.py", "Update the report and make the PDF", True, 45),
    (3, "03_send_telegram.py",   "Send the PDF to Telegram",          True, 15),
]

# True = wait for Enter at the end (useful when you double-click the script)
PAUSE_AT_END = True
# ============================================================

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
MAX_LOG_SIZE_MB = 10

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass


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
LOG_FILE = os.path.join(LOG_DIR, "run_all_log.txt")


# ----------------------------------------------------------------- logging --
def rotate_log():
    try:
        if os.path.getsize(LOG_FILE) > MAX_LOG_SIZE_MB * 1024 * 1024:
            old = os.path.join(LOG_DIR, "run_all_log.old.txt")
            if os.path.exists(old):
                os.remove(old)
            os.rename(LOG_FILE, old)
    except OSError:
        pass


def write_log(line):
    try:
        with open(LOG_FILE, "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except OSError:
        pass


def log(message):
    line = f"{datetime.now():%Y-%m-%d %H:%M:%S}  {message}"
    print(line, flush=True)
    write_log(line)


def python_command():
    """The Python that runs this script (works the same under Task Scheduler)."""
    exe = sys.executable
    # pythonw.exe has no console - use python.exe for the steps so they can print
    if exe.lower().endswith("pythonw.exe"):
        candidate = exe[:-len("pythonw.exe")] + "python.exe"
        if os.path.exists(candidate):
            exe = candidate
    return [exe]


# --------------------------------------------------------------- run step --
def run_step(number, script, title, limit_minutes):
    """Run one step script. Returns its exit code (0 = OK)."""
    path = os.path.join(SCRIPT_DIR, script)
    if not os.path.isfile(path):
        log(f"ERROR: {script} not found in {SCRIPT_DIR}")
        return 1

    env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUTF8="1")
    cmd = python_command() + [path, "--no-pause"]
    started = time.time()
    deadline = started + limit_minutes * 60
    try:
        proc = subprocess.Popen(cmd, cwd=SCRIPT_DIR, env=env,
                                stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                stdin=subprocess.DEVNULL)
    except OSError as e:
        log(f"ERROR: could not start {script}: {e}")
        return 1

    # Show and log everything the step prints, as it happens
    def pump():
        for raw in iter(proc.stdout.readline, b""):
            text = raw.decode("utf-8", errors="replace").rstrip("\r\n")
            print("    | " + text, flush=True)
            write_log("    | " + text)

    reader = threading.Thread(target=pump, daemon=True)
    reader.start()

    while proc.poll() is None:
        if time.time() > deadline:
            log(f"ERROR: step {number} did not finish in {limit_minutes} min - stopping it.")
            try:
                subprocess.run(["taskkill", "/PID", str(proc.pid), "/T", "/F"],
                               capture_output=True, timeout=30)
            except Exception:
                proc.kill()
            proc.wait(timeout=30)
            reader.join(timeout=5)
            return 1
        time.sleep(1)

    reader.join(timeout=10)
    return proc.returncode


# -------------------------------------------------------------------- main --
def main(opts):
    rotate_log()
    write_log("")
    log("#" * 60)
    log("MARKETING REPORT - run all steps")
    log(f"Logs: {LOG_DIR}")

    steps = STEPS
    if opts.only:
        try:
            wanted = {int(x) for x in opts.only.replace(" ", "").split(",") if x}
        except ValueError:
            log("ERROR: --only must look like 2,3")
            return 1
        steps = [s for s in STEPS if s[0] in wanted]

    t0 = time.time()
    results = []
    stopped = False
    for number, script, title, stop_on_error, limit in steps:
        log("-" * 60)
        log(f"STEP {number}: {title}  ({script})")
        t = time.time()
        code = run_step(number, script, title, limit)
        took = time.time() - t
        ok = code == 0
        results.append((number, title, ok, took))
        log(f"STEP {number}: {'OK' if ok else f'ERROR (code {code})'}  in {took:.0f} s")
        if not ok and stop_on_error:
            log(f"Stopping here - the next steps need step {number} to succeed.")
            stopped = True
            break
        if not ok:
            log("Continuing with the next step.")

    log("-" * 60)
    log("SUMMARY")
    for number, title, ok, took in results:
        log(f"   Step {number}  {'OK   ' if ok else 'ERROR'}  {took:5.0f} s   {title}")
    for number, _script, title, _stop, _limit in steps:
        if number not in {r[0] for r in results}:
            log(f"   Step {number}  SKIPPED          {title}")
    all_ok = all(ok for _n, _t, ok, _s in results) and not stopped
    log(f"{'ALL DONE' if all_ok else 'FINISHED WITH ERRORS'} in {time.time() - t0:.0f} s")
    return 0 if all_ok else 1


def parse_args():
    p = argparse.ArgumentParser(description="Run all Marketing Report steps in order.")
    p.add_argument("--only", help="run only these steps, e.g. 2,3")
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
