# -*- coding: utf-8 -*-
r"""
Unzips every .zip file from the 1C reports server folder into the local
Marketing Report folder. Each archive is extracted into its own folder
named after the zip file.

Source:      \\192.168.1.101\1c_reports\22.Запись для маркетинга
Destination: D:\audit automation\01 Marketing Report\00 Unzip files

How it works:
  1. Connects to the server folder (optionally logs in with a user/password,
     useful when the script runs from Windows Task Scheduler).
  2. Skips zips that 1C is still writing (changed in the last few seconds).
  3. Each zip is copied from the server to a local temp folder
     (fast and safe - a network hiccup will not leave a half-read archive).
  4. It is extracted into a temporary "<name>.partial" folder.
  5. Only when extraction fully succeeds is the old folder replaced, so a
     failed run never leaves a broken folder. If the old folder is locked
     (e.g. a file is open in Excel) the old folder is kept and an error is shown.
  6. A small marker file remembers the zip's size and date. If 1C later
     re-exports a zip with the same name but new content, it is unzipped again.
  7. Only one copy of the script can run at a time.
"""

import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import traceback
import zipfile
from datetime import datetime

# ================== SETTINGS ==================
SOURCE_DIR = r"\\192.168.1.101\1c_reports\22.Запись для маркетинга"
DEST_DIR = r"D:\audit automation\01 Marketing Report\00 Unzip files"

# Server login. Leave empty ("") if Windows Explorer opens the folder without
# asking for a password. Fill in if you get "access denied" or WinError 1272.
# Example: SERVER_USER = r"192.168.1.101\user1"
# Better: put them in a file "server_login.txt" next to this script:
#     USER=192.168.1.101\user1
#     PASSWORD=...
SERVER_USER = ""
SERVER_PASSWORD = ""

# True  = also look for zips inside subfolders of SOURCE_DIR
# False = only zips lying directly in SOURCE_DIR
INCLUDE_SUBFOLDERS = False

# True  = skip a zip if it was already unzipped AND has not changed since
# False = always extract again and overwrite
SKIP_ALREADY_UNZIPPED = True

# True  = delete the original .zip on the server after a successful unzip
# False = keep the original .zip (safer, recommended)
DELETE_ZIP_AFTER_UNZIP = False

# A zip changed less than this many seconds ago is treated as "still being
# written by 1C" and is left for the next run.
MIN_ZIP_AGE_SECONDS = 60

# How many times to retry if the server is not reachable / a file is busy
NETWORK_RETRIES = 3
RETRY_WAIT_SECONDS = 5

# Log file is trimmed when it gets bigger than this (megabytes)
MAX_LOG_SIZE_MB = 5

# True = wait for Enter at the end (useful when you double-click the script)
PAUSE_AT_END = True
# ==============================================

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
LOG_FILE = os.path.join(SCRIPT_DIR, "unzip_log.txt")
LOCK_FILE = os.path.join(SCRIPT_DIR, "unzip_running.lock")
SERVER_LOGIN_FILE = os.path.join(SCRIPT_DIR, "server_login.txt")
MARKER_NAME = ".unzip_info.txt"
IS_WINDOWS = os.name == "nt"

# Show Russian letters correctly in the console window
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass


# ---------------------------------------------------------------- logging
def trim_log():
    """Keep the log file small: when too big, keep only its last part."""
    try:
        if os.path.getsize(LOG_FILE) > MAX_LOG_SIZE_MB * 1024 * 1024:
            with open(LOG_FILE, "rb") as f:
                f.seek(-(MAX_LOG_SIZE_MB * 1024 * 1024) // 2, os.SEEK_END)
                tail = f.read()
            with open(LOG_FILE, "wb") as f:
                f.write(tail[tail.find(b"\n") + 1:])
    except OSError:
        pass


def log(message):
    line = f"{datetime.now():%Y-%m-%d %H:%M:%S}  {message}"
    print(line)
    try:
        with open(LOG_FILE, "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except OSError:
        pass  # no permission to write the log file - just show on screen


# ---------------------------------------------------------------- helpers
# Windows errors that mean "no permission / wrong login" - retrying is useless
NO_RETRY_ERRORS = {5, 86, 1272, 1326, 1327, 1330, 1331, 1909, 2242}


def with_retries(action, description):
    """Run action(); retry a few times on network/file errors."""
    for attempt in range(1, NETWORK_RETRIES + 1):
        try:
            return action()
        except OSError as e:
            # Login / permission problems will not fix themselves - no retry
            if attempt == NETWORK_RETRIES or getattr(e, "winerror", None) in NO_RETRY_ERRORS:
                raise
            log(f"   {description} failed ({e}). Retry {attempt}/{NETWORK_RETRIES - 1} "
                f"in {RETRY_WAIT_SECONDS} s...")
            time.sleep(RETRY_WAIT_SECONDS)


def long_path(path):
    r"""Windows normally fails on paths longer than 260 characters.
    The \\?\ prefix removes that limit."""
    path = os.path.abspath(path)
    if not IS_WINDOWS or path.startswith("\\\\?\\") or len(path) < 240:
        return path
    if path.startswith("\\\\"):                      # \\server\share\...
        return "\\\\?\\UNC\\" + path[2:]
    return "\\\\?\\" + path


_BAD_CHARS = re.compile(r'[<>:"|?*\x00-\x1f]')


def clean_part(part):
    """Make one piece of a path valid for Windows."""
    part = _BAD_CHARS.sub("_", part).rstrip(" .")
    return part or "_"


def fix_name(info):
    """Fix Russian file names inside zips made by Windows/1C (cp866 encoding)
    and remove characters that Windows does not allow in file names."""
    name = info.filename
    if not (info.flag_bits & 0x800):  # name is not marked as UTF-8
        try:
            name = name.encode("cp437").decode("cp866")
        except (UnicodeEncodeError, UnicodeDecodeError):
            pass
    parts = [p for p in name.replace("\\", "/").split("/") if p not in ("", ".")]
    return [p if p == ".." else clean_part(p) for p in parts]


def is_inside(base, path):
    """True if path is inside base (protects against '..' tricks in zips)."""
    base = os.path.normcase(os.path.abspath(base))
    path = os.path.normcase(os.path.abspath(path))
    try:
        return os.path.commonpath([base, path]) == base
    except ValueError:  # different drives
        return False


def zip_signature(zip_path):
    """Size + modified time of the zip - used to detect re-exported files."""
    st = os.stat(zip_path)
    return f"{st.st_size}|{int(st.st_mtime)}"


def read_marker(folder):
    try:
        with open(os.path.join(folder, MARKER_NAME), encoding="utf-8") as f:
            return f.read().strip()
    except OSError:
        return None


def write_marker(folder, signature):
    path = os.path.join(folder, MARKER_NAME)
    with open(path, "w", encoding="utf-8") as f:
        f.write(signature)
    # Hide the marker in Windows Explorer
    if IS_WINDOWS:
        try:
            import ctypes
            ctypes.windll.kernel32.SetFileAttributesW(path, 0x02)  # HIDDEN
        except Exception:
            pass


def remove_folder(path):
    """Delete a folder, also when it contains read-only files."""
    def on_error(func, p, _exc):
        try:
            os.chmod(p, 0o666)
            func(p)
        except OSError:
            raise
    shutil.rmtree(long_path(path), onerror=on_error)


# ---------------------------------------------------------------- server
def load_server_login():
    user, password = SERVER_USER.strip(), SERVER_PASSWORD
    try:
        with open(SERVER_LOGIN_FILE, encoding="utf-8-sig") as f:
            for line in f:
                key, _, value = line.partition("=")
                key = key.strip().upper()
                if key == "USER" and value.strip():
                    user = value.strip()
                elif key == "PASSWORD":
                    password = value.rstrip("\r\n")
    except OSError:
        pass
    return user, password


def connect_to_server():
    """Check the server folder is reachable; log in with net use if needed."""
    try:
        with_retries(lambda: os.listdir(SOURCE_DIR), "Opening server folder")
        return True
    except OSError as e:
        first_error = e

    user, password = load_server_login()
    if IS_WINDOWS and user:
        share = "\\".join(SOURCE_DIR.split("\\")[:4])  # \\192.168.1.101\1c_reports
        log(f"Logging in to {share} as {user} ...")
        result = subprocess.run(
            ["net", "use", share, password, f"/user:{user}", "/persistent:no"],
            capture_output=True, text=True, encoding="cp866", errors="replace")
        if result.returncode != 0:
            log(f"   Login failed: {(result.stderr or result.stdout).strip()}")
        else:
            try:
                os.listdir(SOURCE_DIR)
                log("   Logged in")
                return True
            except OSError as e:
                first_error = e

    log(f"ERROR: cannot open the server folder: {first_error}")
    code = getattr(first_error, "winerror", None)
    if code == 1272:
        log("   The server allows only GUEST access (no login), and Windows blocks that.")
        log("   Fix: get a user name + password for the server and put them in")
        log(f"   {SERVER_LOGIN_FILE}  (USER=... / PASSWORD=...)")
    elif code in (5, 1326, 86):
        log("   Wrong user name / password, or this user has no access to the folder.")
    else:
        log("   Check that you can open this folder in Windows Explorer, or put the server")
        log(f"   login into {SERVER_LOGIN_FILE}  (USER=... / PASSWORD=...)")
    return False


def find_zips():
    """Returns a sorted list of zip paths relative to SOURCE_DIR."""
    found = []
    if INCLUDE_SUBFOLDERS:
        for root, _dirs, files in os.walk(SOURCE_DIR):
            for f in files:
                if f.lower().endswith(".zip"):
                    found.append(os.path.relpath(os.path.join(root, f), SOURCE_DIR))
    else:
        with os.scandir(SOURCE_DIR) as it:
            for entry in it:
                if entry.name.lower().endswith(".zip") and entry.is_file():
                    found.append(entry.name)
    return sorted(found, key=str.lower)


# ---------------------------------------------------------------- unzip
def extract_zip(zip_path, target_dir):
    count = 0
    with zipfile.ZipFile(zip_path) as zf:
        bad = zf.testzip()
        if bad:
            raise zipfile.BadZipFile(f"corrupted entry inside archive: {bad}")

        for info in zf.infolist():
            parts = fix_name(info)
            if not parts:
                continue
            out_path = os.path.normpath(os.path.join(target_dir, *parts))

            if ".." in parts or not is_inside(target_dir, out_path):
                log(f"   Skipped unsafe path: {info.filename}")
                continue

            if info.is_dir():
                os.makedirs(long_path(out_path), exist_ok=True)
                continue

            os.makedirs(long_path(os.path.dirname(out_path)), exist_ok=True)
            with zf.open(info) as src, open(long_path(out_path), "wb") as dst:
                shutil.copyfileobj(src, dst, 1024 * 1024)
            count += 1

            # Keep the original report date (so "Date modified" = real report date)
            try:
                ts = datetime(*info.date_time).timestamp()
                os.utime(long_path(out_path), (ts, ts))
            except Exception:
                pass
    return count


def replace_folder(new_dir, target_dir):
    """Put new_dir in place of target_dir. If the old folder is locked
    (a file is open), keep the old folder and raise a clear error."""
    if not os.path.isdir(target_dir):
        os.rename(new_dir, target_dir)
        return

    old_dir = target_dir + ".old"
    if os.path.isdir(old_dir):
        remove_folder(old_dir)
    try:
        # Renaming fails at once if something inside is open - nothing is lost
        os.rename(target_dir, old_dir)
    except OSError as e:
        remove_folder(new_dir)
        raise OSError(f"the old folder is in use (close the files from it, "
                      f"e.g. in Excel) and run again: {e}") from e
    os.rename(new_dir, target_dir)
    try:
        remove_folder(old_dir)
    except OSError as e:
        log(f"   Note: could not delete {old_dir} ({e}). It will be removed next run.")


def process_zip(rel_name, temp_dir):
    """Returns 'done', 'skipped' or 'waiting'. Raises on error."""
    zip_path = os.path.join(SOURCE_DIR, rel_name)
    rel_folder = os.path.splitext(rel_name)[0]
    folder_parts = [clean_part(p.strip()) for p in re.split(r"[\\/]", rel_folder)]
    target_dir = os.path.join(DEST_DIR, *folder_parts)
    partial_dir = target_dir + ".partial"

    st = with_retries(lambda: os.stat(zip_path), f"Reading {rel_name}")
    signature = f"{st.st_size}|{int(st.st_mtime)}"

    # 1C may still be writing this file - leave it for the next run
    if time.time() - st.st_mtime < MIN_ZIP_AGE_SECONDS:
        log(f"Waiting (zip is still being written, try next run): {rel_name}")
        return "waiting"

    if SKIP_ALREADY_UNZIPPED and os.path.isdir(target_dir):
        old = read_marker(target_dir)
        if old == signature or old is None:
            # old is None = folder made by the previous version of the script
            return "skipped"
        log(f"Zip changed on server, unzipping again: {rel_name}")

    # 1. Copy zip from server to local temp folder
    local_zip = os.path.join(temp_dir, "current.zip")
    with_retries(lambda: shutil.copy2(zip_path, local_zip), f"Copying {rel_name}")

    # The file must not have changed while we copied it
    if os.path.getsize(local_zip) != st.st_size:
        os.remove(local_zip)
        log(f"Waiting (zip changed while copying, try next run): {rel_name}")
        return "waiting"

    # 2. Extract into a temporary ".partial" folder
    if os.path.isdir(partial_dir):
        remove_folder(partial_dir)
    os.makedirs(long_path(partial_dir))
    try:
        count = extract_zip(local_zip, partial_dir)
        write_marker(partial_dir, signature)
    except Exception:
        shutil.rmtree(long_path(partial_dir), ignore_errors=True)
        raise
    finally:
        try:
            os.remove(local_zip)
        except OSError:
            pass

    # 3. Replace the old folder with the new one
    replace_folder(partial_dir, target_dir)
    log(f"OK: {rel_name}  ->  {target_dir}  ({count} files)")

    if DELETE_ZIP_AFTER_UNZIP:
        with_retries(lambda: os.remove(zip_path), f"Deleting {rel_name}")
        log(f"   Deleted original on server: {rel_name}")

    return "done"


def cleanup_leftovers():
    """Remove .partial / .old folders left after a crash or power cut."""
    for root, dirs, _files in os.walk(DEST_DIR):
        for d in list(dirs):
            if d.endswith(".partial") or d.endswith(".old"):
                try:
                    remove_folder(os.path.join(root, d))
                    dirs.remove(d)
                except OSError:
                    pass


# ---------------------------------------------------------------- run once
def acquire_lock():
    """Make sure only one copy of the script runs. Returns True if we got it."""
    try:
        if os.path.exists(LOCK_FILE):
            # A lock older than 6 hours is left over from a crash - ignore it
            if time.time() - os.path.getmtime(LOCK_FILE) < 6 * 3600:
                return False
            os.remove(LOCK_FILE)
        fd = os.open(LOCK_FILE, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
        os.write(fd, f"{os.getpid()} {datetime.now():%Y-%m-%d %H:%M:%S}".encode())
        os.close(fd)
        return True
    except FileExistsError:
        return False
    except OSError:
        return True  # cannot create the lock (no permission) - just run


def release_lock():
    try:
        os.remove(LOCK_FILE)
    except OSError:
        pass


# ---------------------------------------------------------------- main
def main():
    trim_log()
    log("=" * 60)
    log("Start unzipping")
    log(f"From: {SOURCE_DIR}")
    log(f"To:   {DEST_DIR}")

    if not acquire_lock():
        log("Another copy of this script is already running. Exiting.")
        log(f"(If that is not true, delete this file: {LOCK_FILE})")
        return 1

    try:
        if not connect_to_server():
            return 1

        os.makedirs(DEST_DIR, exist_ok=True)
        cleanup_leftovers()

        zips = with_retries(find_zips, "Listing server folder")
        if not zips:
            log("No .zip files found.")
            return 0
        log(f"Found {len(zips)} zip file(s)")

        done = skipped = waiting = 0
        errors = []
        started = time.time()
        with tempfile.TemporaryDirectory(prefix="unzip_reports_") as temp_dir:
            for rel_name in zips:
                try:
                    result = process_zip(rel_name, temp_dir)
                    if result == "done":
                        done += 1
                    elif result == "waiting":
                        waiting += 1
                    else:
                        skipped += 1
                except zipfile.BadZipFile as e:
                    log(f"ERROR: damaged zip file: {rel_name} ({e})")
                    errors.append(rel_name)
                except Exception as e:
                    log(f"ERROR with {rel_name}: {e}")
                    errors.append(rel_name)

        log(f"Finished in {time.time() - started:.0f} s. Unzipped: {done}, "
            f"already up to date: {skipped}, still being written: {waiting}, "
            f"errors: {len(errors)}")
        for name in errors:
            log(f"   failed: {name}")
        return 1 if errors else 0
    finally:
        release_lock()


if __name__ == "__main__":
    exit_code = 1
    try:
        exit_code = main()
    except KeyboardInterrupt:
        print("\nStopped by user.")
        release_lock()
    except Exception:
        print("\n*** UNEXPECTED ERROR ***")
        traceback.print_exc()
        release_lock()
    if PAUSE_AT_END and sys.stdin and sys.stdin.isatty():
        try:
            input("\nPress Enter to close...")
        except EOFError:  # started from a .bat file with no keyboard input
            pass
    sys.exit(exit_code)
