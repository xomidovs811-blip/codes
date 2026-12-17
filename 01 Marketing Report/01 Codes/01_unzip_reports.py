# -*- coding: utf-8 -*-
r"""
Unzip 1C marketing reports from the server into the local Marketing Report folder.

Source:      \\192.168.1.101\1c_reports\22.Запись для маркетинга
Destination: D:\audit automation\01 Marketing Report\00 Unzip files

Each archive is extracted into its own folder named after the zip file.

How it works:
  1. Checks that the server is reachable (fast, does not hang for minutes).
     If a login/password is set below, it connects to the share by itself.
  2. Skips zips that 1C is still writing (modified less than a minute ago).
  3. Copies each zip from the server to a local temp folder on the D: drive,
     and checks the copy has the same size as the original.
  4. Checks the archive is not damaged and that there is enough free disk space.
  5. Extracts into a temporary "<name>.partial" folder. Russian names made by
     1C / Windows (cp866) are fixed, illegal characters are replaced, long paths
     (> 260 characters) are supported, zips inside the zip can be unpacked too.
  6. Only when everything succeeded is the folder swapped in under its final name.
     If the old folder is open in Excel the old copy is kept and an error is shown.
  7. A hidden marker remembers the zip's size and date. If 1C re-exports a zip
     with the same name but new content, it is unzipped again.
  8. Only one copy of the script can run at a time (safe for Task Scheduler).

Command line options (all optional):
  --force       unzip everything again, even if already unzipped
  --dry-run     only show what would be done, change nothing
  --no-pause    do not wait for Enter at the end (for Task Scheduler)
  --source DIR  use another source folder
  --dest DIR    use another destination folder
"""

import argparse
import json
import os
import shutil
import socket
import stat
import subprocess
import sys
import tempfile
import time
import traceback
import zipfile
from datetime import datetime

# ========================= SETTINGS =========================
SOURCE_DIR = r"\\192.168.1.101\1c_reports\22.Запись для маркетинга"
DEST_DIR = r"D:\audit automation\01 Marketing Report\00 Unzip files"

# Login for the server. Leave both empty to use your normal Windows login
# (or the login you already saved in Windows Explorer).
SERVER_USER = ""          # e.g. "Auditor", r"DOMAIN\Auditor" or r"192.168.1.101\Auditor"
SERVER_PASSWORD = ""

# True  = also look for zips in subfolders of SOURCE_DIR
INCLUDE_SUBFOLDERS = False

# True  = skip a zip if it was already unzipped AND has not changed since
# False = always extract again and overwrite
SKIP_ALREADY_UNZIPPED = True

# Zips changed less than this many seconds ago are skipped this time,
# because 1C may still be writing them. They are picked up on the next run.
MIN_FILE_AGE_SECONDS = 60

# True = if the archive contains other .zip files, unpack them too
EXTRACT_NESTED_ZIPS = True

# True = if the zip contains only one folder, put its contents directly into
# the target folder (avoids "Report\Report\file.xlsx")
FLATTEN_SINGLE_FOLDER = False

# True  = delete the original .zip on the server after a successful unzip
# False = keep the original .zip (safer, recommended)
DELETE_ZIP_AFTER_UNZIP = False

# How many times to retry if the server is not reachable / a file is busy
NETWORK_RETRIES = 3
RETRY_WAIT_SECONDS = 5

# True = wait for Enter at the end (useful when you double-click the script)
PAUSE_AT_END = True

# Log file is renamed to unzip_log.old.txt when it grows bigger than this
MAX_LOG_SIZE_MB = 5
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
LOG_FILE = os.path.join(LOG_DIR, "unzip_log.txt")
# Old versions put this marker file INTO each unzipped folder. Power Query then
# read it as a report and failed - so it is now kept in LOG_DIR instead.
MARKER_NAME = ".unzip_info.txt"
MARKERS_FILE = os.path.join(LOG_DIR, "unzip_done.json")
DEST_DIR_IN_USE = DEST_DIR
LOCK_NAME = ".unzip_running.lock"
LOCK_STALE_HOURS = 6
TEMP_PREFIX = ".unzip_tmp_"
NESTED_ZIP_MAX_DEPTH = 3
IS_WINDOWS = os.name == "nt"

# Show Russian letters correctly in the console window
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass


# ----------------------------------------------------------------- logging --
def rotate_log():
    try:
        if os.path.getsize(LOG_FILE) > MAX_LOG_SIZE_MB * 1024 * 1024:
            old = os.path.join(LOG_DIR, "unzip_log.old.txt")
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
        pass  # no permission to write the log file - just show on screen


def human_size(n):
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024 or unit == "GB":
            return f"{n:.0f} {unit}" if unit == "B" else f"{n:.1f} {unit}"
        n /= 1024


# ------------------------------------------------------------ file helpers --
def long_path(path):
    r"""On Windows add the \\?\ prefix so paths longer than 260 chars work."""
    path = os.path.abspath(path)
    if not IS_WINDOWS or path.startswith("\\\\?\\"):
        return path
    if path.startswith("\\\\"):                     # \\server\share\...
        return "\\\\?\\UNC\\" + path[2:]
    return "\\\\?\\" + path


def with_retries(action, description):
    """Run action(); retry a few times on network/file errors."""
    for attempt in range(1, NETWORK_RETRIES + 1):
        try:
            return action()
        except OSError as e:
            if attempt == NETWORK_RETRIES or getattr(e, "winerror", None) in NO_RETRY_WINERRORS:
                raise
            log(f"   {description} failed ({e}). Retry {attempt}/{NETWORK_RETRIES - 1} "
                f"in {RETRY_WAIT_SECONDS} s...")
            time.sleep(RETRY_WAIT_SECONDS)


def _remove_readonly(func, path, _exc):
    """rmtree helper: Windows cannot delete read-only files, so unlock and retry."""
    try:
        os.chmod(path, stat.S_IWRITE)
        func(path)
    except OSError:
        pass


def remove_tree(path, ignore_errors=False):
    if not os.path.isdir(long_path(path)):
        return
    key = "onexc" if sys.version_info >= (3, 12) else "onerror"
    try:
        shutil.rmtree(long_path(path), **{key: _remove_readonly})
    except OSError:
        if not ignore_errors:
            raise
    if os.path.isdir(long_path(path)) and not ignore_errors:
        raise OSError(f"could not fully delete folder (is a file open?): {path}")


# --------------------------------------------------------- server / network --
def unc_share_root(path):
    r"""\\server\share\folder -> \\server\share   (None if not a UNC path)"""
    if not path.startswith("\\\\"):
        return None
    parts = path.lstrip("\\").split("\\")
    if len(parts) < 2:
        return None
    return "\\\\" + parts[0] + "\\" + parts[1]


def server_reachable(host, port=445, timeout=3):
    """Quick check that the file-sharing port of the server answers."""
    try:
        with socket.create_connection((host, port), timeout=timeout):
            return True
    except OSError:
        return False


# Windows errors where waiting and retrying does not help
#   5 = access denied, 86 / 1326 = wrong login or password,
#   1219 = already connected with another user, 1272 = guest access blocked
NO_RETRY_WINERRORS = {5, 86, 1219, 1272, 1326}


def run_net_use(args):
    """Run 'net use ...'. Returns (exit_code, message)."""
    try:
        result = subprocess.run(["net", "use", *args], capture_output=True, text=True,
                                encoding="oem" if IS_WINDOWS else None,
                                errors="replace", timeout=60)
        return result.returncode, (result.stdout + result.stderr).strip()
    except (OSError, subprocess.TimeoutExpired) as e:
        return -1, str(e)


def connect_share(share):
    """Log in to the share with SERVER_USER / SERVER_PASSWORD (Windows 'net use')."""
    if not (IS_WINDOWS and SERVER_USER):
        return False
    host = share.lstrip("\\").split("\\")[0]

    # "Auditor" may be a domain user or a user of the server itself - try both
    if "\\" in SERVER_USER or "@" in SERVER_USER:
        users = [SERVER_USER]
    else:
        users = [SERVER_USER, f"{host}\\{SERVER_USER}"]

    msg = ""
    for user in users:
        log(f"Logging in to {share} as {user} ...")
        for attempt in range(2):
            code, msg = run_net_use([share, SERVER_PASSWORD, f"/user:{user}", "/persistent:no"])
            if code == 0:
                log("   Logged in.")
                return True
            if "1219" in msg and attempt == 0:
                # An old (guest) connection to this server is in the way - close it
                log("   Old connection to the server found - closing it and trying again...")
                run_net_use([share, "/delete", "/y"])
                run_net_use([f"\\\\{host}\\IPC$", "/delete", "/y"])
                continue
            break
        log(f"   Could not log in: {msg}")

    if "1326" in msg or "86" in msg.split():
        log("   Wrong user name or password - check SERVER_USER / SERVER_PASSWORD.")
    elif "1219" in msg:
        log("   Windows is still connected to this server with another login.")
        log("   Close all Explorer windows of the server (or restart the PC) and run again.")
    return False


def open_source(source_dir):
    """Make sure the source folder can be opened. Returns True/False."""
    share = unc_share_root(source_dir)
    if share:
        host = share.lstrip("\\").split("\\")[0]
        if not server_reachable(host):
            log(f"ERROR: server {host} does not answer (port 445).")
            log("   Check the network / VPN, and that the server is switched on.")
            return False

        # Log in with the user name / password from the settings (if given)
        if SERVER_USER and IS_WINDOWS:
            try:
                os.listdir(source_dir)          # already logged in?
            except OSError:
                if not connect_share(share):
                    log("ERROR: could not log in to the server.")
                    return False

    try:
        with_retries(lambda: os.listdir(source_dir), "Opening server folder")
        return True
    except OSError as e:
        log(f"ERROR: cannot open the server folder: {e}")
        if getattr(e, "winerror", None) == 1272 and not SERVER_USER:
            log("   The server only allows GUEST access, and Windows blocks that.")
            log("   Fill in SERVER_USER and SERVER_PASSWORD at the top of this script.")
        elif getattr(e, "winerror", None) in (2, 3, 53, 67):
            log("   The folder name may be wrong - check SOURCE_DIR at the top of this script.")
        elif SERVER_USER:
            log("   Logged in, but this user cannot open the folder - "
                "ask the server admin to give it read access.")
        return False


# ------------------------------------------------------------- zip helpers --
def fix_name(info):
    """Fix Russian file names inside zips made by Windows/1C."""
    name = info.filename
    if info.flag_bits & 0x800:  # name is marked as UTF-8 - already correct
        return name
    try:
        raw = name.encode("cp437")
    except UnicodeEncodeError:
        return name
    # Some programs write UTF-8 without setting the flag - try that first
    try:
        return raw.decode("utf-8")
    except UnicodeDecodeError:
        pass
    try:
        return raw.decode("cp866")  # classic Windows / 1C Russian zip
    except UnicodeDecodeError:
        return name


_BAD_CHARS = '<>:"|?*'
_RESERVED = {"CON", "PRN", "AUX", "NUL",
             *(f"COM{i}" for i in range(1, 10)), *(f"LPT{i}" for i in range(1, 10))}


def safe_part(part):
    """Make one folder/file name valid for Windows."""
    part = "".join("_" if (c in _BAD_CHARS or ord(c) < 32) else c for c in part)
    part = part.rstrip(" .")
    if part.split(".")[0].upper() in _RESERVED:
        part = "_" + part
    return part or "_"


def safe_relative_path(name):
    """Turn a name from the zip into a safe relative path (or None to skip it)."""
    parts = name.replace("\\", "/").split("/")
    clean = []
    for p in parts:
        if p in ("", "."):
            continue
        if p == "..":
            return None          # tries to escape the folder - unsafe
        clean.append(safe_part(p))
    if not clean or ":" in parts[0]:
        return None
    return os.path.join(*clean)


def uncompressed_size(zip_path):
    with zipfile.ZipFile(zip_path) as zf:
        return sum(i.file_size for i in zf.infolist())


def extract_zip(zip_path, target_dir, depth=0):
    """Extract zip_path into target_dir. Returns number of files written."""
    count = 0
    with zipfile.ZipFile(long_path(zip_path)) as zf:
        bad = zf.testzip()
        if bad:
            raise zipfile.BadZipFile(f"corrupted entry inside archive: {bad}")

        for info in zf.infolist():
            name = fix_name(info)
            rel = safe_relative_path(name)
            if rel is None:
                log(f"   Skipped unsafe path: {name}")
                continue
            out_path = os.path.join(target_dir, rel)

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

    if EXTRACT_NESTED_ZIPS and depth < NESTED_ZIP_MAX_DEPTH:
        count += extract_nested(target_dir, depth + 1)
    return count


def extract_nested(folder, depth):
    """Unpack .zip files found inside an extracted folder (zip inside zip)."""
    count = 0
    for root, _dirs, files in os.walk(long_path(folder)):
        for f in files:
            if not f.lower().endswith(".zip"):
                continue
            inner = os.path.join(root, f)
            inner_target = os.path.join(root, os.path.splitext(f)[0].strip())
            if os.path.exists(inner_target):
                inner_target += "_zip"
            try:
                os.makedirs(inner_target, exist_ok=True)
                n = extract_zip(inner, inner_target, depth)
                os.remove(inner)
                count += n - 1   # the inner zip itself is replaced by its files
            except (zipfile.BadZipFile, OSError) as e:
                log(f"   Could not unpack inner zip {f} ({e}) - kept as it is")
                remove_tree(inner_target, ignore_errors=True)
    return count


def flatten_single_folder(folder):
    """If folder holds only one sub-folder, move that sub-folder's contents up."""
    entries = [e for e in os.listdir(long_path(folder)) if e != MARKER_NAME]
    if len(entries) != 1:
        return
    only = os.path.join(folder, entries[0])
    if not os.path.isdir(long_path(only)):
        return
    temp = only + ".__flatten__"
    os.rename(long_path(only), long_path(temp))
    for e in os.listdir(long_path(temp)):
        os.rename(long_path(os.path.join(temp, e)), long_path(os.path.join(folder, e)))
    os.rmdir(long_path(temp))


# ------------------------------------------------------------ marker files --
def zip_signature(zip_path):
    """Size + modified time of the zip - used to detect re-exported files."""
    st = os.stat(zip_path)
    return f"{st.st_size}|{int(st.st_mtime)}"


def _load_markers():
    try:
        with open(MARKERS_FILE, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def _save_markers(markers):
    tmp = MARKERS_FILE + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(markers, f, ensure_ascii=False, indent=1, sort_keys=True)
    os.replace(tmp, MARKERS_FILE)


def _marker_key(folder):
    return os.path.normcase(os.path.relpath(folder, DEST_DIR_IN_USE))


def read_marker(folder):
    """Signature of the zip this folder was made from (None = not known)."""
    return _load_markers().get(_marker_key(folder))


def write_marker(folder, signature):
    markers = _load_markers()
    markers[_marker_key(folder)] = signature
    _save_markers(markers)


def move_old_markers(dest_dir):
    """Take the marker files that old versions put INTO the unzipped folders
    (Power Query read them as reports and got stuck), remember their content
    in LOG_DIR and delete them."""
    markers = _load_markers()
    moved = 0
    for root, _dirs, files in os.walk(long_path(dest_dir)):
        if MARKER_NAME not in files:
            continue
        path = os.path.join(root, MARKER_NAME)
        try:
            with open(path, encoding="utf-8") as f:
                signature = f.read().strip()
            folder = root[4:] if root.startswith("\\\\?\\") else root
            markers.setdefault(_marker_key(folder), signature)
            if IS_WINDOWS:
                try:
                    import ctypes
                    ctypes.windll.kernel32.SetFileAttributesW(path, 0x80)   # NORMAL
                except Exception:
                    pass
            os.remove(path)
            moved += 1
        except OSError as e:
            log(f"   Could not remove old marker {path}: {e}")
    if moved:
        _save_markers(markers)
        log(f"Removed {moved} old marker file(s) '{MARKER_NAME}' from the unzipped folders "
            "(they confused Power Query).")


# -------------------------------------------------------------- lock file --
def acquire_lock(dest_dir):
    """Prevent two copies of the script from working at the same time."""
    lock = os.path.join(LOG_DIR, LOCK_NAME)
    try:
        if os.path.exists(lock) and time.time() - os.path.getmtime(lock) > LOCK_STALE_HOURS * 3600:
            os.remove(lock)  # left over from a crashed run
        fd = os.open(lock, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
        os.write(fd, f"pid={os.getpid()} started={datetime.now():%Y-%m-%d %H:%M:%S}".encode())
        os.close(fd)
        return lock
    except FileExistsError:
        return None


def release_lock(lock):
    try:
        os.remove(lock)
    except OSError:
        pass


# -------------------------------------------------------------- main work --
def find_zips(source_dir):
    """Return a sorted list of zip paths relative to source_dir."""
    result = []
    if INCLUDE_SUBFOLDERS:
        for root, _dirs, files in os.walk(source_dir):
            for f in files:
                if f.lower().endswith(".zip"):
                    result.append(os.path.relpath(os.path.join(root, f), source_dir))
    else:
        for f in os.listdir(source_dir):
            if f.lower().endswith(".zip") and os.path.isfile(os.path.join(source_dir, f)):
                result.append(f)
    return sorted(result, key=str.lower)


def process_zip(rel_name, source_dir, dest_dir, temp_dir, opts):
    """Returns 'done', 'skipped' or 'waiting'. Raises on error."""
    zip_path = os.path.join(source_dir, rel_name)
    rel_folder = os.path.splitext(rel_name)[0]
    target_dir = os.path.join(dest_dir, *[safe_part(p.strip()) for p in rel_folder.split(os.sep)])
    partial_dir = target_dir + ".partial"
    old_dir = target_dir + ".old"

    st = with_retries(lambda: os.stat(zip_path), f"Reading {rel_name}")
    signature = f"{st.st_size}|{int(st.st_mtime)}"

    # 1C may still be writing this file - come back next time
    age = time.time() - st.st_mtime
    if age < MIN_FILE_AGE_SECONDS:
        log(f"Waiting (changed {int(age)} s ago, 1C may still be writing): {rel_name}")
        return "waiting"

    if SKIP_ALREADY_UNZIPPED and not opts.force and os.path.isdir(long_path(target_dir)):
        old = read_marker(target_dir)
        if old == signature or old is None:
            # old is None = folder made by the previous version of the script
            log(f"Skipped (already unzipped): {rel_name}")
            return "skipped"
        log(f"Zip changed on server, unzipping again: {rel_name}")

    if opts.dry_run:
        log(f"[dry run] would unzip: {rel_name}  ->  {target_dir}")
        return "done"

    # 1. Copy zip from server to local temp folder and check the copy
    local_zip = os.path.join(temp_dir, os.path.basename(rel_name))
    with_retries(lambda: shutil.copy2(zip_path, local_zip), f"Copying {rel_name}")
    if os.path.getsize(local_zip) != st.st_size:
        raise OSError("copied file has a different size than on the server "
                      "(file changed during copy?) - will retry next run")

    try:
        # 2. Enough free space?
        need = uncompressed_size(local_zip)
        free = shutil.disk_usage(dest_dir).free
        if need * 1.1 > free:
            raise OSError(f"not enough disk space: need {human_size(need)}, "
                          f"free {human_size(free)}")

        # 3. Extract into a temporary ".partial" folder
        remove_tree(partial_dir)
        os.makedirs(long_path(partial_dir))
        try:
            count = extract_zip(local_zip, partial_dir)
            if FLATTEN_SINGLE_FOLDER:
                flatten_single_folder(partial_dir)
        except Exception:
            remove_tree(partial_dir, ignore_errors=True)
            raise
    finally:
        try:
            os.remove(local_zip)
        except OSError:
            pass

    # 4. Swap the new folder in. Old folder is moved aside first, so if a file
    #    in it is open (Excel), nothing is lost and the old version stays.
    remove_tree(old_dir, ignore_errors=True)
    if os.path.isdir(long_path(target_dir)):
        try:
            os.rename(long_path(target_dir), long_path(old_dir))
        except OSError as e:
            remove_tree(partial_dir, ignore_errors=True)
            raise OSError(f"cannot replace the old folder - close any open files from "
                          f"'{target_dir}' and run again ({e})")
    os.makedirs(long_path(os.path.dirname(target_dir)), exist_ok=True)
    os.rename(long_path(partial_dir), long_path(target_dir))
    remove_tree(old_dir, ignore_errors=True)
    write_marker(target_dir, signature)

    log(f"OK: {rel_name}  ->  {target_dir}  ({count} files, {human_size(need)})")

    if DELETE_ZIP_AFTER_UNZIP:
        with_retries(lambda: os.remove(zip_path), f"Deleting {rel_name}")
        log(f"   Deleted original on server: {rel_name}")

    return "done"


def cleanup_leftovers(dest_dir):
    """Remove temp folders left by an earlier crashed run."""
    for entry in os.listdir(dest_dir):
        path = os.path.join(dest_dir, entry)
        if entry.startswith(TEMP_PREFIX) or entry.endswith(".partial"):
            if os.path.isdir(path):
                remove_tree(path, ignore_errors=True)


def main(opts):
    source_dir, dest_dir = opts.source, opts.dest
    rotate_log()
    log("=" * 60)
    log("Start unzipping" + ("  [DRY RUN - nothing will be changed]" if opts.dry_run else ""))
    log(f"From: {source_dir}")
    log(f"To:   {dest_dir}")

    if not open_source(source_dir):
        return 1

    try:
        os.makedirs(dest_dir, exist_ok=True)
    except OSError as e:
        log(f"ERROR: cannot create destination folder: {e}")
        return 1

    global DEST_DIR_IN_USE
    DEST_DIR_IN_USE = dest_dir
    lock = acquire_lock(dest_dir)
    if not lock:
        log("Another copy of this script is already running - exiting.")
        log(f"(If that is not true, delete the file {os.path.join(LOG_DIR, LOCK_NAME)})")
        return 1

    started = time.time()
    done = skipped = waiting = 0
    errors = []
    try:
        cleanup_leftovers(dest_dir)
        old_lock = os.path.join(dest_dir, LOCK_NAME)     # left by old versions
        if os.path.exists(old_lock):
            try:
                os.remove(old_lock)
            except OSError:
                pass
        move_old_markers(dest_dir)

        zips = with_retries(lambda: find_zips(source_dir), "Listing server folder")
        if not zips:
            log("No .zip files found.")
            return 0
        log(f"Found {len(zips)} zip file(s)")

        with tempfile.TemporaryDirectory(prefix=TEMP_PREFIX, dir=LOG_DIR) as temp_dir:
            for i, rel_name in enumerate(zips, 1):
                print(f"[{i}/{len(zips)}] ", end="")
                try:
                    result = process_zip(rel_name, source_dir, dest_dir, temp_dir, opts)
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
    finally:
        release_lock(lock)

    log(f"Finished in {time.time() - started:.0f} s. Unzipped: {done}, skipped: {skipped}, "
        f"waiting: {waiting}, errors: {len(errors)}")
    if errors:
        log("Files with errors (will be tried again next run):")
        for name in errors:
            log(f"   - {name}")
    return 1 if errors else 0


def parse_args():
    p = argparse.ArgumentParser(description="Unzip 1C marketing reports from the server.")
    p.add_argument("--force", action="store_true", help="unzip everything again")
    p.add_argument("--dry-run", action="store_true", help="only show what would be done")
    p.add_argument("--no-pause", action="store_true", help="do not wait for Enter at the end")
    p.add_argument("--source", default=SOURCE_DIR, help="source folder with .zip files")
    p.add_argument("--dest", default=DEST_DIR, help="destination folder")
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
