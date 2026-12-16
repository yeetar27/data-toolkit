"""watch: save a file into one folder and the right report appears. Nothing else to do.

    python toolkit.py watch

It keeps an eye on one inbox folder (default: the 'Statement Inbox' folder inside the toolkit folder). When a file lands there it
  1. waits until the download has finished (it never touches half-downloaded files),
  2. works out what the file is: a bank statement (PDF, CSV or Excel), a contact list, or any other table,
  3. runs the matching tool and saves the report in the "Reports" folder,
  4. files the original in "Done" (or in "Needs attention", with a note saying why, if something went wrong).
When you edit my_rules.csv or budget.csv it rebuilds the statement reports by itself.
Stop it any time with Ctrl+C or by closing the window.
"""
import argparse
import contextlib
import io
import os
import shutil
import signal
import sys
import threading
import time
import traceback
from datetime import datetime
from pathlib import Path

from . import clean, contacts, finance, learn, pdfstatement
from .common import read_raw, read_table

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_FOLDER = Path(__file__).resolve().parent.parent / "Statement Inbox"      # lives inside the toolkit folder
SUPPORTED = {".csv", ".xlsx", ".xlsm", ".xls", ".pdf"}
TEMPORARY = {".crdownload", ".part", ".partial", ".tmp", ".download", ".opdownload", ".temp"}
REPORTS, DONE, ATTENTION = "Reports", "Done", "Needs attention"
LOCK_NAME = ".watcher.lock"
LOCK_MAX_AGE = 20           # seconds: a lock newer than this means another watcher is running

HOW_IT_WORKS = """HOW THIS FOLDER WORKS
=====================
Save a bank statement (PDF, CSV or Excel) in THIS folder, while the Data Toolkit watcher is running.
A finished report appears in the "Reports" folder within a few seconds.

  Reports          your finished Excel reports
  Done             the original files, once they have been turned into reports
  Needs attention  files that could not be read, with a .problem.txt note saying why

To try a file from "Needs attention" again, move it back into this folder (not into a sub-folder).
Keep this folder OUTSIDE your GitHub project. Never upload real statements or reports.
"""


# --------------------------------------------------------------------------
# Small helpers
# --------------------------------------------------------------------------

def stamp():
    return datetime.now().strftime("%H:%M:%S")


def say(message=""):
    """Print without ever crashing on a file name the Windows console cannot display."""
    try:
        print(message, flush=True)
    except UnicodeEncodeError:
        encoding = getattr(sys.stdout, "encoding", None) or "ascii"
        print(str(message).encode(encoding, errors="replace").decode(encoding, errors="replace"), flush=True)


NOTIFY = None            # set in hidden mode: shows a pop-up so problems are not invisible


def notify(title, text, block=False):
    """Show a Windows pop-up message (only on Windows; elsewhere it just prints)."""
    if sys.platform != "win32":
        say(f"{title}: {text}")
        return

    def show():
        import ctypes
        ctypes.windll.user32.MessageBoxW(0, str(text), str(title), 0x40 | 0x1000)    # information icon, always on top
    if block:
        show()
    else:
        threading.Thread(target=show, daemon=True).start()


def gui_password_prompt(file_name, attempt):
    """Small pop-up asking for a PDF password (used when there is no black window). None if cancelled."""
    try:
        import tkinter
        from tkinter import simpledialog
    except ImportError:
        return None
    root = tkinter.Tk()
    root.withdraw()
    try:
        root.attributes("-topmost", True)
    except tkinter.TclError:
        pass
    wrong = "That password did not work. " if attempt else ""
    try:
        return simpledialog.askstring("Password needed", f"{wrong}{file_name} is password protected.\n"
                                      "Type its password (it is not saved):", show="*", parent=root)
    finally:
        root.destroy()


def start_hidden_logging(folder):
    """No black window: send everything that would be printed to watch_window.log instead."""
    log = Path(folder) / "watch_window.log"
    try:
        if log.exists() and log.stat().st_size > 1_000_000:
            log.replace(log.with_name("watch_window.old.log"))
    except OSError:
        pass
    handle = open(log, "a", buffering=1, encoding="utf-8", errors="replace")
    previous = (sys.stdout, sys.stderr)
    sys.stdout = sys.stderr = handle
    return handle, previous


class Heartbeat(threading.Thread):
    """Keeps the lock file fresh on its own, so a pop-up waiting for a password never looks like a crash."""

    def __init__(self, lock, every=5.0):
        super().__init__(daemon=True)
        self.lock, self.every, self.stopper = lock, every, threading.Event()

    def run(self):
        while not self.stopper.wait(self.every):
            touch_lock(self.lock)


def stop_running(folder):
    """Stop a watcher that is running without a window (used by the Stop button)."""
    lock = Path(folder) / LOCK_NAME
    if not lock.exists():
        say("Automatic reports are not running.")
        return
    try:
        fresh = time.time() - lock.stat().st_mtime < LOCK_MAX_AGE
        pid = int(lock.read_text().strip() or 0)
    except (OSError, ValueError):
        fresh, pid = False, 0
    stopped = False
    if fresh and pid and pid != os.getpid():                 # only a lock that is being kept alive belongs to a live watcher
        try:
            os.kill(pid, signal.SIGTERM)
            stopped = True
        except OSError:
            pass
    try:
        lock.unlink()
    except OSError:
        pass
    say("Automatic reports stopped." if stopped else "Automatic reports were not running (cleaned up).")


def unique_path(folder, name):
    """folder/name, or folder/name (1).ext etc. if that already exists. Never overwrites."""
    target = Path(folder) / name
    if not target.exists():
        return target
    stem, suffix = target.stem, target.suffix
    n = 1
    while True:
        candidate = target.with_name(f"{stem} ({n}){suffix}")
        if not candidate.exists():
            return candidate
        n += 1


def move_with_retry(src, dst, tries=6):
    """Move a file, retrying briefly: Windows virus scanners sometimes hold a new file for a second."""
    for attempt in range(tries):
        try:
            shutil.move(str(src), str(dst))
            return
        except PermissionError:
            if attempt == tries - 1:
                raise
            time.sleep(1)


def setup_folders(folder):
    for sub in (REPORTS, DONE, ATTENTION):
        (folder / sub).mkdir(parents=True, exist_ok=True)
    note = folder / "HOW THIS FOLDER WORKS.txt"
    if not note.exists():
        note.write_text(HOW_IT_WORKS.replace("\n", "\r\n"), encoding="utf-8")


def is_candidate(path):
    """A file we should look at: a normal, visible, supported file (not a temp/partial download)."""
    name = path.name
    if not path.is_file() or name.startswith((".", "~$")):
        return False
    suffix = path.suffix.lower()
    return suffix in SUPPORTED and suffix not in TEMPORARY


def ready_files(folder, state, min_age=2.0, need_repeat=True, now=None):
    """Files in the inbox whose download looks finished.

    A file is ready when its size and modified time have not changed since the previous check,
    it is at least min_age seconds old, and it can be opened for reading.
    """
    now = time.time() if now is None else now
    ready, seen = [], set()
    for path in sorted(Path(folder).iterdir()):
        if not is_candidate(path):
            continue
        try:
            info = path.stat()
        except OSError:
            continue
        key = (info.st_size, info.st_mtime_ns)
        seen.add(path)
        unchanged = state.get(path) == key
        state[path] = key
        if info.st_size == 0 or now - info.st_mtime < min_age:
            continue
        if need_repeat and not unchanged:
            continue
        try:
            with open(path, "rb"):
                pass
        except OSError:
            continue                                  # still being written or locked by another program
        ready.append(path)
    for gone in [p for p in state if p not in seen]:
        del state[gone]
    return ready


# --------------------------------------------------------------------------
# Working out what a file is, and running the right tool
# --------------------------------------------------------------------------

def identify(path):
    """'statement' (bank/card statement), 'contacts' (a contact list) or 'table' (any other spreadsheet)."""
    if Path(path).suffix.lower() == ".pdf":
        return "statement"
    raw = read_raw(path)
    header_row, _ = finance.find_header_row(raw)
    if header_row is not None:
        return "statement"
    try:
        df, _, _ = read_table(path)
    except SystemExit:
        return "table"
    cols = set(contacts.detect_columns(list(df.columns)))
    if ({"email", "phone"} & cols) and ({"name", "first"} & cols):
        return "contacts"
    return "table"


KIND_LABEL = {"statement": "bank statement", "contacts": "contact list", "table": "spreadsheet"}


def report_path(folder, kind, done_path):
    suffix = "_report.xlsx" if kind == "statement" else "_clean.xlsx"
    return Path(folder) / REPORTS / f"{Path(done_path).stem}{suffix}"


def parse_for(module, argv):
    parser = argparse.ArgumentParser()
    module.add_arguments(parser)
    return parser.parse_args(argv)


def run_tool(kind, source, output):
    """Run the matching tool exactly as if it had been typed on the command line."""
    source, output = str(source), str(output)
    if kind == "statement":
        argv = [source, "-o", output]
        budget = ROOT / "budget.csv"
        if budget.exists():
            argv += ["--budget", str(budget)]
        finance.run(parse_for(finance, argv))
    elif kind == "contacts":
        contacts.run(parse_for(contacts, [source, "-o", output]))
    else:
        clean.run(parse_for(clean, [source, "-o", output]))


def capture(function, *args):
    """Run a tool and return (printed text, error text or None). Tools quit with sys.exit(message) on problems."""
    out = io.StringIO()
    error = None
    try:
        with contextlib.redirect_stdout(out):
            function(*args)
    except SystemExit as exit_signal:
        code = exit_signal.code
        if code not in (None, 0):
            error = str(code)
    except KeyboardInterrupt:
        raise
    except Exception as exc:                                  # a bug or an odd file: report it, keep watching
        error = f"unexpected problem ({type(exc).__name__}: {exc})"
    return out.getvalue(), error


def short_summary(text, kind="statement"):
    """The few lines worth showing in the window; the full output goes to watch_log.txt."""
    keep = []
    for line in text.splitlines():
        plain = line.strip()
        if kind == "statement":
            wanted = line.startswith(("Read ", "Income:", "Spending:", "Net:")) or "Uncategorised" in line \
                or "WARNING" in line.upper()
            if line.startswith("  - ") and "WARNING" not in line.upper():
                wanted = False
        else:                                                   # contacts and plain spreadsheets: show the result lines
            wanted = line.startswith("  - ") and not plain.startswith("- Column") or "WARNING" in line.upper()
            if plain.startswith("Saved to"):
                wanted = False
        if wanted:
            keep.append("    " + plain)
    seen, result = set(), []
    for line in keep:                                         # the finance tool prints a warning twice
        if line not in seen:
            seen.add(line)
            result.append(line)
    return "\n".join(result[:8])


def log_to_file(folder, title, text):
    with open(Path(folder) / "watch_log.txt", "a", encoding="utf-8") as f:
        f.write(f"[{datetime.now():%Y-%m-%d %H:%M:%S}] {title}\n{text.rstrip()}\n\n")


# --------------------------------------------------------------------------
# Handling one new file / redoing a finished one
# --------------------------------------------------------------------------

def send_to_attention(folder, path, message):
    target = unique_path(Path(folder) / ATTENTION, path.name)
    try:
        move_with_retry(path, target)
    except OSError as err:
        say(f"[{stamp()}] {path.name}: problem ({message}) and I could not move the file: {err}")
        return
    target.with_name(target.name + ".problem.txt").write_text(
        f"{target.name} could not be turned into a report.\r\n\r\nWhy: {message}\r\n\r\n"
        "To try again, fix the problem and move the file back into the Statement Inbox folder.\r\n",
        encoding="utf-8")
    say(f"[{stamp()}] {path.name}: could not read it.")
    say(f"    Why: {message}")
    say(f"    Moved to '{ATTENTION}' with a note. To retry, move it back into the inbox.")
    log_to_file(folder, f"PROBLEM {path.name}", message)
    if NOTIFY:
        NOTIFY("Data Toolkit: could not read a file",
               f"{path.name}\n\n{message}\n\nIt was moved to the 'Needs attention' folder.")


def handle_new_file(folder, path, open_report=False):
    say(f"[{stamp()}] New file: {path.name}")
    try:
        kind = identify(path)
    except SystemExit as exit_signal:
        return send_to_attention(folder, path, str(exit_signal.code))
    except Exception as exc:
        return send_to_attention(folder, path, f"I could not open it ({type(exc).__name__}: {exc})")
    say(f"    Looks like a {KIND_LABEL[kind]}. Building the report...")
    done_path = unique_path(Path(folder) / DONE, path.name)
    output = unique_path(Path(folder) / REPORTS, report_path(folder, kind, done_path).name)
    text, error = capture(run_tool, kind, path, output)
    if error:
        return send_to_attention(folder, path, error)
    try:
        move_with_retry(path, done_path)
    except OSError as err:
        say(f"    The report was saved, but I could not move the original out of the inbox ({err}).")
        say("    Move it to the 'Done' folder yourself so it is not processed twice.")
    summary = short_summary(text, kind)
    if summary:
        say(summary)
    say(f"    Report: {output}")
    log_to_file(folder, f"OK {path.name} ({KIND_LABEL[kind]}) -> {output.name}", text)
    if open_report and hasattr(os, "startfile"):
        try:
            os.startfile(str(output))                          # Windows only: open it in Excel
        except OSError:
            pass


def redo_statement(folder, done_file):
    """Rebuild one statement's report after rules changed. Returns 'ok', 'locked' or 'failed'."""
    try:
        if identify(done_file) != "statement":
            return "skip"
    except (SystemExit, Exception):
        return "skip"
    output = report_path(folder, "statement", done_file)
    text, error = capture(run_tool, "statement", done_file, output)
    if error:
        if "open in Excel" in error:
            return "locked"
        say(f"    Could not rebuild {output.name}: {error}")
        log_to_file(folder, f"REDO PROBLEM {done_file.name}", error)
        return "failed"
    log_to_file(folder, f"REDO {done_file.name} -> {output.name}", text)
    say(f"    Rebuilt {output.name}")
    return "ok"


def learn_from_reports(folder, seen, immediate=False):
    """If you typed categories into a report's 'Uncategorised' sheet and saved it, save them as rules.

    `seen` remembers each report's last-seen state. A report is only read once it has stopped changing
    (two checks in a row), so a half-saved file is never read."""
    reports = Path(folder) / REPORTS
    if not reports.is_dir():
        return
    for path in sorted(reports.glob("*.xlsx")):
        if path.name.startswith("~$"):
            continue
        try:
            info = path.stat()
        except OSError:
            continue
        stamp_now = (info.st_mtime_ns, info.st_size)
        entry = seen.setdefault(path, {"last": None, "done": None, "warned": 0.0})
        if entry["last"] != stamp_now:
            entry["last"] = stamp_now
            if not immediate:
                continue                                    # changed just now: wait one more check
        if entry["done"] == stamp_now:
            continue
        try:
            new_rules, problems = learn.learn_from_report(path, rules_path=ROOT / "my_rules.csv")
        except PermissionError:
            if time.time() - entry["warned"] > 60:
                entry["warned"] = time.time()
                say(f"[{stamp()}] I could not save your categories because my_rules.csv is open in another "
                    "program (probably Excel). Close it and I will try again.")
            continue                                        # not marked done: try again next check
        except Exception as exc:                            # an unreadable or half-written report: wait for the next save
            entry["done"] = stamp_now
            say(f"[{stamp()}] Could not read {path.name} to look for your categories ({type(exc).__name__}). "
                "Save it again if you typed any.")
            continue
        entry["done"] = stamp_now
        if new_rules:
            say(f"[{stamp()}] Saved {len(new_rules)} new rule(s) from {path.name}:")
            for keyword, category in new_rules:
                say(f"    {keyword}  ->  {category}")
            say("    Your reports will update in a few seconds.")
            if NOTIFY:
                NOTIFY("Data Toolkit: categories saved",
                       f"Saved {len(new_rules)} new rule(s) in my_rules.csv. Your reports are updating now.")
        for problem in problems:
            say(f"    Skipped: {problem}")
        if problems and NOTIFY:
            NOTIFY("Data Toolkit: some categories were skipped", "\n\n".join(problems[:4]))


def rules_signature():
    """Changes whenever the user edits the rules or budget (or the toolkit's own rules)."""
    paths = [Path.cwd() / "my_rules.csv", ROOT / "my_rules.csv", ROOT / "budget.csv", ROOT / "rules" / "categories.csv"]
    result = []
    for p in paths:
        try:
            result.append(p.stat().st_mtime_ns)
        except OSError:
            result.append(None)
    return tuple(result)


# --------------------------------------------------------------------------
# One watcher at a time
# --------------------------------------------------------------------------

def acquire_lock(folder):
    lock = Path(folder) / LOCK_NAME
    if lock.exists() and time.time() - lock.stat().st_mtime < LOCK_MAX_AGE:
        sys.exit("Another watcher window is already running for this folder. Close it first, or just use that one.")
    lock.write_text(str(os.getpid()))
    return lock


def touch_lock(lock):
    try:
        lock.write_text(str(os.getpid()))
    except OSError:
        pass


# --------------------------------------------------------------------------
# Command line
# --------------------------------------------------------------------------

def add_arguments(p):
    p.add_argument("--folder", help=f"Inbox folder to watch (default: {DEFAULT_FOLDER})")
    p.add_argument("--interval", type=float, default=3.0, help="Seconds between checks (default 3)")
    p.add_argument("--once", action="store_true",
                   help="Process what is in the folder right now, then stop (instead of watching)")
    p.add_argument("--no-open", action="store_true", help="Do not open each new report in Excel automatically")
    p.add_argument("--hidden", action="store_true",
                   help="Run without a window: messages go to watch_window.log and problems show as pop-ups")
    p.add_argument("--stop", action="store_true", help="Stop a watcher that is running without a window")
    p.add_argument("--no-start-message", action="store_true",
                   help="With --hidden: do not show the 'now running' pop-up when starting")


def note_ignored(folder, told):
    for path in sorted(Path(folder).iterdir()):
        if path.is_file() and not path.name.startswith((".", "~$")) and path.name != "watch_log.txt" \
                and path.name != "HOW THIS FOLDER WORKS.txt" and path.suffix.lower() not in SUPPORTED \
                and path.suffix.lower() not in TEMPORARY and path not in told:
            told.add(path)
            say(f"[{stamp()}] Ignoring {path.name}: I only read PDF, CSV and Excel files.")


def process_pending(folder, state, args, first_pass=False):
    need_repeat = not (args.once and first_pass)
    min_age = 0.0 if args.once else 2.0
    for path in ready_files(folder, state, min_age=min_age, need_repeat=need_repeat):
        handle_new_file(folder, path, open_report=not args.no_open and not args.once)


def run(args):
    global NOTIFY
    folder = Path(args.folder).expanduser() if args.folder else DEFAULT_FOLDER
    if getattr(args, "stop", False):
        return stop_running(folder)
    setup_folders(folder)
    hidden = getattr(args, "hidden", False) or sys.stdout is None              # pythonw.exe (no window) has no stdout at all
    logfile = previous_streams = None
    if hidden:
        logfile, previous_streams = start_hidden_logging(folder)
        NOTIFY = notify
        pdfstatement.PASSWORD_PROMPT = gui_password_prompt
    try:
        lock = acquire_lock(folder)
    except SystemExit as exit_signal:
        if hidden:
            notify("Data Toolkit", str(exit_signal.code), block=True)
        raise
    beat = Heartbeat(lock)
    beat.start()
    if hidden and not getattr(args, "no_start_message", False):
        notify("Data Toolkit: automatic reports are ON",
               f"Save your bank statements (PDF, CSV or Excel) into:\n{folder}\n\n"
               "Reports appear in its 'Reports' folder.\nThere is no window. To switch it off, "
               "double-click 'Stop automatic reports'.")
    try:
        _watch(args, folder, lock)
    except Exception as exc:
        say(f"[{stamp()}] The automatic reports stopped because of an unexpected error:")
        say(traceback.format_exc())
        if hidden:
            notify("Data Toolkit stopped", f"Automatic reports stopped unexpectedly:\n{type(exc).__name__}: {exc}\n\n"
                   "Double-click 'Start automatic reports - no window' to start again. Details are in watch_window.log.",
                   block=True)
        raise
    finally:
        beat.stopper.set()
        NOTIFY = None
        pdfstatement.PASSWORD_PROMPT = None
        if logfile is not None:
            sys.stdout, sys.stderr = previous_streams
            logfile.close()


def _watch(args, folder, lock):
    say("=" * 66)
    say(" DATA TOOLKIT: AUTOMATIC REPORTS")
    say("=" * 66)
    say(f" Watching: {folder}")
    say(f" Reports appear in: {folder / REPORTS}")
    say(" Just save a bank statement (PDF, CSV or Excel) into the watched folder.")
    say(" Leave this window open. Press Ctrl+C or close it to stop.")
    say("=" * 66)
    try:
        import importlib
        importlib.import_module("pdfplumber")
    except ImportError:
        say(" NOTE: PDF statements need one extra library. Close this window and run:  pip install pdfplumber")
        say(" (CSV and Excel files work without it.)")
    state, pending, signature, last_locked_note, told = {}, set(), rules_signature(), 0.0, set()
    learned = {}
    last_seen_signature = signature
    last_problem, last_problem_time = None, 0.0
    try:
        first = True
        while True:
            touch_lock(lock)
            try:
                note_ignored(folder, told)
                process_pending(folder, state, args, first_pass=first)
                learn_from_reports(folder, learned, immediate=args.once)
            except Exception as exc:                            # never let one surprise stop the watcher
                if str(exc) != last_problem or time.time() - last_problem_time > 60:
                    say(f"[{stamp()}] Unexpected problem ({type(exc).__name__}: {exc}). Still watching.")
                    last_problem, last_problem_time = str(exc), time.time()
            first = False
            current = rules_signature()
            settled = current == last_seen_signature            # unchanged since the previous check: the save has finished
            last_seen_signature = current
            if current != signature and settled:
                signature = current
                pending = {p for p in (folder / DONE).iterdir() if p.is_file() and p.suffix.lower() in SUPPORTED}
                if pending:
                    say(f"[{stamp()}] Your rules or budget changed. Rebuilding {len(pending)} report(s)...")
            for done_file in sorted(pending):
                outcome = redo_statement(folder, done_file)
                if outcome == "locked":
                    if time.time() - last_locked_note > 30:
                        last_locked_note = time.time()
                        say(f"    {report_path(folder, 'statement', done_file).name} is open in Excel. "
                            "Close it and I will rebuild it.")
                    break                                       # try again on the next check
                pending.discard(done_file)
            if args.once:
                break
            time.sleep(args.interval)
    except KeyboardInterrupt:
        say("\nStopped. Run it again whenever you want automatic reports.")
    finally:
        try:
            lock.unlink()
        except OSError:
            pass
