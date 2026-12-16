"""Files tool: tidy a messy folder (like Downloads) into sub-folders.

Safe by design:
  - Nothing moves unless you add --apply (the default is a preview).
  - Every move is written to organise_log.json, so --undo puts everything back.
  - Existing files are never overwritten (clashes get " (1)" added).
  - It only looks at files directly inside the folder, never inside sub-folders.
"""
import csv
import json
import shutil
import sys
import time
from collections import defaultdict
from datetime import datetime
from pathlib import Path

from .common import RULES_DIR

LOG_NAME = "organise_log.json"
SKIP_NAMES = {"desktop.ini", "thumbs.db", ".ds_store", LOG_NAME}
SKIP_SUFFIXES = {".crdownload", ".part", ".partial", ".download", ".tmp", ".lnk"}
FORBIDDEN_PARTS = {"windows", "system32", "program files", "program files (x86)", "programdata",
                   "etc", "usr", "bin", "sbin", "lib", "system", "library"}


def load_types(path=None):
    path = Path(path) if path else RULES_DIR / "file_types.csv"
    types = {}
    with open(path, newline="", encoding="utf-8-sig") as f:
        for row in csv.reader(ln for ln in f if ln.strip() and not ln.lstrip().startswith("#")):
            if len(row) >= 2 and row[0].strip().lower() != "extension":
                types[row[0].strip().lower().lstrip(".")] = row[1].strip()
    return types


def check_safe_folder(folder):
    folder = Path(folder).expanduser().resolve()
    if not folder.is_dir():
        sys.exit(f"Not a folder: {folder}")
    if folder == Path(folder.anchor) or folder == Path.home().resolve():
        sys.exit(f"Refusing to organise {folder} itself. Pick a specific folder like Downloads.")
    if any(part.lower() in FORBIDDEN_PARTS for part in folder.parts):
        sys.exit(f"Refusing to touch a system folder: {folder}")
    return folder


def should_skip(path):
    name = path.name.lower()
    return (not path.is_file() or name.startswith((".", "~$")) or name in SKIP_NAMES
            or path.suffix.lower() in SKIP_SUFFIXES)


def plan_moves(folder, by="type", types=None, older_than_days=0):
    """Return a list of (source Path, destination Path). Nothing is moved."""
    folder = Path(folder)
    types = types if types is not None else load_types()
    cutoff = time.time() - older_than_days * 86400
    moves, taken = [], set()
    for src in sorted(folder.iterdir(), key=lambda p: p.name.lower()):
        if should_skip(src):
            continue
        mtime = src.stat().st_mtime
        if older_than_days and mtime > cutoff:
            continue
        kind = types.get(src.suffix.lower().lstrip("."), "Other")
        month = datetime.fromtimestamp(mtime).strftime("%Y-%m")
        parts = {"type": [kind], "date": [month], "type-date": [kind, month]}[by]
        dest_dir = folder.joinpath(*parts)
        dest, n = dest_dir / src.name, 1
        while dest.exists() or dest in taken:
            dest = dest_dir / f"{src.stem} ({n}){src.suffix}"
            n += 1
        taken.add(dest)
        moves.append((src, dest))
    return moves


def apply_moves(folder, moves):
    folder = Path(folder)
    log_path = folder / LOG_NAME
    log = json.loads(log_path.read_text()) if log_path.exists() else {"runs": []}
    done = []
    for src, dest in moves:
        dest.parent.mkdir(parents=True, exist_ok=True)
        shutil.move(str(src), str(dest))
        done.append({"from": str(src.relative_to(folder)), "to": str(dest.relative_to(folder))})
    log["runs"].append({"time": datetime.now().isoformat(timespec="seconds"), "moves": done})
    log_path.write_text(json.dumps(log, indent=2))
    return len(done)


def undo_last_run(folder):
    """Put the files from the most recent run back. Returns (restored, skipped)."""
    folder = Path(folder)
    log_path = folder / LOG_NAME
    if not log_path.exists():
        sys.exit("Nothing to undo: no organise_log.json in this folder.")
    log = json.loads(log_path.read_text())
    if not log["runs"]:
        sys.exit("Nothing to undo.")
    run = log["runs"].pop()
    restored = skipped = 0
    for m in reversed(run["moves"]):
        now, original = folder / m["to"], folder / m["from"]
        if now.exists() and not original.exists():
            original.parent.mkdir(parents=True, exist_ok=True)
            shutil.move(str(now), str(original))
            restored += 1
        else:
            skipped += 1                  # moved again by you, or something is in the way
    # remove folders we created if they are now empty
    for d in sorted({(folder / m["to"]).parent for m in run["moves"]}, key=lambda p: -len(p.parts)):
        for p in (d, *d.parents):
            if p == folder:
                break
            try:
                p.rmdir()
            except OSError:
                break
    if log["runs"]:
        log_path.write_text(json.dumps(log, indent=2))
    else:
        log_path.unlink()
    return restored, skipped


def summarise(folder, moves):
    groups = defaultdict(list)
    for src, dest in moves:
        groups[str(dest.parent.relative_to(folder))].append(src.name)
    return dict(sorted(groups.items()))


def add_arguments(p):
    p.add_argument("folder", help="Folder to tidy, e.g. Downloads")
    p.add_argument("--by", choices=["type", "date", "type-date"], default="type",
                   help="type: Images/, Documents/ ...  date: 2026-11/ ...  type-date: Images/2026-11/")
    p.add_argument("--apply", action="store_true", help="Actually move the files (default is a preview)")
    p.add_argument("--undo", action="store_true", help="Undo the most recent --apply in this folder")
    p.add_argument("--older-than", type=int, default=0, metavar="DAYS",
                   help="Only move files not changed in the last DAYS days")
    p.add_argument("--types", help="Your own extension,folder list (default: rules/file_types.csv)")


def run(args):
    folder = check_safe_folder(args.folder)
    if args.undo:
        restored, skipped = undo_last_run(folder)
        print(f"Undo done: {restored} file(s) put back" + (f", {skipped} skipped (already moved or in the way)." if skipped else "."))
        return None
    moves = plan_moves(folder, args.by, load_types(args.types), args.older_than)
    if not moves:
        print("Nothing to organise: no loose files found in that folder.")
        return []
    groups = summarise(folder, moves)
    print(f"{'Moving' if args.apply else 'Preview: would move'} {len(moves)} file(s) in {folder}:")
    for dest, names in groups.items():
        sample = ", ".join(names[:3]) + (f", +{len(names) - 3} more" if len(names) > 3 else "")
        print(f"  {dest + '/':<28} {len(names):>4}  ({sample})")
    if args.apply:
        apply_moves(folder, moves)
        print(f"Done. To put everything back: toolkit.py files \"{args.folder}\" --undo")
    else:
        print("\nNothing has been moved. Happy with this? Run the same command again with --apply")
    return moves
