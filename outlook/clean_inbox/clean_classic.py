"""Move Inbox emails from senders marked Y to Deleted Items.

    python clean_classic.py senders.xlsx            count matches only
    python clean_classic.py senders.xlsx --delete   move them
"""
import argparse
import csv
from collections import Counter, namedtuple
from datetime import datetime
from pathlib import Path

import openpyxl

from outlook_common import get_inbox, iter_messages, outlook, output_folder, print_progress

MAX_CONSECUTIVE_ERRORS = 25
Result = namedtuple("Result", "moved skipped failed stopped last_error")


def is_marked(flag):
    """True for Y, False for N or blank, in either case. Anything else is an error."""
    text = str(flag if flag is not None else "").strip().lower()
    if text in ("y", "yes", "1", "1.0", "true", "x"):
        return True
    if text in ("n", "no", "0", "0.0", "false", ""):
        return False
    raise ValueError(flag)


def load_marked_senders(path):
    path = Path(path)
    if path.with_name("~$" + path.name).exists():
        raise RuntimeError("The spreadsheet is still open in Excel. Save and close it first.")
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
    except PermissionError as e:
        raise RuntimeError("The spreadsheet is locked. Save and close it in Excel first.") from e
    rows = wb.active.iter_rows(values_only=True)
    header = [str(h or "").strip().lower() for h in next(rows, ())]
    if len(header) < 2 or not header[0].startswith("delete") or header[1] != "email address":
        raise RuntimeError("This is not a senders spreadsheet: the first two columns "
                           "must be 'Delete' and 'Email Address'.")
    marked = set()
    for number, row in enumerate(rows, start=2):
        if not row[1]:
            continue
        try:
            if is_marked(row[0]):
                marked.add(str(row[1]).strip().lower())
        except ValueError:
            raise RuntimeError(f"Row {number} ({row[1]}) has '{row[0]}' in the Delete column. "
                               "Use Y or N, then save and close the spreadsheet.") from None
    return marked


def find_matches(inbox, senders, progress=None, stop=None):
    return [m for m in iter_messages(inbox, progress, stop) if m.address in senders]


def _csv_text(value):
    value = str(value or "")
    return "'" + value if value[:1] in ("=", "+", "-", "@") else value


def move_to_deleted(ns, inbox, messages, log_path, progress=None, stop=None):
    """Delete exactly the given messages (to Deleted Items), logging each one."""
    moved = skipped = failed = streak = 0
    last_error = ""
    stopped = False
    store_id, inbox_id = inbox.StoreID, inbox.EntryID
    with open(log_path, "w", newline="", encoding="utf-8-sig") as f:
        log = csv.writer(f)
        log.writerow(("Result", "Received", "Email Address", "Display Name", "Subject"))
        for n, msg in enumerate(messages, start=1):
            if stop is not None and stop.is_set():
                stopped = True
                break
            try:
                item = ns.GetItemFromID(msg.entry_id, store_id)
                # A rule or the user may have filed it since the preview.
                if ns.CompareEntryIDs(item.Parent.EntryID, inbox_id):
                    item.Delete()
                    moved += 1
                    outcome = "moved to Deleted Items"
                else:
                    skipped += 1
                    outcome = "skipped: no longer in Inbox"
                streak = 0
            except Exception as e:
                failed += 1
                streak += 1
                last_error = str(e)
                outcome = f"FAILED: {e}"
            item = None  # Exchange limits how many items may be open at once
            log.writerow([outcome] + [_csv_text(v) for v in
                         (msg.received, msg.address, msg.name, msg.subject)])
            if progress and (n % 25 == 0 or n == len(messages)):
                progress(n, len(messages))
            if streak >= MAX_CONSECUTIVE_ERRORS:
                stopped = True
                break
    return Result(moved, skipped, failed, stopped, last_error)


def new_log_path():
    return output_folder() / f"deleted_{datetime.now():%Y-%m-%d_%H%M%S}.csv"


def main():
    parser = argparse.ArgumentParser(description=__doc__,
                                     formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("spreadsheet")
    parser.add_argument("--delete", action="store_true", help="really move the emails")
    args = parser.parse_args()

    senders = load_marked_senders(args.spreadsheet)
    if not senders:
        print("No senders are marked Y. Nothing to do.")
        return
    print(f"{len(senders):,} senders marked Y. Checking the Inbox...")
    with outlook() as ns:
        inbox = get_inbox(ns)
        matches = find_matches(inbox, senders, print_progress)
        for address, count in Counter(m.address for m in matches).most_common():
            print(f"  {count:>7,}  {address}")
        if not args.delete:
            print(f"\n[DRY RUN] Would move {len(matches):,} emails to Deleted Items.")
            print("Add --delete to move them.")
            return
        log_path = new_log_path()
        result = move_to_deleted(ns, inbox, matches, log_path, print_progress)
    print(f"\nMoved {result.moved:,}, skipped {result.skipped:,}, failed {result.failed:,}.")
    if result.stopped:
        print("STOPPED EARLY after repeated errors:", result.last_error)
    print(f"Log: {log_path}")


if __name__ == "__main__":
    main()
