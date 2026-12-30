"""List every distinct sender in the Inbox in a spreadsheet with a Delete (Y/N) column."""
from collections import Counter, defaultdict
from datetime import datetime

import xlsxwriter

from outlook_common import get_inbox, iter_messages, outlook, output_folder, print_progress

HEADERS = ("Delete (Y/N)", "Email Address", "Display Name", "Count")


def scan_senders(inbox, progress=None, stop=None):
    """Return [(address, names, count)], most frequent first."""
    counts = Counter()
    names = defaultdict(Counter)
    for msg in iter_messages(inbox, progress, stop):
        if msg.address:
            counts[msg.address] += 1
            if msg.name:
                names[msg.address][msg.name] += 1
    rows = []
    for address, count in counts.most_common():
        common = [name for name, _ in names[address].most_common()]
        shown = "; ".join(common[:3])
        if len(common) > 3:
            shown += f"; +{len(common) - 3} more"
        rows.append((address, shown, count))
    return rows


def write_spreadsheet(rows, path):
    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Senders")
    bold = wb.add_format({"bold": True})
    for col, (header, width) in enumerate(zip(HEADERS, (15, 45, 45, 10))):
        ws.write_string(0, col, header, bold)
        ws.set_column(col, col, width)
    for r, (address, name, count) in enumerate(rows, start=1):
        ws.write_string(r, 0, "N")
        # write_string: a sender called "=HYPERLINK(...)" must stay plain text
        ws.write_string(r, 1, address)
        ws.write_string(r, 2, name)
        ws.write_number(r, 3, count)
    ws.freeze_panes(1, 0)
    ws.autofilter(0, 0, max(len(rows), 1), len(HEADERS) - 1)
    wb.close()


def new_spreadsheet_path():
    """Time-stamped, so a new scan never overwrites choices already made."""
    return output_folder() / f"senders_{datetime.now():%Y-%m-%d_%H%M%S}.xlsx"


def main():
    print("Connecting to Classic Outlook...")
    with outlook() as ns:
        rows = scan_senders(get_inbox(ns), print_progress)
    path = new_spreadsheet_path()
    write_spreadsheet(rows, path)
    print(f"\nDone! Saved {len(rows):,} unique senders to:\n  {path}")
    print("Change N to Y for senders to remove, then save and close it.")


if __name__ == "__main__":
    main()
