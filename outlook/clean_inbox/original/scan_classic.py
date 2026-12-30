import win32com.client
from collections import Counter
import openpyxl
from openpyxl.styles import Font

OUTPUT_FILE = "senders.xlsx"

def main():
    print("Connecting to Classic Outlook...")
    outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    inbox = outlook.GetDefaultFolder(6)  # 6 = olFolderInbox
    items = inbox.Items
    total = items.Count
    print(f"Found {total:,} items in Inbox. Scanning senders...")

    counts = Counter()
    names = {}

    for i, item in enumerate(items, start=1):
        try:
            # Class 43 = MailItem (skips meeting invites, read receipts, etc.)
            if item.Class == 43:
                addr = (item.SenderEmailAddress or "").strip().lower()
                name = (item.SenderName or "").strip()
                if addr:
                    counts[addr] += 1
                    if addr not in names or (not names[addr] and name):
                        names[addr] = name
        except Exception:
            continue

        if i % 5000 == 0 or i == total:
            print(f"  Scanned {i:,} / {total:,}")

    # Build Excel spreadsheet
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Senders"

    ws.append(["Delete (y)", "Email Address", "Display Name", "Count"])
    for col in range(1, 5):
        ws.cell(row=1, column=col).font = Font(bold=True)

    for addr, count in counts.most_common():
        ws.append(["", addr, names.get(addr, ""), count])

    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 45
    ws.column_dimensions["C"].width = 35
    ws.column_dimensions["D"].width = 10
    ws.freeze_panes = "A2"

    wb.save(OUTPUT_FILE)
    print(f"\nDone! Saved {len(counts):,} unique senders to {OUTPUT_FILE}.")
    print("Open senders.xlsx, put 'y' (or '1') in Column A for senders to remove, then save.")

if __name__ == "__main__":
    main()