import win32com.client
import openpyxl

INPUT_FILE = "senders.xlsx"
DRY_RUN = True  # Change to False when ready to actually move emails

def load_marked_senders(filename):
    wb = openpyxl.load_workbook(filename, data_only=True)
    ws = wb.active
    marked = set()
    for row in ws.iter_rows(min_row=2, values_only=True):
        flag, addr = row[0], row[1]
        if flag is None or not addr:
            continue
        if str(flag).strip().lower() in ("y", "yes", "1", "true", "x"):
            marked.add(str(addr).strip().lower())
    return marked

def main():
    targets = load_marked_senders(INPUT_FILE)
    if not targets:
        print("No senders marked in Column A. Exiting.")
        return

    print(f"Loaded {len(targets):,} senders marked for deletion.")
    outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    inbox = outlook.GetDefaultFolder(6)  # 6 = olFolderInbox
    items = inbox.Items
    total = items.Count
    print(f"Scanning {total:,} Inbox items for matches...")

    moved = 0
    # Iterate backwards so deleting/moving items doesn't shift the index
    for i in range(total, 0, -1):
        try:
            item = items[i]
            if item.Class == 43:
                addr = (item.SenderEmailAddress or "").strip().lower()
                if addr in targets:
                    if DRY_RUN:
                        moved += 1
                    else:
                        item.Delete()  # Moves to Deleted Items folder
                        moved += 1
        except Exception:
            continue

        if i % 5000 == 0 or i == 1:
            print(f"  Checked {total - i + 1:,} / {total:,} (matched: {moved:,})")

    if DRY_RUN:
        print(f"\n[DRY RUN] Would move {moved:,} emails to Deleted Items.")
        print("Set DRY_RUN = False and re-run to perform the move.")
    else:
        print(f"\nDone! Moved {moved:,} emails to Deleted Items.")

if __name__ == "__main__":
    main()