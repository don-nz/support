"""Window for scanning and cleaning a Classic Outlook Inbox. Use --demo for pretend mail."""
import os
import queue
import sys
import threading
import tkinter as tk
from collections import Counter
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import clean_classic
import scan_classic
from outlook_common import Stopped, get_inbox, list_mailboxes, outlook, output_folder

DEMO = "--demo" in sys.argv


class App:
    def __init__(self, root):
        self.root = root
        self.events = queue.Queue()
        self.stop = threading.Event()
        self.mailboxes = []
        self.sheet = None
        self.preview = None  # (store_id, messages, sheet path, sheet mtime)
        self.busy = False
        root.title("Inbox Cleaner" + (" - DEMO, pretend mail" if DEMO else ""))
        root.geometry("820x640")
        root.minsize(700, 620)
        root.protocol("WM_DELETE_WINDOW", self.on_close)
        self.build()
        self.refresh()
        root.after(100, self.poll)

    # ---- layout
    def build(self):
        main = ttk.Frame(self.root, padding=12)
        main.pack(fill="both", expand=True)

        box = ttk.LabelFrame(main, text="Mailbox (Inbox only, sub-folders are never touched)",
                             padding=8)
        box.pack(fill="x")
        self.connect_btn = ttk.Button(box, text="Connect to Outlook", command=self.do_connect)
        self.connect_btn.pack(side="left")
        self.mailbox = ttk.Combobox(box, state="disabled")
        self.mailbox.pack(side="left", fill="x", expand=True, padx=(8, 0))
        self.mailbox.bind("<<ComboboxSelected>>", lambda e: self.clear_preview())

        box = ttk.LabelFrame(main, text="1. List the senders", padding=8)
        box.pack(fill="x", pady=(8, 0))
        self.scan_btn = ttk.Button(box, text="Scan Inbox", command=self.do_scan)
        self.scan_btn.pack(side="left")
        ttk.Label(box, text="Creates a new spreadsheet with one row per email address."
                  ).pack(side="left", padx=8)

        box = ttk.LabelFrame(main, text="2. Change N to Y for senders to delete, then save and close the spreadsheet",
                             padding=8)
        box.pack(fill="x", pady=(8, 0))
        self.open_btn = ttk.Button(box, text="Open spreadsheet", command=self.do_open)
        self.open_btn.pack(side="left")
        self.choose_btn = ttk.Button(box, text="Use another file...", command=self.do_choose)
        self.choose_btn.pack(side="left", padx=8)
        self.sheet_label = ttk.Label(box, text="No spreadsheet yet")
        self.sheet_label.pack(side="left")

        box = ttk.LabelFrame(main, text="3. Check what will go", padding=8)
        box.pack(fill="both", expand=True, pady=(8, 0))
        self.preview_btn = ttk.Button(box, text="Preview", command=self.do_preview)
        self.preview_btn.pack(anchor="w")
        wrap = ttk.Frame(box)
        wrap.pack(fill="both", expand=True, pady=(8, 0))
        self.tree = ttk.Treeview(wrap, columns=("count", "address", "name"), show="headings",
                                 height=6)
        for col, text, width, anchor in (("count", "Emails", 70, "e"),
                                         ("address", "Email address", 330, "w"),
                                         ("name", "Name", 300, "w")):
            self.tree.heading(col, text=text)
            self.tree.column(col, width=width, anchor=anchor, stretch=col != "count")
        bar = ttk.Scrollbar(wrap, command=self.tree.yview)
        self.tree.configure(yscrollcommand=bar.set)
        bar.pack(side="right", fill="y")
        self.tree.pack(side="left", fill="both", expand=True)

        box = ttk.LabelFrame(main, text="4. Move them to Deleted Items", padding=8)
        box.pack(fill="x", pady=(8, 0))
        self.backup = tk.BooleanVar()
        self.backup_chk = ttk.Checkbutton(
            box, text="The PST backup is finished and I have opened it to check",
            variable=self.backup, command=self.refresh)
        self.backup_chk.pack(anchor="w")
        self.delete_btn = ttk.Button(box, text="Move to Deleted Items", command=self.do_delete)
        self.delete_btn.pack(anchor="w", pady=(6, 0))

        row = ttk.Frame(main)
        row.pack(fill="x", pady=(10, 0))
        self.stop_btn = ttk.Button(row, text="Stop", command=self.stop.set)
        self.stop_btn.pack(side="right")
        self.folder_btn = ttk.Button(row, text="Open results folder",
                                     command=lambda: self.open_path(output_folder()))
        self.folder_btn.pack(side="right", padx=8)
        self.bar = ttk.Progressbar(row)
        self.bar.pack(side="left", fill="x", expand=True)
        self.status = ttk.Label(main, text="Open Classic Outlook, then press Connect.",
                                wraplength=660)
        self.status.pack(fill="x", pady=(6, 0))

    def refresh(self):
        def on(widget, enabled):
            widget.state(["!disabled" if enabled else "disabled"])
        idle, connected = not self.busy, bool(self.mailboxes)
        on(self.connect_btn, idle)
        self.mailbox.configure(state="readonly" if idle and connected else "disabled")
        on(self.scan_btn, idle and connected)
        on(self.open_btn, idle and self.sheet)
        on(self.choose_btn, idle)
        on(self.preview_btn, idle and connected and self.sheet)
        on(self.backup_chk, idle)
        on(self.delete_btn, idle and self.preview and self.preview[1] and self.backup.get())
        on(self.stop_btn, self.busy)

    # ---- background work (each job makes its own Outlook connection)
    def run(self, message, job, done):
        self.busy = True
        self.stop.clear()
        self.bar["value"] = 0
        self.status["text"] = message
        self.refresh()

        def progress(n, total):
            self.events.put(("progress", (n, total)))

        def work():
            try:
                with outlook() as ns:
                    result = job(ns, progress)
                self.events.put(("done", (done, result)))
            except Stopped:
                self.events.put(("stopped", None))
            except Exception as e:
                self.events.put(("error", str(e) or repr(e)))

        threading.Thread(target=work, daemon=True).start()

    def poll(self):
        try:
            while True:
                kind, data = self.events.get_nowait()
                if kind == "progress":
                    self.bar.configure(maximum=max(data[1], 1), value=data[0])
                    self.status["text"] = f"{data[0]:,} of {data[1]:,}"
                    continue
                self.busy = False
                if kind == "done":
                    data[0](data[1])
                elif kind == "stopped":
                    self.status["text"] = "Stopped. Nothing was changed."
                else:
                    self.status["text"] = "Something went wrong."
                    messagebox.showerror("Inbox Cleaner", data)
                self.refresh()
        except queue.Empty:
            pass
        self.root.after(100, self.poll)

    def store_id(self):
        return self.mailboxes[self.mailbox.current()].store_id

    def clear_preview(self):
        self.preview = None
        self.tree.delete(*self.tree.get_children())
        self.refresh()

    def set_sheet(self, path):
        self.sheet = Path(path)
        self.sheet_label["text"] = self.sheet.name
        self.clear_preview()

    # ---- steps
    def do_connect(self):
        self.clear_preview()

        def done(mailboxes):
            self.mailboxes = mailboxes
            self.mailbox.configure(state="readonly", values=[m.label for m in mailboxes])
            if not mailboxes:
                self.status["text"] = "Outlook has no mailbox with an Inbox."
                return
            self.mailbox.current(0)
            text = "Connected."
            if any(m.cached for m in mailboxes):
                text += (" Only mail downloaded to this PC is counted: in Account Settings > "
                         "Change, set 'Download email for the past' to All and let it finish.")
            self.status["text"] = text
        self.run("Connecting to Outlook...", lambda ns, p: list_mailboxes(ns), done)

    def do_scan(self):
        store_id = self.store_id()

        def job(ns, progress):
            rows = scan_classic.scan_senders(get_inbox(ns, store_id), progress, self.stop)
            path = scan_classic.new_spreadsheet_path()
            scan_classic.write_spreadsheet(rows, path)
            return rows, path

        def done(result):
            rows, path = result
            self.set_sheet(path)
            self.status["text"] = (f"{sum(r[2] for r in rows):,} emails from {len(rows):,} "
                                   f"addresses. Saved to {path}")
        self.run("Scanning the Inbox...", job, done)

    def do_open(self):
        self.clear_preview()
        self.open_path(self.sheet)

    def open_path(self, path):
        try:
            os.startfile(path)
        except (OSError, AttributeError) as e:
            messagebox.showerror("Inbox Cleaner", f"Could not open:\n{path}\n\n{e}")

    def do_choose(self):
        path = filedialog.askopenfilename(initialdir=output_folder(),
                                          filetypes=[("Excel spreadsheet", "*.xlsx")])
        if path:
            self.set_sheet(path)

    def do_preview(self):
        self.clear_preview()
        store_id, sheet = self.store_id(), self.sheet

        def job(ns, progress):
            mtime = sheet.stat().st_mtime
            senders = clean_classic.load_marked_senders(sheet)
            messages = []
            if senders:
                messages = clean_classic.find_matches(get_inbox(ns, store_id), senders,
                                                      progress, self.stop)
            return senders, (store_id, messages, sheet, mtime)

        def done(result):
            senders, self.preview = result
            messages = self.preview[1]
            names = {m.address: m.name for m in messages}
            for address, count in Counter(m.address for m in messages).most_common():
                self.tree.insert("", "end", values=(f"{count:,}", address, names[address]))
            self.status["text"] = (
                f"{len(messages):,} emails match {len(senders):,} senders marked Y. "
                "Nothing has been moved yet." if senders else
                "No senders are marked Y in the spreadsheet. Was it saved?")
        self.run("Checking the Inbox...", job, done)

    def do_delete(self):
        store_id, messages, sheet, mtime = self.preview
        if not sheet.exists() or sheet.stat().st_mtime != mtime:
            self.clear_preview()
            messagebox.showwarning("Inbox Cleaner",
                                   "The spreadsheet changed after the preview. Preview again.")
            return
        if not messagebox.askyesno(
                "Inbox Cleaner", f"Move {len(messages):,} emails to Deleted Items?",
                icon="warning", default="no"):
            return
        log_path = clean_classic.new_log_path()

        def job(ns, progress):
            return clean_classic.move_to_deleted(ns, get_inbox(ns, store_id), messages,
                                                 log_path, progress, self.stop)

        def done(r):
            self.clear_preview()
            text = f"Moved {r.moved:,} emails to Deleted Items."
            if r.skipped:
                text += f" Skipped {r.skipped:,} that had left the Inbox."
            if r.failed:
                text += f" {r.failed:,} failed: {r.last_error}"
            if r.stopped:
                text = "Stopped early. " + text
            self.status["text"] = f"{text} Log: {log_path}"
        self.run("Moving emails...", job, done)

    def on_close(self):
        if self.busy and not messagebox.askyesno(
                "Inbox Cleaner", "Still working. Stop and close?", default="no"):
            return
        self.stop.set()
        self.root.destroy()


def main():
    if DEMO:
        import demo_outlook
        demo_outlook.install()
    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
