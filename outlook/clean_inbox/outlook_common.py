"""Shared access to Classic Outlook (New Outlook has no COM interface)."""
import sys
from collections import namedtuple
from contextlib import contextmanager
from pathlib import Path

OL_FOLDER_INBOX = 6
SMTP_PROP = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F"  # PR_SENDER_SMTP_ADDRESS
COLUMNS = ("EntryID", "MessageClass", "SenderEmailAddress", SMTP_PROP,
           "SenderName", "ReceivedTime", "Subject")

Mailbox = namedtuple("Mailbox", "label store_id cached")
Message = namedtuple("Message", "entry_id address name received subject")

demo_namespace = None  # set by demo_outlook.install()


class Stopped(Exception):
    """The user pressed Stop."""


@contextmanager
def outlook():
    """Yield the MAPI namespace. Safe to use from a worker thread."""
    if demo_namespace is not None:
        yield demo_namespace
        return
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    try:
        try:
            ns = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
        except pythoncom.com_error as e:
            raise RuntimeError(
                "Could not connect to Classic Outlook.\n\n"
                "- Open Classic Outlook (not New Outlook) and wait for it to load.\n"
                "- Do not run this tool or Outlook as administrator.\n\n"
                f"Details: {e}") from e
        yield ns
        ns = None
    finally:
        pythoncom.CoUninitialize()


def list_mailboxes(ns):
    """Every store that has an Inbox, the default one first."""
    default_id = ns.DefaultStore.StoreID
    found = []
    for store in ns.Stores:
        try:
            store.GetDefaultFolder(OL_FOLDER_INBOX)
        except Exception:
            continue  # e.g. an archive PST without an Inbox
        label = str(store.DisplayName)
        path = str(store.FilePath or "")
        if path.lower().endswith(".pst"):
            label += f"  [data file: {path}]"
        try:
            cached = bool(store.IsCachedExchange)
        except Exception:
            cached = False
        found.append(Mailbox(label, store.StoreID, cached))
    found.sort(key=lambda m: m.store_id != default_id)
    return found


def get_inbox(ns, store_id=None):
    store = ns.GetStoreFromID(store_id) if store_id else ns.DefaultStore
    return store.GetDefaultFolder(OL_FOLDER_INBOX)


def _text(value):
    return value.strip() if isinstance(value, str) else ""


def iter_messages(inbox, progress=None, stop=None):
    """Yield a Message per email directly in the Inbox (sub-folders are not read).

    Uses a Table, so messages are never opened. Non-mail items (meeting
    requests, read receipts) are skipped.
    """
    table = inbox.GetTable()
    table.Columns.RemoveAll()
    for column in COLUMNS:
        table.Columns.Add(column)
    total = table.GetRowCount()
    done = 0
    while not table.EndOfTable:
        if stop is not None and stop.is_set():
            raise Stopped
        entry_id, cls, address, smtp, name, received, subject = table.GetNextRow().GetValues()
        done += 1
        if progress and (done % 500 == 0 or done == total):
            progress(done, total)
        if not _text(cls).upper().startswith("IPM.NOTE"):
            continue
        # Internal Exchange senders have a "/O=..." address; prefer real SMTP.
        address = (_text(smtp) or _text(address)).lower()
        yield Message(entry_id, address, _text(name), received, _text(subject))


def output_folder():
    """Documents\\Inbox Cleanup on the client's PC, so no mail data stays on the USB."""
    documents = Path.home() / "Documents"
    if sys.platform == "win32":
        try:
            from win32com.shell import shell, shellcon
            documents = Path(shell.SHGetFolderPath(0, shellcon.CSIDL_PERSONAL, None, 0))
        except Exception:
            pass
    folder = documents / "Inbox Cleanup"
    folder.mkdir(parents=True, exist_ok=True)
    return folder


def print_progress(done, total):
    if done % 5000 == 0 or done == total:
        print(f"  {done:,} / {total:,}")
