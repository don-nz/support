"""Fill a TEST mailbox in Classic Outlook with fake mail. Never run on a client's PC.

    python seed_test_mail.py [--count 2000]

Adds received-looking emails to the default Inbox, plus a few in an "Important"
sub-folder that Inbox Cleaner must leave alone. Outlook versions differ in what
they allow, so each way of adding mail is tried on samples and read back first.
"""
import argparse
import random
import struct
import sys
import tempfile
import time
from collections import Counter
from contextlib import contextmanager
from datetime import datetime, timedelta, timezone
from pathlib import Path

from outlook_common import get_inbox, iter_messages, outlook

TEST_DOMAIN = ".example"  # reserved, so it can never be a real sender
MAX_REAL_MAIL = 50        # allows for welcome messages in a new mailbox
MAX_COUNT = 20000
SUBFOLDER = "Important"
SUBFOLDER_COUNT = 10

PT_LONG, PT_BOOL, PT_UNICODE, PT_TIME = 0x0003, 0x000B, 0x001F, 0x0040


def fake_messages(count, seed=1):
    """Return [(address type, address, smtp, name, subject, received, unread)]."""
    rnd = random.Random(seed)
    now = datetime.now(timezone.utc)
    shops = [("SMTP", f"news@shop{n}.example", (f"Shop {n} Newsletter",)) for n in range(1, 61)]
    special = [
        # one address, several names
        ("SMTP", "notifications@social.example", ("Ana Test", "Ben Test", "Cy Test", "Di Test")),
        # must stay plain text in the spreadsheet
        ("SMTP", "formula@odd.example", ('=HYPERLINK("http://odd.example","Click")',)),
        ("SMTP", "accents@odd.example", ("Zoë Müller ☕",)),
        # internal Exchange sender: must be listed as boss@work.example
        ("EX", "/O=TESTORG/OU=TEST/CN=RECIPIENTS/CN=BOSS", ("The Boss",)),
    ]
    senders = shops + special
    weights = [1 / (n + 1) for n in range(len(shops))] + [0.15] * len(special)
    # every special sender appears at least once, the rest are random
    picks = (special + rnd.choices(senders, weights, k=count))[:count]
    result = []
    for n, (kind, address, names) in enumerate(picks, start=1):
        smtp = "boss@work.example" if kind == "EX" else address
        received = now - timedelta(minutes=rnd.randrange(3 * 365 * 24 * 60))
        result.append((kind, address, smtp, rnd.choice(names), f"Test message {n}",
                       received, rnd.random() < 0.9))
    return result


def _filetime(when):
    delta = when - datetime(1601, 1, 1, tzinfo=timezone.utc)
    return (delta.days * 86400 + delta.seconds) * 10**7


def _write_stream(storage, name, data):
    from win32com import storagecon as c
    stream = storage.CreateStream(name, c.STGM_CREATE | c.STGM_WRITE | c.STGM_SHARE_EXCLUSIVE, 0, 0)
    if data:
        stream.Write(data)
    stream.Commit(0)


def message_props(message):
    """The MAPI properties of a received (not draft) email: [(id, type, value)]."""
    kind, address, smtp, name, subject, when, unread = message
    return [
        (0x001A, PT_UNICODE, "IPM.Note"),
        (0x0037, PT_UNICODE, subject),
        (0x0039, PT_TIME, when),                    # sent
        (0x0E06, PT_TIME, when),                    # received
        (0x0E07, PT_LONG, 0 if unread else 1),      # flags: never "unsent"
        (0x1000, PT_UNICODE, "Fake message made for testing Inbox Cleaner."),
        (0x0C1A, PT_UNICODE, name),                 # sender
        (0x0C1E, PT_UNICODE, kind),
        (0x0C1F, PT_UNICODE, address),
        (0x5D01, PT_UNICODE, smtp),
        (0x0042, PT_UNICODE, name),                 # sent on behalf of: same person
        (0x0064, PT_UNICODE, kind),
        (0x0065, PT_UNICODE, address),
        (0x5D02, PT_UNICODE, smtp),
        (0x0E04, PT_UNICODE, "Test User"),          # shown in To
    ]


def write_msg(path, message):
    """Write the email in the [MS-OXMSG] .msg format."""
    import pythoncom
    import pywintypes
    from win32com import storagecon as c
    props = message_props(message)
    props += [(0x0E1B, PT_BOOL, 0),                 # no attachments
              (0x340D, PT_LONG, 0x00040000)]        # strings are Unicode
    mode = c.STGM_CREATE | c.STGM_READWRITE | c.STGM_SHARE_EXCLUSIVE
    root = pythoncom.StgCreateDocfile(str(path), mode, 0)
    root.SetClass(pywintypes.IID("{00020D0B-0000-0000-C000-000000000046}"))
    table = bytearray(32)  # header: no recipients, no attachments
    for prop_id, prop_type, value in sorted(props):
        tag = prop_id << 16 | prop_type
        if prop_type == PT_UNICODE:
            data = value.encode("utf-16-le")
            _write_stream(root, f"__substg1.0_{tag:08X}", data)
            packed = struct.pack("<II", len(data) + 2, 0)
        elif prop_type == PT_TIME:
            packed = struct.pack("<Q", _filetime(value))
        else:
            packed = struct.pack("<II", value, 0)
        table += struct.pack("<II", tag, 6) + packed
    _write_stream(root, "__properties_version1.0", bytes(table))
    names = root.CreateStorage("__nameid_version1.0", mode, 0, 0)
    for tag in ("00020102", "00030102", "00040102"):
        _write_stream(names, f"__substg1.0_{tag}", b"")
    names.Commit(0)
    root.Commit(0)


def check_is_test_mailbox(inbox):
    """Refuse a real mailbox; return the test emails already there, per address."""
    real, existing = 0, Counter()
    for msg in iter_messages(inbox):
        if msg.address.endswith(TEST_DOMAIN):
            existing[msg.address] += 1
        else:
            real += 1
        if real > MAX_REAL_MAIL:
            raise SystemExit(f"\nREFUSED: this Inbox holds more than {MAX_REAL_MAIL} real "
                             "emails, so it is not a test mailbox. Nothing was added.")
    return existing


def get_subfolder(inbox, name):
    for folder in inbox.Folders:
        if folder.Name == name:
            return folder
    return inbox.Folders.Add(name)


# ---- ways of adding one email to a folder

class StepFailed(Exception):
    pass


@contextmanager
def step(name):
    """Say which step failed, as Outlook's own messages do not."""
    try:
        yield
    except Exception as e:
        raise StepFailed(f"{name}: {e}") from e


def add_as_post(ns, folder, message):
    """A post is never a draft, so save one and turn it into an email."""
    with step("create post"):
        item = folder.Items.Add(6)  # olPostItem
        item.Subject = message[4]
        item.Body = "Fake message made for testing Inbox Cleaner."
    with step("save plain post"):
        item.Save()
    refused = []
    accessor = item.PropertyAccessor
    for prop_id, prop_type, value in message_props(message):
        if prop_id in (0x001A, 0x0037, 0x0E04, 0x0E07, 0x1000):
            continue  # set above or below, or worked out by Outlook
        try:
            accessor.SetProperty("http://schemas.microsoft.com/mapi/proptag/"
                                 f"0x{prop_id:04X}{prop_type:04X}", value)
        except Exception:
            refused.append(f"{prop_id:04X}")  # reading back decides if it matters
    note = f" (refused properties: {', '.join(refused)})" if refused else ""
    with step("save as email" + note):
        item.MessageClass = "IPM.Note"
        item.UnRead = message[6]
        item.Save()


_mapi = {}  # open session and folders


def add_with_mapi(ns, folder, message):
    """Extended MAPI. Needs 64-bit Outlook, to match the 64-bit Python."""
    from win32com.mapi import mapi
    if "store" not in _mapi:
        with step("MAPIInitialize"):
            mapi.MAPIInitialize(None)
        with step("log on"):
            # name the profile Outlook has open, so no other one can be used
            _mapi["session"] = mapi.MAPILogonEx(0, ns.CurrentProfileName, None,
                                                mapi.MAPI_EXTENDED)
        with step("open mailbox"):
            _mapi["store"] = _mapi["session"].OpenMsgStore(
                0, bytes.fromhex(ns.DefaultStore.StoreID), None,
                mapi.MDB_WRITE | mapi.MAPI_BEST_ACCESS)
    folder_id = folder.EntryID
    if folder_id not in _mapi:
        with step("open folder"):
            _mapi[folder_id] = _mapi["store"].OpenEntry(
                bytes.fromhex(folder_id), None, mapi.MAPI_BEST_ACCESS)
    with step("create message"):
        new = _mapi[folder_id].CreateMessage(None, 0)
    with step("set properties"):
        new.SetProps([(prop_id << 16 | prop_type, value)
                      for prop_id, prop_type, value in message_props(message)])
    with step("save message"):
        new.SaveChanges(0)


def add_from_msg_file(ns, folder, message):
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as temp:
        path = Path(temp) / "test.msg"
        write_msg(path, message)
        with step("open file"):
            item = ns.OpenSharedItem(str(path))
        with step("move to folder"):
            item.Move(folder)
        item = None  # let go of the file so it can be removed


METHODS = (("Extended MAPI", add_with_mapi), ("post item", add_as_post),
           ("msg file", add_from_msg_file))


def find_working_method(ns, inbox):
    """Return the first method whose samples read back correctly."""
    samples = [m[:4] + (f"Inbox Cleaner sample {n}",) + m[5:]
               for n, m in enumerate(fake_messages(10)[:5])]
    subjects = {m[4] for m in samples}
    wanted = {(m[4], m[2], m[3]) for m in samples}

    def read_samples():
        return [m for m in iter_messages(inbox) if m.subject in subjects]

    for name, add in METHODS:
        problem = None
        try:
            for message in samples:
                add(ns, inbox, message)
        except Exception as e:
            problem = str(e)
        found = read_samples()
        for _ in range(5):
            if problem or len(found) >= len(samples):
                break
            time.sleep(1)  # another process may need a moment to see them
            found = read_samples()
        got = {(m.subject, m.address, m.name) for m in found}
        if not problem and (got != wanted or len(found) != len(samples)):
            problem = f"read back wrongly: {ascii(sorted(got ^ wanted))}"
        if not problem:
            dates = {m[4]: m[5].date() for m in samples}
            if any(abs((m.received.date() - dates[m.subject]).days) > 1 for m in found):
                print("  (received dates were not kept, which does not affect the test)")
        for message in found:  # also half-made ones from a failed method
            ns.GetItemFromID(message.entry_id, inbox.StoreID).Delete()
        if not problem:
            print(f"  {name}: works")
            return add
        print(f"  {name}: no ({problem})")
    print(f"  Outlook {ns.Application.Version}, profile {ascii(ns.CurrentProfileName)}")
    raise SystemExit("\nNo method worked in this Outlook. No test emails were added.")


def import_messages(ns, folder, messages, add, progress=None):
    for n, message in enumerate(messages, start=1):
        add(ns, folder, message)
        if progress and (n % 100 == 0 or n == len(messages)):
            progress(n, len(messages))


def main():
    parser = argparse.ArgumentParser(description="Fill a TEST mailbox with fake mail.")
    parser.add_argument("--count", type=int, default=2000)
    count = parser.parse_args().count
    if not 10 <= count <= MAX_COUNT:
        parser.error(f"--count must be from 10 to {MAX_COUNT}")

    sys.stdout.reconfigure(errors="backslashreplace")  # names the console cannot show
    with outlook() as ns:
        inbox = get_inbox(ns)
        print(f"Default mailbox: {ns.DefaultStore.DisplayName}")
        print(f"Data file:       {ns.DefaultStore.FilePath or '(none)'}")
        existing = check_is_test_mailbox(inbox)
        print(f"\nThis adds {count:,} fake emails to that Inbox. For test mailboxes only.")
        if input("Type YES to continue: ").strip() != "YES":
            print("Cancelled. Nothing was added.")
            return
        print("\nFinding a way to add mail that this Outlook accepts...")
        add = find_working_method(ns, inbox)
        messages = fake_messages(count)
        import_messages(ns, inbox, messages, add, lambda n, t: print(f"  {n:,} / {t:,}"))
        shop1 = [m for m in fake_messages(count, seed=2) if m[2] == "news@shop1.example"]
        filed = (shop1 * SUBFOLDER_COUNT)[:SUBFOLDER_COUNT] if shop1 else []
        import_messages(ns, get_subfolder(inbox, SUBFOLDER), filed, add)
        _mapi.clear()

        # Read back through the same code Inbox Cleaner uses.
        print("\nReading the Inbox back...")
        found = Counter(m.address for m in iter_messages(inbox)
                        if m.address.endswith(TEST_DOMAIN))
        found.subtract(existing)
    added = Counter(m[2] for m in messages)
    print(f"Added {count:,} emails from {len(added)} addresses, and {len(filed)} from "
          f"news@shop1.example to Inbox\\{SUBFOLDER}.\n")
    for address, n in added.most_common(5):
        print(f"  {n:>6,}  {address}")
    if all(found[a] == added[a] for a in set(found) | set(added)):
        print("\nCHECK PASSED: every test email is in the Inbox with the right sender.")
    else:
        print("\nCHECK FAILED: these counts differ:")
        for address in sorted(set(added) | set(found)):
            if found[address] != added[address]:
                print(f"  {address}: expected {added[address]:,}, found {found[address]:,}")
    print("\nIn Inbox Cleaner, mark news@shop1.example with Y. After deleting, the "
          f"{len(filed)} in {SUBFOLDER} must still be there.")


if __name__ == "__main__":
    main()
