"""Needs Windows (or Wine) with pywin32, because it writes real .msg files."""
import sys
import tempfile
import unittest
from collections import Counter
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import seed_test_mail as seed
from demo_outlook import Item, Namespace
from outlook_common import iter_messages


def read_msg(path):
    import pythoncom
    from win32com import storagecon as c
    mode = c.STGM_READ | c.STGM_SHARE_EXCLUSIVE
    root = pythoncom.StgOpenStorage(str(path), None, c.STGM_READ | c.STGM_SHARE_DENY_WRITE)
    def text(tag):
        s = root.OpenStream(f"__substg1.0_{tag}001F", None, mode, 0)
        return s.Read(s.Stat()[2]).decode("utf-16-le")
    return text


class SeedTest(unittest.TestCase):
    def test_import_and_counts(self):
        ns = Namespace()
        numbers = iter(range(10**6))

        dates = {m[4]: m[5] for m in seed.fake_messages(200)}
        dates.update({f"Inbox Cleaner sample {n}": m[5]
                      for n, m in enumerate(seed.fake_messages(10)[:5])})

        def open_shared(path):
            t = read_msg(path)
            item = Item(f"item-{next(numbers)}", t("001A"), t("0C1F"), t("5D01"), t("0C1A"), t("0037"))
            item.values = item.values[:5] + (dates[t("0037")],) + item.values[6:]
            item.Move = lambda folder: folder.add(item)
            return item
        ns.OpenSharedItem = open_shared
        messages = seed.fake_messages(200)
        add = seed.find_working_method(ns, ns.inbox)
        self.assertIs(add, seed.add_from_msg_file)
        self.assertEqual(len(ns.inbox.items), 0)  # samples removed
        seed.import_messages(ns, ns.inbox, messages, add)
        got = list(iter_messages(ns.inbox))
        self.assertEqual(Counter(m.address for m in got), Counter(m[2] for m in messages))
        self.assertEqual([m.name for m in got], [m[3] for m in messages])
        self.assertIn("boss@work.example", {m.address for m in got})
        seed.check_is_test_mailbox(ns.inbox)

    def test_wrong_sender_is_rejected(self):
        ns = Namespace()
        numbers = iter(range(10**6))

        def bad(ns, folder, m):  # Outlook puts the current user in as sender
            folder.add(Item(f"item-{next(numbers)}", "IPM.Note", "me@x.example", None, "Me", m[4]))
        with patch.object(seed, "METHODS", (("bad", bad),)), patch.object(seed.time, "sleep"):
            self.assertRaises(SystemExit, seed.find_working_method, ns, ns.inbox)
        self.assertEqual(len(ns.inbox.items), 0)

    def test_post_and_mapi_calls(self):
        """Fake both APIs, so every line of the two methods is run."""
        ns = Namespace()
        numbers = iter(range(10**6))
        tag = "http://schemas.microsoft.com/mapi/proptag/0x"

        def store(folder, get):
            item = Item(f"item-{next(numbers)}", get("001A001F"), get("0C1F001F"), get("5D01001F"),
                        get("0C1A001F"), get("0037001F"))
            item.values = item.values[:5] + (get("0E060040"),) + item.values[6:]
            folder.add(item)

        class Post:
            def __init__(self, folder):
                self.folder, self.props, self.saves = folder, {}, 0
                self.PropertyAccessor = SimpleNamespace(
                    SetProperty=lambda k, v: self.props.__setitem__(k[len(tag):], v))

            def Save(self):
                self.saves += 1
                if self.saves == 2:
                    self.props.update({"001A001F": self.MessageClass, "0037001F": self.Subject})
                    store(self.folder, self.props.get)
        ns.inbox.Items = SimpleNamespace(Add=lambda kind: Post(ns.inbox))
        with patch.object(seed, "METHODS", (("post", seed.add_as_post),)):
            self.assertIs(seed.find_working_method(ns, ns.inbox), seed.add_as_post)

        class Message:
            def SetProps(self, props):
                self.props = {f"{k:08X}": v for k, v in props}

            def SaveChanges(self, flags):
                store(ns.inbox, self.props.get)
        folder = SimpleNamespace(CreateMessage=lambda iid, flags: Message())
        mapi_store = SimpleNamespace(OpenEntry=lambda eid, iid, flags: folder)
        session = SimpleNamespace(OpenMsgStore=lambda ui, eid, iid, flags: mapi_store)
        from win32com.mapi import mapi
        ns.DefaultStore.StoreID = ns.inbox.StoreID = ns.inbox.EntryID = "00ff"
        with patch.object(mapi, "MAPIInitialize", lambda x: None), \
                patch.object(mapi, "MAPILogonEx", lambda ui, name, pw, flags: session), \
                patch.object(seed, "METHODS", (("mapi", seed.add_with_mapi),)):
            self.assertIs(seed.find_working_method(ns, ns.inbox), seed.add_with_mapi)
        seed._mapi.clear()

    def test_refuses_real_mailbox(self):
        ns = Namespace()
        for n in range(51):
            ns.inbox.add(Item(f"item-{n}", "IPM.Note", "a@real.com", None, "A", "s"))
        self.assertRaises(SystemExit, seed.check_is_test_mailbox, ns.inbox)


if __name__ == "__main__":
    unittest.main()
