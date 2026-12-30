import csv
import sys
import tempfile
import threading
import unittest
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import clean_classic as clean
import outlook_common as common
import scan_classic as scan
from demo_outlook import Item, Namespace


class CleanerTest(unittest.TestCase):
    def setUp(self):
        self.ns = ns = Namespace()
        self.dir = Path(tempfile.mkdtemp())
        rows = [("IPM.Note", "Spam@X.com", None, "=HYPERLINK(\"http://x\")"),
                ("IPM.Note", "spam@x.com ", None, "Spam\x01 Two"),
                ("IPM.Note", "/O=EXCHANGELABS/CN=BOSS", "boss@work.com", "Boss"),
                ("IPM.Schedule.Meeting.Request", "spam@x.com", None, "Spam"),
                ("IPM.Note", None, None, None),
                ("IPM.Note", "spam@x.com", None, "Spam")]
        for n, (cls, addr, smtp, name) in enumerate(rows):
            ns.inbox.add(Item(f"item-{n}", cls, addr, smtp, name, "=1+1"))
        ns.filed.add(Item("item-99", "IPM.Note", "spam@x.com", None, "Spam", "filed"))

    def sheet(self, marks):
        path = self.dir / "s.xlsx"
        scan.write_spreadsheet(scan.scan_senders(self.ns.inbox), path)
        wb = openpyxl.load_workbook(path)
        for row in wb.active.iter_rows(min_row=2):
            if row[1].value in marks:
                row[0].value = marks[row[1].value]
        wb.save(path)
        return path

    def test_scan(self):
        rows = scan.scan_senders(self.ns.inbox)
        self.assertEqual([(r[0], r[2]) for r in rows], [("spam@x.com", 3), ("boss@work.com", 1)])

    def test_marks(self):
        self.assertEqual(clean.load_marked_senders(self.sheet({})), set())
        for mark in ("Y", "y", " Y ", "Yes", True, 1, 1.0, "1", "x"):
            self.assertEqual(clean.load_marked_senders(self.sheet({"spam@x.com": mark})),
                             {"spam@x.com"}, mark)
        for mark in ("N", "n", "No", False, 0, " ", None):
            self.assertEqual(clean.load_marked_senders(self.sheet({"spam@x.com": mark})), set())

    def test_new_sheet_is_all_n(self):
        ws = openpyxl.load_workbook(self.sheet({})).active
        self.assertEqual([r[0].value for r in ws], ["Delete (Y/N)", "N", "N"])

    def test_typo_is_refused(self):
        with self.assertRaisesRegex(RuntimeError, "Row 2 .*'u'"):
            clean.load_marked_senders(self.sheet({"spam@x.com": "u"}))

    def test_open_or_wrong_sheet_refused(self):
        path = self.sheet({})
        lock = path.with_name("~$s.xlsx")
        lock.touch()
        self.assertRaises(RuntimeError, clean.load_marked_senders, path)
        lock.unlink()
        wb = openpyxl.Workbook()
        wb.active.append(["Name", "Phone"])
        wb.save(path)
        self.assertRaises(RuntimeError, clean.load_marked_senders, path)

    def test_delete(self):
        ns = self.ns
        matches = clean.find_matches(ns.inbox, {"spam@x.com"})
        self.assertEqual([m.entry_id for m in matches], ["item-0", "item-1", "item-5"])
        filed = ns.inbox.items.pop(1)  # filed by a rule after the preview
        ns.filed.add(filed)
        log = self.dir / "log.csv"
        r = clean.move_to_deleted(ns, ns.inbox, matches, log)
        self.assertEqual((r.moved, r.skipped, r.failed, r.stopped), (2, 1, 0, False))
        self.assertEqual({i.eid for i in ns.trash.items}, {"item-0", "item-5"})
        self.assertEqual({i.eid for i in ns.filed.items}, {"item-1", "item-99"})
        self.assertEqual(len(ns.inbox.items), 3)
        with open(log, encoding="utf-8-sig") as f:
            rows = list(csv.reader(f))
        self.assertEqual(len(rows), 4)
        self.assertEqual(rows[1][4], "'=1+1")

    def test_stop_and_repeated_errors(self):
        stop = threading.Event()
        stop.set()
        self.assertRaises(common.Stopped, scan.scan_senders, self.ns.inbox, None, stop)
        bad = [common.Message(f"gone-{n}", "a", "", None, "") for n in range(100)]
        r = clean.move_to_deleted(self.ns, self.ns.inbox, bad, self.dir / "l.csv")
        self.assertEqual((r.failed, r.stopped), (25, True))


if __name__ == "__main__":
    unittest.main()
