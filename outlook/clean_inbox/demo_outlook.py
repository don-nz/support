"""A pretend mailbox, for trying the interface (--demo) and for the tests."""
import random
from datetime import datetime, timedelta
from types import SimpleNamespace

import outlook_common


class Item:
    def __init__(self, eid, cls, address, smtp, name, subject):
        self.eid, self.folder = eid, None
        self.values = (eid, cls, address, smtp, name,
                       datetime(2026, 12, 1) - timedelta(minutes=eid_number(eid)), subject)

    @property
    def Parent(self):
        return self.folder

    def Delete(self):
        self.folder.items.remove(self)
        self.folder = self.folder.trash
        self.folder.items.append(self)


def eid_number(eid):
    return int(eid.split("-")[1])


class Table:
    def __init__(self, items):
        self.rows, self.names = list(items), []
        self.Columns = SimpleNamespace(RemoveAll=self.names.clear, Add=self.names.append)

    def GetRowCount(self):
        return len(self.rows)

    @property
    def EndOfTable(self):
        return not self.rows

    def GetNextRow(self):
        assert tuple(self.names) == outlook_common.COLUMNS
        values = self.rows.pop(0).values
        return SimpleNamespace(GetValues=lambda: values)


class Folder:
    StoreID = "store-1"

    def __init__(self, eid, trash=None):
        self.EntryID, self.trash, self.items = eid, trash, []

    def add(self, item):
        item.folder = self
        self.items.append(item)

    def GetTable(self):
        return Table(self.items)


class Namespace:
    def __init__(self):
        self.trash = Folder("folder-trash")
        self.inbox = Folder("folder-inbox", self.trash)
        self.filed = Folder("folder-important", self.trash)
        self.DefaultStore = SimpleNamespace(
            StoreID="store-1", DisplayName="demo@example.com", FilePath="",
            IsCachedExchange=True, GetDefaultFolder=lambda n: self.inbox)
        self.Stores = [self.DefaultStore]
        self.CurrentProfileName = "Demo"
        self.Application = SimpleNamespace(Version="demo")

    def GetStoreFromID(self, store_id):
        return self.DefaultStore

    def CompareEntryIDs(self, a, b):
        return a == b

    def GetItemFromID(self, eid, store_id):
        for folder in (self.inbox, self.filed, self.trash):
            for item in folder.items:
                if item.eid == eid:
                    return item
        raise RuntimeError("item not found")


def install(count=3000):
    ns, rnd = Namespace(), random.Random(1)
    senders = [(f"news{n}@shop{n}.example", f"Shop {n} Newsletter") for n in range(60)]
    weights = [1 / (n + 1) for n in range(60)]
    for n, (address, name) in enumerate(rnd.choices(senders, weights, k=count)):
        ns.inbox.add(Item(f"item-{n}", "IPM.Note", address, None, name, f"Offer number {n}"))
    outlook_common.demo_namespace = ns
    return ns
