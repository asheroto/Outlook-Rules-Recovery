"""Prints a realistic run with made-up rules, for README screenshots. Nothing is read; files go to a temp folder.

Run: .venv\\Scripts\\python screenshot_demo.py
"""
import struct
import sys
import tempfile
from pathlib import Path

import outlook_rules_recovery as orr

OST_DIR, OUT_DIR = r"D:\Backup", r"C:\Downloads\Rules"  # shown in place of the temp folders
OST_NAME = "user@contoso.com - 365.ost"
OWN = ("Root - Mailbox", "IPM_SUBTREE")
SHARED = ("Root - Mailbox", "Shared Data", "Contoso Billing")

# (mailbox, rule name, subject word, target folder)
RULES = [
    (OWN, "Invoices", "invoice", ("Vendors", "Invoices")),
    (OWN, "Newsletters", "newsletter", ("Newsletters",)),
    (OWN, "Receipts", "receipt", ("Receipts",)),
    (OWN, "Build alerts", "build failed", ("Alerts",)),
    (SHARED, "Past due", "past due", ("Collections",)),
    (SHARED, "Remittances", "remittance", ("Remittances",)),
]


def prop(pid, value=None, blob=b""):
    return {"id": f"0x{pid:04X}", "tag": f"0x{pid:04X}0102", "value": value, "size": len(blob),
            "raw": {"hex": blob.hex()}}


def subject_contains(word):  # MS-OXORULE condition: CONTENT, substring + ignorecase, on PR_SUBJECT
    s = word.encode("utf-16-le") + b"\0\0"
    return b"\0\0\x03" + struct.pack("<HHI", 1, 1, 0x0037001F) + struct.pack("<I", 0x0037001F) + s


def move_to(globcnt):  # MS-OXORULE actions: one OP_MOVE to the folder with this GlobCnt
    data = struct.pack("<I", 16) + bytes(16) + struct.pack("<I", 46) + bytes(38) + globcnt + b"\0\0"
    block = b"\x01" + struct.pack("<II", 0, 0) + data
    return b"\0\0" + struct.pack("<III", 1, 1, len(block)) + block


def fake_open_store(ost_path):
    orr.section(f"Opening {ost_path}")
    orr.say("..", "Reading the file index (4.7 GB), large files can take a minute...")
    orr.say("ok", "Opened read-only as OST, encryption type 1 (2.4s).")
    return open(__file__, "rb"), None


def fake_scan(pff, ctx, stats):
    orr.section("Scanning folders for hidden rule items")
    orr.say("", "Only hidden (associated) items are opened. Normal mail is skipped unread.")
    found = []
    for i, (mailbox, name, word, target) in enumerate(RULES, 1):
        inbox = mailbox + ("Inbox",)
        folder = mailbox + target
        globcnt = struct.pack(">Q", 0x150 + i)[2:]
        for parts in (inbox, folder):
            ctx.parts["".join("/" + p for p in parts)] = parts
        ctx.by_globcnt[globcnt].append("".join("/" + p for p in folder))
        found.append({"folder": "".join("/" + p for p in inbox), "nid": f"0x{0x8024 + i * 32:X}",
                      "message_class": "IPM.Rule.Version2.Message",
                      "properties": [prop(0x65EC, name), prop(0x65E9, 1), prop(0x65F3, i * 10),
                                     prop(0x0E9A, blob=subject_contains(word)), prop(0x0E99, blob=move_to(globcnt))]})
    found.append({"folder": "/Root - Mailbox/IPM_SUBTREE/Inbox", "nid": "0x8204", "message_class": "IPM.RuleOrganizer",
                  "properties": [prop(0x6802, blob=bytes(18_944))]})
    stats["folders"], stats["fai_items"] = 312, 2_847
    orr.say("ok", f"Scanned 312 folders and 2847 hidden items, found {len(found)} rule items (38.6s).")
    return found


class Swap:
    """stdout that shows the demo paths in place of the temp folders, keeping color."""
    def __init__(self, real, pairs):
        self.real, self.pairs = real, pairs

    def write(self, text):
        for old, new in self.pairs:
            text = text.replace(old, new)
        return self.real.write(text)

    def __getattr__(self, name):
        return getattr(self.real, name)


with tempfile.TemporaryDirectory() as tmp:
    ost_dir, out_dir = Path(tmp) / "Backup", Path(tmp) / "Rules"
    ost_dir.mkdir()
    (ost_dir / OST_NAME).touch()
    orr.open_store, orr.scan = fake_open_store, fake_scan
    orr.elapsed = lambda t0: "41.3s"  # total time, matching the made-up open and scan times
    sys.argv = ["Outlook-Rules-Recovery.exe", str(ost_dir / OST_NAME), str(out_dir), "--ps1", "--batch"]
    sys.stdout = Swap(sys.stdout, [(str(ost_dir), OST_DIR), (str(out_dir), OUT_DIR)])
    try:
        orr.main()
    finally:
        sys.stdout = sys.stdout.real
