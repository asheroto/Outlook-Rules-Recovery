"""Self-check for the MS-OXORULE decoders, using synthetic buffers. Run: python test_outlook_rules_recovery.py"""
import struct
from outlook_rules_recovery import Context, decode_buffer, summarize_action, summarize_restriction

ctx = Context()
ctx.by_globcnt[bytes.fromhex("000000000150")] = ["/Root - Mailbox/IPM_SUBTREE/Vendors"]
ctx.parts["/Root - Mailbox/IPM_SUBTREE/Vendors"] = ("Root - Mailbox", "IPM_SUBTREE", "Vendors")
ctx.scope = "/Root - Mailbox/IPM_SUBTREE"

# Condition: no named props, CONTENT(substring, ignorecase) on PR_SUBJECT = "invoice"
s = "invoice".encode("utf-16-le") + b"\0\0"
cond = b"\0\0" + b"\x03" + struct.pack("<HHI", 1, 1, 0x0037001F) + struct.pack("<I", 0x0037001F) + s
c = decode_buffer(cond, "condition", ctx, True)
assert summarize_restriction(c["restriction"]) == "PR_SUBJECT contains 'invoice' [IGNORECASE]", c

# Actions: no named props, version 1, one OP_MOVE with 16-byte store EID and 46-byte folder EID
folder_eid = bytes(38) + bytes.fromhex("000000000150") + b"\0\0"
data = struct.pack("<I", 16) + bytes(16) + struct.pack("<I", 46) + folder_eid
block = b"\x01" + struct.pack("<II", 0, 0) + data
acts = b"\0\0" + struct.pack("<II", 1, 1) + struct.pack("<I", len(block)) + block
a = decode_buffer(acts, "actions", ctx, True)
assert summarize_action(a["actions"][0]) == "OP_MOVE -> /Root - Mailbox/IPM_SUBTREE/Vendors", a

# Truncated buffer must raise, never return partial data silently
try:
    decode_buffer(cond[:-4], "condition", ctx, True)
    raise AssertionError("truncated condition decoded")
except ValueError:
    pass
# Output naming: mailbox name from the file, files directly in the output folder
import tempfile
from collections import defaultdict
from pathlib import Path
from outlook_rules_recovery import base_name, decode_all, output_paths, write_outputs

assert base_name(r"C:\x\user@acme.com - 365_2.ost.recovered") == "user@acme.com - 365_2"
assert base_name("mail.pst") == "mail"


def prop(pid, value=None, blob=b""):
    return {"id": f"0x{pid:04X}", "tag": f"0x{pid:04X}0102", "value": value, "size": len(blob),
            "raw": {"hex": blob.hex()}}


# One server rule moving to a folder that isn't in the OST, plus Outlook's rules set
lost_eid = bytes(38) + bytes.fromhex("0000000009ff") + b"\0\0"
data = struct.pack("<I", 0) + struct.pack("<I", 46) + lost_eid
block = b"\x01" + struct.pack("<II", 0, 0) + data
found = [
    {"folder": "/Root - Mailbox/IPM_SUBTREE/Inbox", "nid": "0x28", "message_class": "IPM.Rule.Version2.Message",
     "properties": [prop(0x65EC, "Vendors"), prop(0x65E9, 1), prop(0x65F3, 10), prop(0x0E9A, blob=cond),
                    prop(0x0E99, blob=b"\0\0" + struct.pack("<III", 1, 1, len(block)) + block)]},
    {"folder": "/Root - Mailbox/IPM_SUBTREE/Inbox", "nid": "0x48", "message_class": "IPM.RuleOrganizer",
     "properties": [prop(0x6802, blob=b"RWZDATA")]},
]
stats = defaultdict(int)
rules = decode_all(found, Context(), stats)
assert any("target folder unknown" in w for w in rules[0]["warnings"]), rules[0]["warnings"]
assert not rules[1]["warnings"] and rules[1]["notes"]  # rules set is expected, not a warning

with tempfile.TemporaryDirectory() as tmp:
    paths = output_paths(Path(tmp), "D:/bk/user@acme.com.ost", {"csv"})
    write_outputs(paths, "D:/bk/user@acme.com.ost", rules, stats)
    assert sorted(p.name for p in Path(tmp).iterdir()) == ["user@acme.com.csv", "user@acme.com.rwz"]
    assert (Path(tmp) / "user@acme.com.rwz").read_bytes() == b"RWZDATA"

# PowerShell export: Exchange can express these two, not the third
from outlook_rules_recovery import ps_str, write_ps1

subj = lambda w: {"type": "CONTENT", "match": "contains", "options": [], "prop": "PR_SUBJECT", "value": {"value": w}}
body = lambda w: {"type": "CONTENT", "match": "contains", "options": [], "prop": "PR_BODY", "value": {"value": w}}
sender = {"type": "PROPERTY", "relop": "==", "prop": "PR_SENDER_SEARCH_KEY",
          "value": {"value": {"hex": b"SMTP:BILLING@ACME.COM\0".hex()}}}
move = lambda parts: {"type": "OP_MOVE", "data": {"folder": {"parts": parts}}}


def rule(name, mailbox, restriction, actions, flags=("ENABLED",)):
    return {"message_class": "IPM.Rule.Version2.Message", "mailbox_parts": mailbox, "name": name,
            "sequence": 10, "enabled": "ENABLED" in flags, "state_flags": list(flags), "provider": "RuleOrganizer",
            "condition": {"restriction": restriction}, "actions": {"actions": actions},
            "condition_summary": summarize_restriction(restriction), "actions_summary": name,
            "properties": [], "warnings": [], "notes": []}


shared = ["Root - Mailbox", "Shared Data", "ACME Billing"]
own = ["Root - Mailbox", "IPM_SUBTREE"]
ps_rules = [
    rule("Acme", shared, {"type": "AND", "restrictions": [sender, {"type": "OR", "restrictions": [
        subj("invoice"), body("invoice")]}]}, [move(shared + ["Vendors/Invoices"])], ("EXIT_LEVEL",)),
    rule("It's done", own, subj("done"), [move(own + ["Deleted Items"])]),
    rule("Two subjects", own, {"type": "AND", "restrictions": [subj("a"), {"type": "OR", "restrictions": [
        subj("b"), subj("c")]}]}, [move(own + ["Deleted Items"])]),
]
with tempfile.TemporaryDirectory() as tmp:
    ps1 = Path(tmp) / "user@acme.com.ps1"
    made, commented, reasons, manual = write_ps1(ps1, "D:/bk/user@acme.com - 365.ost", ps_rules)
    assert (made, commented) == (2, 1) and list(reasons.values()) == [1], reasons
    assert [m[:2] for m in manual] == [("user@acme.com", "Two subjects")], manual
    assert ps_str("it\u2019s") == "'it\u2019\u2019s'"  # curly quotes also end a PowerShell string
    text = ps1.read_text(encoding="utf-8-sig")
    flat = " ".join(text.split())  # ignore the column alignment
    for expected in ("$Mailbox1 = 'ACME Billing'", "$Mailbox2 = 'user@acme.com'",
                     "From = 'billing@acme.com'", "SubjectOrBodyContainsWords = 'invoice'",
                     r"MoveToFolder = ($Mailbox1 + ':\Vendors/Invoices')", "StopProcessingRules = $true",
                     "Enabled = $false", "Name = 'It''s done'", "DeleteMessage = $true",
                     "# SKIPPED: two separate SubjectContainsWords"):
        assert expected in flat, expected
    print(text)  # parsed separately with PowerShell's parser

# "Sent to A or B" is one SentTo parameter with two values
from outlook_rules_recovery import ps_rule

to = lambda a: {"type": "PROPERTY", "relop": "==", "prop": "PR_SEARCH_KEY",
                "value": {"value": {"hex": f"SMTP:{a}\0".upper().encode().hex()}}}
sent_to = {"type": "SUBOBJECT", "subobject": "PR_MESSAGE_RECIPIENTS",
           "restriction": {"type": "OR", "restrictions": [to("a@acme.com"), to("b@acme.com")]}}
assert ps_rule(rule("To two", own, sent_to, [move(own + ["Deleted Items"])]))["SentTo"] == ["a@acme.com", "b@acme.com"]

# No rules file in the OST: the script is written unasked, and an existing one is kept unless --overwrite
with tempfile.TemporaryDirectory() as tmp:
    ost = "D:/bk/user@acme.com.ost"
    script = Path(tmp) / "user@acme.com.ps1"
    assert write_outputs(output_paths(Path(tmp), ost, set()), ost, ps_rules, defaultdict(int)) == [script.name]
    script.write_text("mine")
    assert write_outputs(output_paths(Path(tmp), ost, set()), ost, ps_rules, defaultdict(int)) == []
    assert script.read_text() == "mine"
    write_outputs(output_paths(Path(tmp), ost, set()), ost, ps_rules, defaultdict(int), overwrite=True)
    assert script.read_text(encoding="utf-8-sig") != "mine"
    assert b"\r\r" not in script.read_bytes()  # doubled line endings show as a blank line after every line
print("ok")
