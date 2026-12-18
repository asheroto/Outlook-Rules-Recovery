#!/usr/bin/env python3
"""Extract Outlook/Exchange inbox rules from an OST (or PST) file, offline.

Reads the file through a read-only Python handle with libpff (pypff). Only
folder-associated (FAI, NID type 0x08) items whose message class mentions
"rule" are opened; normal mail items are never read.

Usage: python outlook_rules_recovery.py [file.ost] [output_dir] [--csv] [--json] [--raw] [--debug] [-v]
"""
import argparse, base64, csv, datetime, json, os, re, shutil, struct, sys, time, uuid
from collections import defaultdict
from pathlib import Path

try:
    import pypff
except ImportError:
    sys.exit("[fail] pypff is not installed for this Python. Run with .venv\\Scripts\\python outlook_rules_recovery.py, "
             "or install it: python -m pip install -r requirements.txt")

__version__ = "1.0.0"
DONATE = "If this saved your rules, your time, or a headache, please consider sponsoring the project:"
DONATE_URL = "https://github.com/sponsors/asheroto"  # on its own line so it never wraps mid-link

NID_TYPE_ASSOC_MESSAGE = 0x08
DECODED_CLASSES = ("IPM.Rule.Message", "IPM.ExtendedRule.Message", "IPM.Rule.Version2.Message")

# MS-OXPROPS names. The rule message properties are listed under the names used in the request.
PROP_NAMES = {
    0x001A: "PR_MESSAGE_CLASS", 0x0037: "PR_SUBJECT", 0x0017: "PR_IMPORTANCE", 0x0036: "PR_SENSITIVITY",
    0x0039: "PR_CLIENT_SUBMIT_TIME", 0x0040: "PR_RECEIVED_BY_NAME", 0x0042: "PR_SENT_REPRESENTING_NAME",
    0x0057: "PR_MESSAGE_TO_ME", 0x0058: "PR_MESSAGE_CC_ME", 0x0059: "PR_MESSAGE_RECIP_ME",
    0x0065: "PR_SENT_REPRESENTING_EMAIL_ADDRESS", 0x0076: "PR_RECEIVED_BY_EMAIL_ADDRESS",
    0x007D: "PR_TRANSPORT_MESSAGE_HEADERS", 0x0C15: "PR_RECIPIENT_TYPE", 0x0C19: "PR_SENDER_ENTRYID",
    0x0C1A: "PR_SENDER_NAME", 0x0C1D: "PR_SENDER_SEARCH_KEY", 0x0C1E: "PR_SENDER_ADDRTYPE",
    0x0C1F: "PR_SENDER_EMAIL_ADDRESS", 0x0E03: "PR_DISPLAY_CC", 0x0E04: "PR_DISPLAY_TO",
    0x0E06: "PR_MESSAGE_DELIVERY_TIME", 0x0E07: "PR_MESSAGE_FLAGS", 0x0E08: "PR_MESSAGE_SIZE",
    0x0E12: "PR_MESSAGE_RECIPIENTS", 0x0E13: "PR_MESSAGE_ATTACHMENTS", 0x0E1B: "PR_HASATTACH",
    0x0E1D: "PR_NORMALIZED_SUBJECT", 0x0E99: "PR_EXTENDED_RULE_MSG_ACTIONS",
    0x0E9A: "PR_EXTENDED_RULE_MSG_CONDITION", 0x0E9B: "PR_EXTENDED_RULE_SIZE_LIMIT",
    0x0FF9: "PR_RECORD_KEY", 0x0FFF: "PR_ENTRYID", 0x1000: "PR_BODY", 0x1035: "PR_INTERNET_MESSAGE_ID",
    0x3001: "PR_DISPLAY_NAME", 0x3002: "PR_ADDRTYPE", 0x3003: "PR_EMAIL_ADDRESS", 0x300B: "PR_SEARCH_KEY",
    0x3007: "PR_CREATION_TIME", 0x3008: "PR_LAST_MODIFICATION_TIME", 0x39FE: "PR_SMTP_ADDRESS",
    0x65E9: "PR_RULE_MSG_STATE", 0x65EA: "PR_RULE_MSG_USER_FLAGS", 0x65EB: "PR_RULE_MSG_PROVIDER",
    0x65EC: "PR_RULE_MSG_NAME", 0x65ED: "PR_RULE_MSG_LEVEL", 0x65EE: "PR_RULE_MSG_PROVIDER_DATA",
    0x65F3: "PR_RULE_MSG_SEQUENCE", 0x6679: "PR_RULE_CONDITION", 0x6680: "PR_RULE_ACTIONS",
    0x6802: "PR_RW_RULES_STREAM", 0x67F4: "PR_OST_FID_MID (ReplId+GlobCnt)",
}
RULE_STATE = {0x1: "ENABLED", 0x2: "ERROR", 0x4: "ONLY_WHEN_OOF", 0x8: "KEEP_OOF_HIST", 0x10: "EXIT_LEVEL",
              0x20: "SKIP_IF_SCL_IS_SAFE", 0x40: "RULE_PARSE_ERROR", 0x80000000: "CLEAR_OOF_HIST"}
RELOP = {0: "<", 1: "<=", 2: ">", 3: ">=", 4: "==", 5: "!=", 6: "LIKE", 0x64: "MEMBER_OF_DL"}
FUZZY_LOW = {0: "equals", 1: "contains", 2: "starts with"}
FUZZY_HIGH = {0x1: "IGNORECASE", 0x2: "IGNORENONSPACE", 0x4: "LOOSE"}
ACTION_TYPES = {1: "OP_MOVE", 2: "OP_COPY", 3: "OP_REPLY", 4: "OP_OOF_REPLY", 5: "OP_DEFER_ACTION",
                6: "OP_BOUNCE", 7: "OP_FORWARD", 8: "OP_DELEGATE", 9: "OP_TAG", 10: "OP_DELETE",
                11: "OP_MARK_AS_READ"}
FWD_FLAVOR = {0x1: "PRESERVE_SENDER", 0x2: "DO_NOT_MUNGE_MSG", 0x4: "AS_ATTACHMENT", 0x8: "AS_SMS_ALERT"}
REPLY_FLAVOR = {0x1: "DO_NOT_SEND_TO_ORIGINATOR", 0x2: "STOCK_REPLY_TEMPLATE"}
BOUNCE_CODES = {0x0D: "MESSAGE_TOO_LARGE", 0x1F: "FORMS_MISMATCH", 0x26: "ACCESS_DENIED"}


def raw(b):
    return {"hex": b.hex(), "base64": base64.b64encode(b).decode()}


def flags(v, table):
    return [n for bit, n in table.items() if v & bit] + ([hex(v & ~sum(table))] if v & ~sum(table) else [])


def filetime(v):
    try:
        return (datetime.datetime(1601, 1, 1, tzinfo=datetime.timezone.utc)
                + datetime.timedelta(microseconds=v // 10)).isoformat()
    except OverflowError:
        return v


def ascii_strings(b, minlen=6):
    return [s.decode() for s in re.findall(rb"[\x20-\x7e]{%d,}" % minlen, b)]


class Reader:
    def __init__(self, b):
        self.b, self.p = bytes(b), 0

    def take(self, n):
        if n < 0 or self.p + n > len(self.b):
            raise ValueError(f"truncated at offset {self.p}: need {n}, have {len(self.b) - self.p}")
        v = self.b[self.p:self.p + n]
        self.p += n
        return v

    def u8(self): return self.take(1)[0]
    def u16(self): return struct.unpack("<H", self.take(2))[0]
    def u32(self): return struct.unpack("<I", self.take(4))[0]
    def cnt(self, w): return self.u16() if w == 2 else self.u32()
    def left(self): return len(self.b) - self.p

    def done(self):
        if self.left():
            raise ValueError(f"{self.left()} unparsed trailing bytes at offset {self.p}")


# ---- MS-OXCDATA property values and restrictions -------------------------------------------

def prop_label(tag, named):
    pid = tag >> 16
    if pid >= 0x8000 and pid in named:
        n = named[pid]
        return f"named({n.get('name') or n.get('lid')} {n['guid']})"
    return PROP_NAMES.get(pid, f"0x{pid:04X}")


def read_value(r, ptype, w):
    """PropertyValue per MS-OXCDATA 2.11.1; w is the COUNT width (2 standard, 4 extended rules)."""
    if ptype & 0x1000:
        return [read_value(r, ptype & ~0x1000, w) for _ in range(r.cnt(w))]
    fixed = {0x0002: "<h", 0x0003: "<i", 0x0004: "<f", 0x0005: "<d", 0x0006: "<q", 0x0007: "<d",
             0x000A: "<I", 0x0014: "<q"}
    if ptype in fixed:
        fmt = fixed[ptype]
        return struct.unpack(fmt, r.take(struct.calcsize(fmt)))[0]
    if ptype == 0x000B:
        return r.u8() != 0
    if ptype == 0x0040:
        return filetime(struct.unpack("<q", r.take(8))[0])
    if ptype == 0x0048:
        return str(uuid.UUID(bytes_le=r.take(16)))
    if ptype == 0x001F:
        start = r.p
        while r.take(2) != b"\0\0":
            pass
        return r.b[start:r.p - 2].decode("utf-16-le", "replace")
    if ptype == 0x001E:
        start = r.p
        while r.u8():
            pass
        return r.b[start:r.p - 1].decode("cp1252", "replace")
    if ptype in (0x0102, 0x00FB):
        return raw(r.take(r.cnt(w)))
    if ptype == 0x00FD:
        return read_restriction(r, w, {})
    if ptype in (0x0000, 0x0001):
        return None
    raise ValueError(f"unsupported property type 0x{ptype:04X} at offset {r.p}")


def read_tagged(r, w, named):
    tag = r.u32()
    return {"tag": f"0x{tag:08X}", "prop": prop_label(tag, named), "value": read_value(r, tag & 0xFFFF, w)}


def read_restriction(r, w, named):
    t = r.u8()
    if t in (0x00, 0x01):
        return {"type": "AND" if t == 0 else "OR",
                "restrictions": [read_restriction(r, w, named) for _ in range(r.cnt(w))]}
    if t == 0x02:
        return {"type": "NOT", "restriction": read_restriction(r, w, named)}
    if t == 0x03:
        lo, hi, tag = r.u16(), r.u16(), r.u32()
        return {"type": "CONTENT", "match": FUZZY_LOW.get(lo, hex(lo)), "options": flags(hi, FUZZY_HIGH),
                "tag": f"0x{tag:08X}", "prop": prop_label(tag, named), "value": read_tagged(r, w, named)}
    if t == 0x04:
        op, tag = r.u8(), r.u32()
        return {"type": "PROPERTY", "relop": RELOP.get(op, hex(op)), "tag": f"0x{tag:08X}",
                "prop": prop_label(tag, named), "value": read_tagged(r, w, named)}
    if t == 0x05:
        op, t1, t2 = r.u8(), r.u32(), r.u32()
        return {"type": "COMPARE_PROPS", "relop": RELOP.get(op, hex(op)),
                "prop1": prop_label(t1, named), "prop2": prop_label(t2, named)}
    if t == 0x06:
        op, tag, mask = r.u8(), r.u32(), r.u32()
        return {"type": "BITMASK", "relop": "NEZ" if op else "EQZ", "prop": prop_label(tag, named),
                "tag": f"0x{tag:08X}", "mask": f"0x{mask:08X}"}
    if t == 0x07:
        op, tag, size = r.u8(), r.u32(), r.u32()
        return {"type": "SIZE", "relop": RELOP.get(op, hex(op)), "prop": prop_label(tag, named), "size": size}
    if t == 0x08:
        tag = r.u32()
        return {"type": "EXIST", "prop": prop_label(tag, named), "tag": f"0x{tag:08X}"}
    if t == 0x09:
        tag = r.u32()
        return {"type": "SUBOBJECT", "subobject": prop_label(tag, named), "restriction": read_restriction(r, w, named)}
    if t == 0x0A:
        vals = [read_tagged(r, w, named) for _ in range(r.u8())]
        sub = read_restriction(r, w, named) if r.u8() else None
        return {"type": "COMMENT", "values": vals, "restriction": sub}
    if t == 0x0B:
        n = r.u32()
        return {"type": "COUNT", "count": n, "restriction": read_restriction(r, w, named)}
    raise ValueError(f"unknown restriction type 0x{t:02X} at offset {r.p - 1}")


def read_named_info(r):
    """NamedPropertyInformation, MS-OXORULE 2.2.4.2."""
    ids = [r.u16() for _ in range(r.u16())]
    if not ids:
        return {}  # NamedPropertiesSize is only present when NoOfNamedProps > 0
    body = Reader(r.take(r.u32()))
    named = {}
    for pid in ids:
        kind, guid = body.u8(), str(uuid.UUID(bytes_le=body.take(16)))
        if kind == 0:
            named[pid] = {"kind": "LID", "guid": guid, "lid": f"0x{body.u32():08X}"}
        elif kind == 1:
            named[pid] = {"kind": "NAME", "guid": guid, "name": body.take(body.u8()).decode("utf-16-le").rstrip("\0")}
        else:
            raise ValueError(f"unknown named property kind {kind}")
    body.done()
    return named


# ---- MS-OXORULE actions -------------------------------------------------------------------

def try_layouts(data, layouts):
    """Try each parse function; keep the first that consumes the buffer exactly."""
    errs = []
    for name, fn in layouts:
        try:
            r = Reader(data)
            out = fn(r)
            r.done()
            out["layout"] = name
            return out
        except (ValueError, struct.error, UnicodeDecodeError) as e:
            errs.append(f"{name}: {e}")
    raise ValueError("; ".join(errs))


def parse_move(data, ctx):
    def layout(in_store_byte, w):
        def fn(r):
            in_store = r.u8() if in_store_byte else None
            store = r.take(r.cnt(w))
            folder = r.take(r.cnt(w))
            return {"folder_in_this_store": in_store, "store_eid": raw(store),
                    "store_strings": ascii_strings(store), "folder_eid": raw(folder),
                    "folder": ctx.resolve_folder(folder)}
        return fn
    return try_layouts(data, [("extended(u32 sizes)", layout(False, 4)), ("standard(ServerEid)", layout(True, 2)),
                              ("u8+u32 sizes", layout(True, 4)), ("u16 sizes", layout(False, 2))])


def parse_reply(data, ctx):
    def ext(r):
        eid = r.take(r.u32())
        return {"template_eid": raw(eid), "template_guid": str(uuid.UUID(bytes_le=r.take(16))),
                "template": ctx.resolve_message(eid[-8:-2] if len(eid) == 70 else None)}

    def std(r):
        fid, mid = r.take(8), r.take(8)
        return {"template_fid": fid.hex(), "template_mid": mid.hex(),
                "template_guid": str(uuid.UUID(bytes_le=r.take(16))), "template": ctx.resolve_message(mid[2:8])}
    return try_layouts(data, [("extended", ext), ("standard", std)])


def parse_recipients(data, w, named):
    def fn(r):
        recips = []
        for _ in range(r.cnt(w)):
            reserved = r.u8()
            props = [read_tagged(r, w, named) for _ in range(r.cnt(w))]
            by = {p["prop"]: p["value"] for p in props}
            recips.append({"reserved": reserved, "properties": props,
                           "display_name": by.get("PR_DISPLAY_NAME"),
                           "address": by.get("PR_SMTP_ADDRESS") or by.get("PR_EMAIL_ADDRESS")})
        return {"recipients": recips}
    return try_layouts(data, [(f"count width {w}", fn)])


def read_actions(r, w, named, ctx):
    out = []
    for i in range(r.cnt(w)):
        body = Reader(r.take(r.cnt(w)))
        typ, flavor, aflags = body.u8(), body.u32(), body.u32()
        data = body.take(body.left())
        a = {"index": i, "type": ACTION_TYPES.get(typ, f"UNKNOWN_0x{typ:02X}"), "flavor": f"0x{flavor:08X}",
             "action_flags": f"0x{aflags:08X}", "raw_data": raw(data)}
        try:
            if typ in (1, 2):
                a["data"] = parse_move(data, ctx)
            elif typ in (3, 4):
                a["flavor_flags"] = flags(flavor, REPLY_FLAVOR)
                a["data"] = parse_reply(data, ctx)
            elif typ in (7, 8):
                a["flavor_flags"] = flags(flavor, FWD_FLAVOR)
                a["data"] = parse_recipients(data, w, named)
            elif typ == 9:
                a["data"] = try_layouts(data, [("tagged value", lambda rr: read_tagged(rr, w, named))])
            elif typ == 6:
                code = struct.unpack("<I", data)[0]
                a["data"] = {"bounce_code": BOUNCE_CODES.get(code, hex(code))}
            elif typ in (10, 11):
                if data:
                    a["warning"] = f"{len(data)} unexpected data bytes"
            elif typ == 5:
                # Client-only rule: the server copy is a placeholder, the rule itself is in the .rwz data.
                a["note"] = "client-only rule; its details are in Outlook's rules set (.rwz), data kept in raw_data"
            else:
                a["warning"] = "unknown action type; data preserved in raw_data"
        except (ValueError, struct.error) as e:
            a["error"] = f"decode failed: {e}"
        out.append(a)
    return out


def decode_buffer(blob, kind, ctx, extended):
    """Decode condition/actions. Extended (0x0E9A/0x0E99) buffers start with NamedPropertyInformation."""
    widths = (4, 2) if extended else (2, 4)
    errs = []
    for w in widths:
        try:
            r = Reader(blob)
            named = read_named_info(r) if extended else {}
            res = {"count_width": w, "named_properties": {f"0x{k:04X}": v for k, v in named.items()}}
            if kind == "condition":
                res["restriction"] = read_restriction(r, w, named)
            else:
                if extended:
                    res["rule_version"] = r.u32()
                res["actions"] = read_actions(r, w, named, ctx)
            r.done()
            return res
        except (ValueError, struct.error, UnicodeDecodeError) as e:
            errs.append(f"width {w}: {e}")
    raise ValueError("; ".join(errs))


# ---- human-readable summaries -------------------------------------------------------------

def fmt_value(v):
    if isinstance(v, dict) and "hex" in v:
        s = ascii_strings(bytes.fromhex(v["hex"]), 4)
        return f"'{' '.join(s)}'" if s else f"0x{v['hex'][:40]}{'...' if len(v['hex']) > 40 else ''}"
    return repr(v)


def summarize_restriction(x):
    if x is None:
        return ""
    t = x["type"]
    if t in ("AND", "OR"):
        parts = [summarize_restriction(s) for s in x["restrictions"]]
        parts = [p for p in parts if p]  # empty groups, such as an empty safe senders list
        return "" if not parts else parts[0] if len(parts) == 1 else "(" + f" {t} ".join(parts) + ")"
    if t == "NOT":
        inner = summarize_restriction(x["restriction"])
        return f"NOT {inner}" if inner else ""
    if t == "CONTENT":
        opts = f" [{','.join(x['options'])}]" if x["options"] else ""
        return f"{x['prop']} {x['match']} {fmt_value(x['value']['value'])}{opts}"
    if t == "PROPERTY":
        return f"{x['prop']} {x['relop']} {fmt_value(x['value']['value'])}"
    if t == "COMPARE_PROPS":
        return f"{x['prop1']} {x['relop']} {x['prop2']}"
    if t == "BITMASK":
        return f"({x['prop']} & {x['mask']}) {'!= 0' if x['relop'] == 'NEZ' else '== 0'}"
    if t == "SIZE":
        return f"size({x['prop']}) {x['relop']} {x['size']}"
    if t == "EXIST":
        return f"exists({x['prop']})"
    if t == "SUBOBJECT":
        inner = summarize_restriction(x["restriction"])
        return f"any {x['subobject']} where {inner}" if inner else ""
    if t == "COMMENT":
        return summarize_restriction(x["restriction"])
    if t == "COUNT":
        return f"first {x['count']} matching {summarize_restriction(x['restriction'])}"
    return t


def summarize_action(a):
    d, t = a.get("data") or {}, a["type"]
    if a.get("error"):
        return f"{t} (undecoded: {a['error']})"
    if t in ("OP_MOVE", "OP_COPY"):
        f = d.get("folder", {})
        return f"{t} -> {f.get('path') or f.get('note') or 'unresolved folder'}{' (inferred)' if f.get('inferred') else ''}"
    if t in ("OP_FORWARD", "OP_DELEGATE"):
        who = ", ".join(str(r["address"] or r["display_name"]) for r in d.get("recipients", []))
        fl = f" [{','.join(a.get('flavor_flags', []))}]" if a.get("flavor_flags") else ""
        return f"{t} -> {who}{fl}"
    if t in ("OP_REPLY", "OP_OOF_REPLY"):
        tpl = d.get("template") or {}
        return f"{t} with template {tpl.get('nid') or 'unresolved'}"
    if t == "OP_TAG":
        return f"{t} {d.get('prop')} = {fmt_value(d.get('value'))}"
    if t == "OP_BOUNCE":
        return f"{t} {d.get('bounce_code')}"
    return t


# ---- OST traversal --------------------------------------------------------------------------

def record_entries(item):
    out = []
    for i in range(item.number_of_record_sets):
        out.extend(item.get_record_set(i).entries)
    return out


def dump_entry(e):
    tag, ptype = e.entry_type, e.value_type
    d = e.data or b""
    p = {"tag": f"0x{tag:04X}{ptype:04X}", "id": f"0x{tag:04X}", "type": f"0x{ptype:04X}",
         "name": PROP_NAMES.get(tag), "size": len(d)}
    if tag >= 0x8000:
        p["name"] = "named property (pypff does not expose the name mapping)"
    try:
        if ptype in (0x001F, 0x001E):
            p["value"] = e.data_as_string
        elif ptype in (0x0002, 0x0003, 0x0014) and d:
            p["value"] = int.from_bytes(d, "little", signed=True)
        elif ptype == 0x000B and d:
            p["value"] = d[0] != 0
        elif ptype == 0x0040 and len(d) == 8:
            p["value"] = filetime(struct.unpack("<q", d)[0])
        elif ptype == 0x0048 and len(d) == 16:
            p["value"] = str(uuid.UUID(bytes_le=d))
    except Exception as ex:  # keep raw if pypff conversion fails
        p["conversion_error"] = str(ex)
    p["raw"] = raw(d)
    return p


def entry_class(entries):
    for e in entries:
        if e.entry_type == 0x001A:
            return e.data_as_string or ""
    return ""


# Exchange Online folder ID (GlobCnt) -> the OST's own ID for the same default folder.
# Seen identical in mailboxes of different tenants; only the verified pairs are listed.
WELL_KNOWN_FOLDERS = {0x10A: 0x0B, 0x10C: 0x0C}  # Deleted Items, Inbox


class Context:
    def __init__(self):
        self.by_globcnt = defaultdict(list)    # 6-byte GlobCnt -> [folder path]
        self.msg_by_globcnt = {}               # GlobCnt -> rule-related FAI item summary
        self.parts = {}                        # folder path -> tuple of folder names (names may contain '/')
        self.scope = ""                        # parent path of the folder being processed
        self.scope_parts = ()

    def resolve_folder(self, eid):
        if len(eid) == 46:
            gc = eid[38:44]          # Folder EntryID: flags, provider UID, type, DatabaseGuid, GlobCnt, pad
        elif len(eid) == 24 and eid[0] == 1:
            gc = eid[3:9]            # ServerEid: Ours, FolderId(ReplId+GlobCnt), MessageId, Instance
        else:
            return {"note": f"unrecognized folder id format ({len(eid)} bytes)"}
        cands = self.by_globcnt.get(gc, [])
        scoped = [c for c in cands if c.startswith(self.scope + "/")]
        res = {"globcnt": gc.hex()}
        local = WELL_KNOWN_FOLDERS.get(int.from_bytes(gc, "big"))
        if not scoped and local:
            # The OST renumbers these default folders of its own mailbox; Exchange Online's IDs for them are fixed.
            mine = [c for c in self.by_globcnt.get(local.to_bytes(6, "big"), []) if c.startswith(self.scope + "/")]
            if len(mine) == 1:
                res.update(path=mine[0], parts=list(self.parts[mine[0]]), inferred=True,
                           note="matched by Exchange's fixed ID for this default folder")
                return res
        leaves = {self.parts[c][-1] for c in cands}
        if len(scoped) == 1 or len(cands) == 1:
            res["path"] = (scoped or cands)[0]
            res["parts"] = list(self.parts[res["path"]])
        elif not scoped and len(leaves) == 1:
            # The OST renumbers the own mailbox's default folders, so they don't match; other cached
            # mailboxes keep Exchange IDs, which Exchange assigns to default folders in a fixed order.
            leaf = leaves.pop()
            res["path"] = f"{self.scope}/{leaf}"
            res["parts"] = list(self.scope_parts) + [leaf]
            res["inferred"] = True
            res["note"] = "inferred from the same folder ID in other mailboxes: " + ", ".join(cands)
        elif cands:
            res["note"] = "ambiguous; candidates listed"
            res["candidates"] = cands
        else:
            res["note"] = "folder not present in this OST (deleted, or in another mailbox)"
        return res

    def resolve_message(self, gc):
        return self.msg_by_globcnt.get(gc) if gc else None


# ---- console output (same conventions as Test-SMTP) ----------------------------------------

VERBOSE = False
TTY = sys.stdout.isatty()
_progress_shown = False
# Color only on a real console, never in redirected output; NO_COLOR is the usual opt-out.
COLOR = TTY and "NO_COLOR" not in os.environ
if COLOR:
    os.system("")  # fixed empty command, no input involved: turns on ANSI colors in older Windows consoles
TAG_COLORS = {"ok": "92", "warn": "93", "fail": "91", "skip": "90", "debug": "90"}


def paint(text, code):
    return f"\033[{code}m{text}\033[0m" if COLOR else text


def _clear_progress():
    global _progress_shown
    if _progress_shown:
        sys.stdout.write("\r" + " " * (shutil.get_terminal_size().columns - 1) + "\r")
        _progress_shown = False


def say(tag, message, *details):
    _clear_progress()
    print(f"{paint(f'[{tag}]', TAG_COLORS.get(tag, '0'))} {message}" if tag else message)
    for d in details:
        print(f"  {d}")
    sys.stdout.flush()


def debug(message):
    if VERBOSE:
        say("debug", message)


def section(title):
    _clear_progress()
    print("\n" + "-" * 60)
    print(paint(title, "96"))
    print("-" * 60)


def progress(message):
    """One self-overwriting status line on a console; occasional plain lines when redirected."""
    global _progress_shown
    if TTY:
        width = shutil.get_terminal_size().columns - 1
        sys.stdout.write("\r" + message[:width].ljust(width))
        sys.stdout.flush()
        _progress_shown = True
    else:
        print(message, flush=True)


def human_size(n):
    for unit in ("bytes", "KB", "MB", "GB", "TB"):
        if n < 1024 or unit == "TB":
            return f"{n:.1f} {unit}" if unit != "bytes" else f"{n} bytes"
        n /= 1024


def elapsed(t0):
    return f"{time.monotonic() - t0:.1f}s"


class LockedFile(Exception):
    pass


class NotOutlookData(Exception):
    pass


# ---- extraction -----------------------------------------------------------------------------

def iter_folders(folder, parts, stats):
    """Yield (folder, path, parts). The path is for display; parts keep names that contain '/'."""
    path = "".join("/" + p for p in parts)
    yield folder, path, parts
    for j in range(folder.number_of_sub_folders):
        try:
            sub = folder.get_sub_folder(j)
        except Exception as e:
            stats["folder_errors"] += 1
            say("warn", f"Cannot open sub folder {j} of {path or '/'}: {e}")
            continue
        yield from iter_folders(sub, parts + (sub.name or f"(unnamed 0x{sub.identifier:X})",), stats)


def open_store(ost_path):
    section(f"Opening {ost_path}")
    size = Path(ost_path).stat().st_size
    say("..", f"Reading the file index ({human_size(size)}), large files can take a minute...")
    t0 = time.monotonic()
    fh = open(ost_path, "rb")  # read-only handle; libpff never gets a writable path
    if fh.read(4) != b"!BDN":  # every OST and PST starts with these bytes
        fh.close()
        raise NotOutlookData(ost_path)
    fh.seek(0)
    pff = pypff.file()
    try:
        pff.open_file_object(fh)
    except OSError as e:
        fh.close()
        if "Permission denied" in str(e):
            raise LockedFile(ost_path) from e
        raise
    kind = {ord("o"): "OST", ord("p"): "PST", ord("a"): "PAB"}.get(pff.content_type, f"type {pff.content_type}")
    say("ok", f"Opened read-only as {kind}, encryption type {pff.encryption_type} ({elapsed(t0)}).")
    return fh, pff


def scan(pff, ctx, stats):
    """Pass 1: folder paths and folder IDs; collect rule-related FAI items."""
    section("Scanning folders for hidden rule items")
    say("", "Only hidden (associated) items are opened. Normal mail is skipped unread.")
    t0, last = time.monotonic(), 0.0
    found = []
    for folder, path, parts in iter_folders(pff.root_folder, (), stats):
        stats["folders"] += 1
        ctx.parts[path] = parts
        now = time.monotonic()
        if now - last > (0.1 if TTY else 5):
            last = now
            progress(f"  {stats['folders']} folders, {stats['fai_items']} hidden items, "
                     f"{len(found)} rule items - {path or '/'}")
        try:
            for e in record_entries(folder):
                if e.entry_type == 0x67F4 and e.data and len(e.data) == 8:
                    ctx.by_globcnt[bytes(e.data[2:8])].append(path)
        except Exception as e:
            say("warn", f"Cannot read properties of folder {path}: {e}")
        for k in range(folder.number_of_sub_items):
            try:
                item = folder.get_sub_item(k)
            except Exception as e:
                stats["item_open_errors"] += 1
                debug(f"Cannot open item {k} of {path}: {e}")
                continue
            if item.identifier & 0x1F != NID_TYPE_ASSOC_MESSAGE:
                continue  # not FAI: folders and normal mail are never read
            stats["fai_items"] += 1
            try:
                entries = record_entries(item)
                cls = entry_class(entries)
            except Exception as e:
                stats["fai_read_errors"] += 1
                say("warn", f"Cannot read hidden item 0x{item.identifier:X} in {path}: {e}")
                continue
            if "rule" not in cls.lower():
                continue
            debug(f"Found {cls} 0x{item.identifier:X} in {path}")
            rec = {"folder": path, "nid": f"0x{item.identifier:X}", "message_class": cls,
                   "properties": [dump_entry(e) for e in entries]}
            found.append(rec)
            fidmid = next((e.data for e in entries if e.entry_type == 0x67F4 and e.data and len(e.data) == 8), None)
            if fidmid:
                ctx.msg_by_globcnt[bytes(fidmid[2:8])] = {"nid": rec["nid"], "folder": path, "message_class": cls}
    say("ok", f"Scanned {stats['folders']} folders and {stats['fai_items']} hidden items, "
              f"found {len(found)} rule items ({elapsed(t0)}).")
    if stats["item_open_errors"]:
        say("warn", f"{stats['item_open_errors']} items could not be opened by libpff.",
            "Any rules among them are missing from the output. Run with -v to list them.")
    return found


def decode_rule(rec, ctx, stats):
    folder_parts = ctx.parts.get(rec["folder"], tuple(rec["folder"].split("/")[1:]))
    ctx.scope_parts = folder_parts[:-1]  # the mailbox root holding this Inbox
    ctx.scope = "".join("/" + p for p in ctx.scope_parts)
    by_id = {int(p["id"], 16): p for p in rec["properties"]}
    val = lambda pid: by_id.get(pid, {}).get("value")
    rule = {"folder": rec["folder"], "nid": rec["nid"], "message_class": rec["message_class"],
            "is_inbox": folder_parts[-1].lower() == "inbox" if folder_parts else False,
            "mailbox_parts": list(ctx.scope_parts),
            "name": val(0x65EC), "sequence": val(0x65F3), "state": val(0x65E9),
            "state_flags": flags(val(0x65E9) or 0, RULE_STATE), "enabled": bool((val(0x65E9) or 0) & 1),
            "user_flags": val(0x65EA), "level": val(0x65ED), "provider": val(0x65EB),
            "provider_data": by_id.get(0x65EE, {}).get("raw"), "warnings": [], "notes": []}
    # warnings: needs a person to look at it. notes: expected, recorded for completeness.
    decoded = rec["message_class"] in DECODED_CLASSES
    if not decoded:
        rule["notes"].append(f"message class {rec['message_class']} is not a rule definition "
                             "covered by MS-OXORULE; properties preserved raw")
    for pid, kind, ext in ((0x0E9A, "condition", True), (0x0E99, "actions", True),
                           (0x6679, "condition", False), (0x6680, "actions", False)):
        p = by_id.get(pid)
        if not p:
            continue
        try:
            rule[kind] = decode_buffer(bytes.fromhex(p["raw"]["hex"]), kind, ctx, ext)
            rule[kind]["source_property"] = p["tag"]
        except ValueError as e:
            stats["decode_errors"] += 1
            rule["warnings"].append(f"{p['tag']} {kind} not decoded: {e}")
    if decoded and "actions" not in rule:
        rule["warnings"].append("no actions property found")
    if by_id.get(0x6802):
        rule["notes"].append("PR_RW_RULES_STREAM (Outlook's rules set, undocumented format) "
                             "not decoded; written as-is to the .rwz file for Outlook's Import Rules")
    for a in rule.get("actions", {}).get("actions", []):
        stats["decode_errors"] += bool(a.get("error"))
        if a.get("error") or a.get("warning"):
            rule["warnings"].append(f"action {a['index']} {a['type']}: {a.get('error') or a.get('warning')}")
        if a.get("note"):
            rule["notes"].append(f"action {a['index']} {a['type']}: {a['note']}")
        target = (a.get("data") or {}).get("folder")
        if target and not target.get("path"):
            rule["warnings"].append(f"{a['type']} target folder unknown ({target.get('note')}); "
                                    "pick the folder again after import")
        elif target and target.get("inferred"):
            stats["inferred_folders"] += 1
            rule["notes"].append(f"{a['type']} target {target['path']} {target['note']}")
    act_types = [a["type"] for a in rule.get("actions", {}).get("actions", [])]
    if "OP_DEFER_ACTION" in act_types and "EXIT_LEVEL" in rule["state_flags"]:
        rule["warnings"].append("client-only rule with 'stop processing more rules': on .rwz import Outlook asks "
                                "whether to block later server rules; answer Yes to keep the original behavior")
    rule["condition_summary"] = summarize_restriction(rule.get("condition", {}).get("restriction"))
    if decoded and "condition" not in rule:
        rule["condition_summary"] = "(no condition: applies to all messages)"
    rule["actions_summary"] = "; ".join(summarize_action(a) for a in rule.get("actions", {}).get("actions", []))
    rule["properties"] = rec["properties"]
    stats["rules_with_warnings"] += bool(rule["warnings"])
    return rule


def print_rule(r):
    """Full listing of one rule, for -v."""
    label = r["name"] or f"(unnamed {r['message_class']})"
    seq = f"#{r['sequence']}" if r["sequence"] is not None else "-"
    if r["message_class"] not in DECODED_CLASSES:
        say("keep", f"{seq:>5} {label} (stored raw)")
        return
    say("warn" if r["warnings"] else "ok", f"{seq:>5} {label} ({'enabled' if r['enabled'] else 'disabled'})")
    if r.get("condition_summary"):
        print(f"        if   {r['condition_summary'][:150]}")
    if r.get("actions_summary"):
        print(f"        then {r['actions_summary'][:150]}")
    for w in r["warnings"]:
        print(f"        warn {w[:150]}")
    for n in r["notes"]:
        print(f"        note {n[:150]}")


def decode_all(found, ctx, stats):
    """Pass 2: decode every rule item. One line per folder plus warnings; everything with -v."""
    section("Decoding rules")
    order = lambda r: (r["folder"], r["sequence"] if r["sequence"] is not None else 1 << 31)
    rules = sorted((decode_rule(rec, ctx, stats) for rec in found), key=order)
    for folder in dict.fromkeys(r["folder"] for r in rules):
        here = [r for r in rules if r["folder"] == folder]
        real = [r for r in here if r["message_class"] in DECODED_CLASSES]
        enabled = sum(r["enabled"] for r in real)
        flagged = sum(bool(r["warnings"]) for r in here)
        tail = f", {flagged} need attention" if flagged else ""
        if VERBOSE:
            print(f"\n{folder}")
        say("warn" if flagged else "ok", f"{folder}: {len(real)} rules ({enabled} enabled){tail}")
        if VERBOSE:
            for r in here:
                print_rule(r)
            continue
        # One line per distinct problem, with the rules it affects.
        by_warning = defaultdict(list)
        for r in here:
            for w in r["warnings"]:
                by_warning[w].append(r["name"] or f"(unnamed {r['message_class']})")
        for w, names in by_warning.items():
            shown = ", ".join(names[:4]) + (f", and {len(names) - 4} more" if len(names) > 4 else "")
            print(f"  {len(names)} rule(s): {w}")
            print(f"    {shown}")
    if VERBOSE:
        print()
    say("ok", f"Decoded {len(rules)} items, {stats['decode_errors']} decode errors.")
    if not VERBOSE:
        if stats["inferred_folders"]:
            print(f"  {stats['inferred_folders']} move targets were matched by folder ID (usually Deleted Items).")
        print("  Run with -v to list every rule with its conditions and actions.")
    return rules


def safe(s):
    return re.sub(r"[^A-Za-z0-9._-]+", "_", s).strip("_")[:80]


# ---- PowerShell export (New-InboxRule) -------------------------------------------------------

class Unsupported(Exception):
    """A condition or action New-InboxRule cannot express; the rule is written commented out."""


IMPORTANCE = {0: "Low", 1: "Normal", 2: "High"}
SENSITIVITY = {0: "Normal", 1: "Personal", 2: "Private", 3: "CompanyConfidential"}
SENDER_PROPS = {"PR_SENDER_SEARCH_KEY", "PR_SENDER_EMAIL_ADDRESS", "PR_SENDER_NAME",
                "PR_SENT_REPRESENTING_EMAIL_ADDRESS", "PR_SENT_REPRESENTING_NAME"}
RECIPIENT_PROPS = {"PR_SEARCH_KEY", "PR_EMAIL_ADDRESS", "PR_SMTP_ADDRESS", "PR_DISPLAY_NAME"}
CONTAINS_PARAM = {"PR_SUBJECT": "SubjectContainsWords", "PR_BODY": "BodyContainsWords",
                  "PR_TRANSPORT_MESSAGE_HEADERS": "HeaderContainsWords"}
ME_PARAM = {"PR_MESSAGE_TO_ME": "MyNameInToBox", "PR_MESSAGE_CC_ME": "MyNameInCcBox",
            "PR_MESSAGE_RECIP_ME": "MyNameInToOrCcBox"}


def text_of(v):
    """Text of a decoded value. Search keys such as b'SMTP:USER@X.COM\\0' become 'user@x.com'."""
    if isinstance(v, dict) and "hex" in v:
        v = bytes.fromhex(v["hex"]).split(b"\0")[0].decode("ascii", "replace")
    if not isinstance(v, str):
        raise Unsupported(f"non-text value {v!r}")
    return v[5:].lower() if v.upper().startswith("SMTP:") else v


def ps_leaf(x):
    """One restriction -> (New-InboxRule parameter, value), or None for an always-true placeholder."""
    t = x["type"]
    if t == "COMMENT":
        return ps_leaf(x["restriction"]) if x["restriction"] else None
    if t == "EXIST" and x["prop"] == "PR_MESSAGE_CLASS":
        return None  # every message has a class; Outlook's placeholder for "all messages"
    if t == "CONTENT":
        prop, val = x["prop"], text_of(x["value"]["value"])
        if prop in CONTAINS_PARAM:
            return CONTAINS_PARAM[prop], val
        if prop in SENDER_PROPS:
            return ("From" if x["match"] == "equals" and "@" in val else "FromAddressContainsWords"), val
    if t == "PROPERTY" and x["relop"] == "==":
        prop, v = x["prop"], x["value"]["value"]
        if prop in SENDER_PROPS:
            return "From", text_of(v)
        if prop == "PR_IMPORTANCE" and v in IMPORTANCE:
            return "WithImportance", IMPORTANCE[v]
        if prop == "PR_SENSITIVITY" and v in SENSITIVITY:
            return "WithSensitivityLevel", SENSITIVITY[v]
        if prop in ME_PARAM and v is True:
            return ME_PARAM[prop], True
    if t == "PROPERTY" and x["prop"] == "PR_MESSAGE_SIZE" and isinstance(x["value"]["value"], int):
        kb = max(1, x["value"]["value"] // 1024)
        if x["relop"] in (">", ">="):
            return "WithinSizeRangeMinimum", f"{kb}KB"
        if x["relop"] in ("<", "<="):
            return "WithinSizeRangeMaximum", f"{kb}KB"
    if t == "BITMASK" and x["prop"] == "PR_MESSAGE_FLAGS" and x["mask"] == "0x00000010":
        return "HasAttachment", x["relop"] == "NEZ"  # MSGFLAG_HASATTACH
    raise Unsupported(f"condition not supported by New-InboxRule: {summarize_restriction(x) or x['type']}")


def ps_recipients(x, whole):
    """Restriction on a message's recipients -> (parameter, [values]); several recipients are OR'ed."""
    t = x["type"] if x else None
    if t == "COMMENT":
        return ps_recipients(x["restriction"], whole)
    if t == "OR" or (t == "AND" and len(x["restrictions"]) == 1):
        got = [ps_recipients(c, whole) for c in x["restrictions"]]
        if got and len({g[0] for g in got}) == 1:
            return got[0][0], [v for g in got for v in g[1]]
    elif x and x.get("prop") in RECIPIENT_PROPS:
        if t == "PROPERTY" and x["relop"] == "==":
            return "SentTo", [text_of(x["value"]["value"])]
        if t == "CONTENT":
            return "RecipientAddressContainsWords", [text_of(x["value"]["value"])]
    raise Unsupported(f"condition not supported by New-InboxRule: {summarize_restriction(whole)}")


def ps_term(x):
    """One AND term -> (parameter, [values]) or None. Values of one parameter are OR'ed by Exchange."""
    t = x["type"]
    if t == "COMMENT":
        return ps_term(x["restriction"]) if x["restriction"] else None
    if t in ("AND", "OR") and len(x["restrictions"]) == 1:
        return ps_term(x["restrictions"][0])
    if t == "NOT":
        inner = ps_term(x["restriction"])
        if inner is None or inner[0].startswith("ExceptIf"):
            raise Unsupported(f"exception not supported by New-InboxRule: {summarize_restriction(x)}")
        return "ExceptIf" + inner[0], inner[1]
    if t == "OR":
        got = [g for g in (ps_term(c) for c in x["restrictions"]) if g]
        if not got:
            return None
        params = {g[0] for g in got}
        values = [v for g in got for v in g[1]]
        if len(params) == 1:
            return params.pop(), values
        by = {p: [v for g in got if g[0] == p for v in g[1]] for p in params}
        if params == {"SubjectContainsWords", "BodyContainsWords"} and \
                set(by["SubjectContainsWords"]) == set(by["BodyContainsWords"]):
            return "SubjectOrBodyContainsWords", by["SubjectContainsWords"]
        raise Unsupported(f"OR across different fields not supported by New-InboxRule: {summarize_restriction(x)}")
    if t == "AND":
        raise Unsupported(f"nested AND not supported by New-InboxRule: {summarize_restriction(x)}")
    if t == "SUBOBJECT" and x["subobject"] == "PR_MESSAGE_RECIPIENTS":
        return ps_recipients(x["restriction"], x)
    leaf = ps_leaf(x)
    return None if leaf is None else (leaf[0], [leaf[1]])


def and_terms(x):
    if x is None:
        return []
    if x["type"] == "COMMENT":
        return and_terms(x["restriction"])
    if x["type"] == "AND":
        return [t for c in x["restrictions"] for t in and_terms(c)]
    return [x]


def ps_rule(rule):
    """Decoded rule -> ordered New-InboxRule parameters. Raises Unsupported with the reason."""
    params = {"Name": rule["name"]}
    for term in and_terms(rule.get("condition", {}).get("restriction")):
        got = ps_term(term)
        if got is None:
            continue
        name, values = got
        if name in params:
            raise Unsupported(f"two separate {name} conditions must both match, New-InboxRule can't require that")
        params[name] = values[0] if isinstance(values[0], bool) else values
    base = rule["mailbox_parts"]
    for a in rule.get("actions", {}).get("actions", []):
        t, d = a["type"], a.get("data") or {}
        if t in ("OP_MOVE", "OP_COPY"):
            parts = (d.get("folder") or {}).get("parts")
            if not parts or parts[:len(base)] != base:
                raise Unsupported(f"{t} target folder unknown or in another mailbox")
            rel = parts[len(base):]
            if t == "OP_MOVE" and rel == ["Deleted Items"]:
                params["DeleteMessage"] = True  # New-InboxRule's DeleteMessage moves to Deleted Items
            else:
                params["MoveToFolder" if t == "OP_MOVE" else "CopyToFolder"] = ("folder", rel)
        elif t in ("OP_FORWARD", "OP_DELEGATE"):
            flavor = set(a.get("flavor_flags", []))
            key = ("ForwardAsAttachmentTo" if "AS_ATTACHMENT" in flavor else
                   "RedirectTo" if t == "OP_DELEGATE" or "PRESERVE_SENDER" in flavor else "ForwardTo")
            params[key] = [r["address"] or r["display_name"] for r in d.get("recipients", [])]
        elif t == "OP_MARK_AS_READ":
            params["MarkAsRead"] = True
        elif t == "OP_DELETE":
            params["DeleteMessage"] = True  # ponytail: soft delete; switch to PermanentDelete if a hard delete matters
        elif t == "OP_TAG" and d.get("prop") == "PR_IMPORTANCE" and d.get("value") in IMPORTANCE:
            params["MarkImportance"] = IMPORTANCE[d["value"]]
        elif t == "OP_TAG" and "Keywords" in str(d.get("prop")):
            v = d.get("value")
            params["ApplyCategory"] = v if isinstance(v, list) else [v]
        else:
            raise Unsupported(f"action {t}{' ' + str(d.get('prop')) if t == 'OP_TAG' else ''} "
                              "has no New-InboxRule equivalent")
    if len(params) == 1:
        raise Unsupported("no actions")
    if "EXIT_LEVEL" in rule["state_flags"]:
        params["StopProcessingRules"] = True
    if not rule["enabled"]:
        params["Enabled"] = False
    return params


def ps_str(s):
    # PowerShell also treats curly single quotes as string delimiters; each is escaped by doubling.
    return "'" + re.sub("(['‘’‚‛])", r"\1\1", str(s)) + "'"


def ps_value(v, mbx_var):
    if isinstance(v, bool):
        return "$true" if v else "$false"
    if isinstance(v, tuple):  # ("folder", [names]) -> "<mailbox>:\Inbox\Sub"
        return f"({mbx_var} + {ps_str(':' + chr(92) + chr(92).join(v[1]))})"
    if isinstance(v, list):
        return ps_str(v[0]) if len(v) == 1 else "@(" + ", ".join(ps_str(x) for x in v) + ")"
    return ps_str(v)


def skip_reason(rule):
    """Rules that should not be recreated with New-InboxRule, and why."""
    types = [a["type"] for a in rule.get("actions", {}).get("actions", [])]
    if rule["provider"] == "JunkEmailRule" or rule["name"] == "Junk E-mail Rule":
        return "Junk Email rule: managed by the junk email settings (Set-MailboxJunkEmailConfiguration)"
    if any(t in ("OP_OOF_REPLY", "OP_REPLY") for t in types) or str(rule["name"]).startswith("Microsoft.Exchange.OOF"):
        return "automatic reply: use Set-MailboxAutoReplyConfiguration"
    if "OP_DEFER_ACTION" in types:
        return "client-only rule (runs in Outlook): restore it with the .rwz file"
    return None


def write_ps1(path, ost_path, rules):
    """A reviewable script that recreates the server rules with New-InboxRule, -WhatIf supported."""
    own = base_name(ost_path).split(" - ")[0]
    mailboxes, lines, seen = {}, [], {}
    made_by, reasons = defaultdict(int), defaultdict(int)
    manual = []  # (mailbox, rule, reason): real rules New-InboxRule can't express
    made = commented = 0
    for r in rules:
        if r["message_class"] not in DECODED_CLASSES:
            continue
        key = tuple(r["mailbox_parts"])
        if key not in mailboxes:
            shared = "Shared Data" in key
            mailboxes[key] = (f"$Mailbox{len(mailboxes) + 1}", key[-1] if shared else own,
                              "shared mailbox, named as in Outlook" if shared else "own mailbox, from the OST name")
            lines += ["", "# " + "-" * 76, f"# {mailboxes[key][1]}", "# " + "-" * 76]
        var = mailboxes[key][0]
        name = r["name"] or "(unnamed)"
        lines += ["", f"# {name} (#{r['sequence']}, {'enabled' if r['enabled'] else 'disabled'})",
                  f"#   if   {r['condition_summary']}", f"#   then {r['actions_summary']}"]
        sig = (key, name, r["condition_summary"], r["actions_summary"])
        reason = skip_reason(r)
        if not reason and sig in seen:
            reason = f"duplicate of #{seen[sig]} above"
        seen.setdefault(sig, r["sequence"])
        if not reason:
            try:
                params = ps_rule(r)
            except Unsupported as e:
                reason = str(e)
                manual.append((mailboxes[key][1], name, reason))
        if reason:
            lines.append(f"# SKIPPED: {reason}")
            commented += 1
            reasons["duplicate of another rule" if reason.startswith("duplicate") else reason.split(":")[0]] += 1
            continue
        width = max(len(k) for k in params)
        lines.append(f"Add-Rule {var} @{{")
        lines += [f"    {k.ljust(width)} = {ps_value(v, var)}" for k, v in params.items()]
        lines.append("}")
        made += 1
        made_by[key] += 1

    head = [
        "<#",
        f"Recreates the Outlook inbox rules that Outlook-Rules-Recovery v{__version__} recovered from",
        f"{Path(ost_path).name}, generated {datetime.date.today().isoformat()}.",
        "",
        f"Rules created: {made}. Commented out with the reason (SKIPPED): {commented}.",
        "Client-only rules are in the .rwz file, when the OST had one.",
        "",
        "Review it, preview with -WhatIf, then run it:",
        "    & '.\\" + path.name + "' -WhatIf",
        "    & '.\\" + path.name + "'",
        "    & '.\\" + path.name + "' -Mailbox 'name or address'",
        "",
        "It asks for each mailbox before creating anything. -Mailbox picks mailboxes",
        "without asking, and -WhatIf previews all of them.",
        "",
        "Installs the ExchangeOnlineManagement module if it is missing, then connects to",
        "Exchange Online. For your own mailbox, sign in as yourself. Shared and other users'",
        "mailboxes need an Exchange admin account: Full Access alone does not allow",
        "New-InboxRule on another mailbox.",
        "Rules are created in their original order. A rule whose name already exists in",
        "the mailbox is skipped, so the script is safe to rerun.",
        "#>",
        "[CmdletBinding(SupportsShouldProcess)]",
        "param(",
        "    # Only these mailboxes, without asking. Use the names set below.",
        "    [string[]]$Mailbox",
        ")",
        "",
        '$ErrorActionPreference = "Stop"',
        "",
        "# Mailboxes the rules belong to. Shared mailboxes are named as they appeared in",
        "# Outlook; replace a name with the mailbox's email address if it isn't unique.",
    ]
    width = max([len(v[0]) for v in mailboxes.values()] or [0])
    head += [f"{v[0].ljust(width)} = {ps_str(v[1])}  # {v[2]}" for v in mailboxes.values()]
    head += [
        "",
        "# -- Which mailboxes ----------------------------------------------------------",
        "$plan = [ordered]@{  # mailbox = rules this script creates in it",
    ]
    head += [f"    {v[0].ljust(width)} = {made_by[k]}" for k, v in mailboxes.items()]
    head += [
        "}",
        "$selected = @(foreach ($name in $plan.Keys) {",
        "    if ($Mailbox) { if ($Mailbox -contains $name) { $name } }",
        "    elseif ($WhatIfPreference) { $name }",
        "    elseif ((Read-Host \"Recreate $($plan[$name]) rule(s) in '$name'? (y/n) [n]\") -like 'y*') { $name }",
        "})",
        "if (-not $selected) {",
        "    Write-Output \"No mailbox selected, nothing to do. Mailboxes in this script: $($plan.Keys -join ', ')\"",
        "    return",
        "}",
        "",
        "# -- Prerequisites ----------------------------------------------------------",
        "# Setup runs for real even under -WhatIf, because the preview needs a connection",
        "# to read each mailbox's existing rules. Only creating rules is previewed.",
        "$preview = [bool]$WhatIfPreference",
        "$WhatIfPreference = $false",
        "if (Get-Module -ListAvailable -Name ExchangeOnlineManagement) {",
        '    Write-Output "[ok] ExchangeOnlineManagement module is installed."',
        "} else {",
        '    Write-Output "[..] Installing the ExchangeOnlineManagement module for the current user..."',
        "    Install-Module ExchangeOnlineManagement -Scope CurrentUser",
        '    Write-Output "[ok] ExchangeOnlineManagement module installed."',
        "}",
        "Import-Module ExchangeOnlineManagement",
        "",
        "if (Get-ConnectionInformation -ErrorAction SilentlyContinue) {",
        '    Write-Output "[ok] Already connected to Exchange Online."',
        "} else {",
        '    Write-Output "[..] Connecting to Exchange Online, sign in (an Exchange admin for shared mailboxes)..."',
        "    Connect-ExchangeOnline -ShowBanner:$false",
        "    # This script opened the connection, so it closes it at the end. A connection",
        "    # you already had is left alone.",
        "    $global:RulesRecoveryConnected = $true",
        '    Write-Output "[ok] Connected."',
        "}",
        "",
        "# -- Rules ------------------------------------------------------------------",
        "$existing = @{}",
        "$folders = @{}",
        "$failures = 0",
        "# Outlook caches a shared mailbox's folders without their parents, so a folder path",
        "# recovered for one can be missing 'Inbox\\' or another parent. For these mailboxes",
        "# the folder is looked up by name in the live mailbox.",
        "$sharedMailboxes = @(" + ", ".join(v[0] for k, v in mailboxes.items() if "Shared Data" in k) + ")",
        "",
        "function Find-Folder {",
        "    param([string]$Mailbox, [string]$Target)  # Target is '<mailbox>:\\Folder'",
        "    if (-not $folders.ContainsKey($Mailbox)) {",
        "        $folders[$Mailbox] = @(Get-MailboxFolderStatistics -Identity $Mailbox -ErrorAction Stop |",
        "            Where-Object { $_.FolderPath -notlike '/Deleted Items/*' -and $_.FolderPath -notlike '/Recoverable Items*' })",
        "    }",
        "    $want = $Target.Substring($Mailbox.Length + 1) -replace '\\\\', '/'",
        "    $hit = @($folders[$Mailbox] | Where-Object FolderPath -eq $want)",
        "    if (-not $hit) {",
        "        $leaf = ($want -split '/')[-1]",
        "        $hit = @($folders[$Mailbox] | Where-Object { ($_.FolderPath -split '/')[-1] -eq $leaf })",
        "        if ($hit.Count -ne 1) { throw \"folder '$leaf' was found $($hit.Count) times in the mailbox, expected once\" }",
        "    }",
        "    return $Mailbox + ':' + ($hit[0].FolderPath -replace '/', '\\')",
        "}",
        "",
        "function Add-Rule {",
        "    param([string]$Mailbox, [hashtable]$Rule)",
        "    if ($selected -notcontains $Mailbox) { return }",
        "    if (-not $existing.ContainsKey($Mailbox)) {",
        "        $existing[$Mailbox] = @(Get-InboxRule -Mailbox $Mailbox -ErrorAction Stop | ForEach-Object Name)",
        "    }",
        "    if ($existing[$Mailbox] -contains $Rule.Name) {",
        '        Write-Output "[skip] ${Mailbox}: \'$($Rule.Name)\' already exists"',
        "        return",
        "    }",
        "    if ($preview) {",
        '        Write-Output "[preview] ${Mailbox}: would create \'$($Rule.Name)\'"',
        "        return",
        "    }",
        "    try {",
        "        $params = @{} + $Rule",
        "        # New-InboxRule can't create a rule disabled, so it is disabled right after.",
        "        $disable = $params.Enabled -eq $false",
        "        $params.Remove('Enabled')",
        "        foreach ($key in 'MoveToFolder', 'CopyToFolder') {",
        "            if ($params[$key] -and $sharedMailboxes -contains $Mailbox) {",
        "                $params[$key] = Find-Folder $Mailbox $params[$key]",
        "            }",
        "        }",
        "        # -ErrorAction Stop: without it a failed rule still printed [ok].",
        "        New-InboxRule -Mailbox $Mailbox @params -ErrorAction Stop | Out-Null",
        "        if ($disable) {",
        "            Disable-InboxRule -Mailbox $Mailbox -Identity $Rule.Name -Confirm:$false -ErrorAction Stop",
        "        }",
        "        $existing[$Mailbox] += $Rule.Name",
        '        Write-Output "[ok] ${Mailbox}: \'$($Rule.Name)\'"',
        "    } catch {",
        "        $script:failures++",
        '        Write-Output "[fail] ${Mailbox}: \'$($Rule.Name)\': $($_.Exception.Message)"',
        "    }",
        "}",
    ]
    tail = ["", 'Write-Output "`nDone. $failures rule(s) failed."',
            "if ($global:RulesRecoveryConnected -and $preview) {",
            "    # Kept open after a preview so the real run doesn't ask you to sign in again.",
            '    Write-Output "Still connected to Exchange Online for the real run. To disconnect now: '
            'Disconnect-ExchangeOnline -Confirm:`$false"',
            "} elseif ($global:RulesRecoveryConnected) {",
            "    Disconnect-ExchangeOnline -Confirm:$false",
            "    $global:RulesRecoveryConnected = $false",
            '    Write-Output "[ok] Disconnected from Exchange Online."',
            "}",
            # Single-quoted through ps_str, so a "$" in the text isn't read as a PowerShell variable.
            f"if (-not $preview) {{ Write-Host ''; Write-Host {ps_str(DONATE)} -ForegroundColor Yellow; "
            f"Write-Host {ps_str('  ' + DONATE_URL)} -ForegroundColor Yellow }}"]
    # Text mode already turns \n into \r\n on Windows; writing \r\n here doubled every line.
    path.write_text("\n".join(head + lines + tail) + "\n", encoding="utf-8-sig")
    return made, commented, dict(reasons), manual


def base_name(ost_path):
    """Mailbox name from the file name: 'user@x.com - 365.ost.recovered' -> 'user@x.com - 365'."""
    name = Path(ost_path).name
    while Path(name).suffix.lower() in (".ost", ".pst", ".recovered", ".bak", ".old", ".copy"):
        name = Path(name).stem
    return re.sub(r'[<>:"/\\|?*]', "_", name) or "rules"


def output_paths(out, ost_path, want):
    """Every path this run writes, so existing ones can be checked before the long scan."""
    base = base_name(ost_path)
    paths = {"rwz": out / f"{base}.rwz"}
    if "csv" in want:
        paths["csv"] = out / f"{base}.csv"
    if "json" in want:
        paths["json"] = out / f"{base}.json"
    if "ps1" in want:
        paths["ps1"] = out / f"{base}.ps1"
    if "raw" in want:
        paths["raw"] = out / f"{base} raw"
    return paths


def write_outputs(paths, ost_path, rules, stats, overwrite=False, interactive=False):
    out = paths["rwz"].parent
    section(f"Writing output to {out}")
    out.mkdir(parents=True, exist_ok=True)
    if "json" in paths:
        with open(paths["json"], "w", encoding="utf-8") as f:
            json.dump({"source": str(ost_path),
                       "extracted_utc": datetime.datetime.now(datetime.timezone.utc).isoformat(),
                       "stats": dict(stats), "rules": rules}, f, indent=2, ensure_ascii=False)
        say("ok", f"{paths['json'].name} ({len(rules)} items, full decoded rules)")
    if "csv" in paths:
        cols = ["folder", "nid", "message_class", "sequence", "name", "enabled", "state_flags", "provider",
                "condition_summary", "actions_summary", "warnings", "notes"]
        with open(paths["csv"], "w", encoding="utf-8-sig", newline="") as f:
            w = csv.DictWriter(f, cols, extrasaction="ignore")
            w.writeheader()
            for r in rules:
                w.writerow({**r, "state_flags": "|".join(r["state_flags"]), "warnings": " | ".join(r["warnings"]),
                            "notes": " | ".join(r["notes"])})
        say("ok", f"{paths['csv'].name} (one readable row per rule)")
    if "raw" in paths:
        raw_dir = paths["raw"]
        raw_dir.mkdir(exist_ok=True)
        for old in raw_dir.glob("*.json"):  # this tool's own dumps from an earlier run
            old.unlink()
        for r in rules:
            name = f"{safe(r['folder'])}__{r['nid']}__{safe(r['name'] or r['message_class'])}.json"
            with open(raw_dir / name, "w", encoding="utf-8") as f:
                json.dump({k: r[k] for k in ("folder", "nid", "message_class", "properties")}, f, indent=2,
                          ensure_ascii=False)
        say("ok", f"{raw_dir.name}\\ ({len(rules)} property dumps)")
    # Outlook keeps its whole rules set in PR_RW_RULES_STREAM, the same data an .rwz export holds.
    written = {}
    for r in rules:
        p = next((p for p in r["properties"] if p["id"] == "0x6802"), None)
        if not p or not p["size"]:
            continue
        blob = bytes.fromhex(p["raw"]["hex"])
        if blob in written:
            debug(f"{r['message_class']} in {r['folder']} holds the same rules as {written[blob]}")
            continue
        target = paths["rwz"]
        if written:  # a second, different rules set in the same file
            target = target.with_name(f"{target.stem} ({len(written) + 1}).rwz")
        target.write_bytes(blob)
        written[blob] = target
        say("ok", f"{target.name} ({human_size(len(blob))}, rules file for Outlook)")
    server_rules = sum(r["message_class"] in DECODED_CLASSES for r in rules)
    kept = None  # an existing script that was not replaced
    if not written:
        # Without an .rwz the script is the only way back, so write it even if it wasn't asked for.
        if "ps1" not in paths and server_rules:
            fallback = paths["rwz"].with_suffix(".ps1")
            replace = overwrite or not fallback.exists()
            if not replace and interactive:
                say("", "This mailbox's rules are restored with a PowerShell script, and one is already here:",
                    str(fallback))
                try:
                    replace = prompt("Overwrite it (y/n)", "y").lower().startswith("y")
                except EOFError:
                    pass
            if replace:
                paths["ps1"] = fallback
            else:
                kept = fallback
                say("skip", f"{fallback.name} already exists and was kept as it is.",
                    "Add --overwrite to replace it.")
    manual = []
    if "ps1" in paths:
        made, commented, reasons, manual = write_ps1(paths["ps1"], ost_path, rules)
        say("ok", f"{paths['ps1'].name} (PowerShell script that recreates {made} rules)")
        if not written:
            print("  No rules file (.rwz) was written because this OST doesn't contain one. Outlook classic\n"
                  "  saves it when rules are managed there, and it can only be copied out, not rebuilt.\n"
                  "  The script was written in its place. To recreate the rules by hand, add --csv for a checklist.")
        handled = commented - len(manual)
        if handled:
            debug(f"{handled} rules are left out of the script on purpose: "
                  + ", ".join(f"{n} x {why}" for why, n in reasons.items()))
    elif not written and not server_rules:
        say("warn", "Nothing to restore: this file has no Outlook rules file (.rwz) data and no server rules.")
    stats["rwz_files"] = len(written)
    next_steps(rules, list(written.values()), paths.get("ps1") or kept, manual)
    return [p.name + ("\\" if p.is_dir() else "") for k, p in paths.items() if p.exists() and (k != "rwz" or written)]


def shared_mailboxes(rules):
    """Shared mailbox name -> number of rules found for it."""
    shared = defaultdict(int)
    for r in rules:
        if r["message_class"] in DECODED_CLASSES and "Shared Data" in r["mailbox_parts"]:
            shared[r["mailbox_parts"][-1]] += 1
    return shared


def offer_script(rules, paths, args):
    """Ask about the PowerShell script once it is known to be needed: shared mailboxes were found."""
    shared = shared_mailboxes(rules)
    has_rwz = any(p["id"] == "0x6802" and p["size"] for r in rules for p in r["properties"])
    if "ps1" in paths or not shared or not has_rwz or args.batch or not sys.stdin.isatty():
        return  # without an .rwz the script is written anyway
    target = paths["rwz"].with_suffix(".ps1")
    section("Shared mailboxes")
    say("", "This file also holds rules for shared mailboxes:",
        *[f"{name} ({n} rules)" for name, n in shared.items()])
    print("The rules file for Outlook only covers your own mailbox. A PowerShell script can\n"
          "recreate the shared mailboxes' rules (it needs an Exchange admin sign-in when run).")
    try:
        if not prompt("Write that script (y/n)", "y").lower().startswith("y"):
            return
        if target.exists() and not args.overwrite and \
                not prompt(f"{target.name} already exists. Overwrite (y/n)", "n").lower().startswith("y"):
            return
    except EOFError:
        return
    paths["ps1"] = target


def next_steps(rules, rwz_files, ps1, manual):
    """Tell the person exactly what to do with what was written."""
    shared = shared_mailboxes(rules)
    if not (rwz_files or ps1 or shared):
        return
    section("What to do next")
    own = sum(r["message_class"] in DECODED_CLASSES for r in rules) - sum(shared.values())
    # One row per mailbox, so it is never a guess which file restores which mailbox.
    rows = [("Your own mailbox", own, "Rules file (.rwz) or PowerShell script (.ps1)" if rwz_files and ps1
             else "Rules file (.rwz) or PowerShell script (not written yet)" if rwz_files
             else "PowerShell script (.ps1)" if ps1 else "nothing written")] if own or rwz_files else []
    rows += [(name, n, "PowerShell script (.ps1)" if ps1 else "PowerShell script (not written yet)")
             for name, n in shared.items()]
    width = max(len(name) for name, _, _ in rows)
    out = [f"{'Mailbox'.ljust(width)}  Rules  Restore with"]
    out += [f"{name.ljust(width)}  {str(n).rjust(5)}  {how}" for name, n, how in rows] + [""]
    # Kept short on purpose: the script's own header and the README carry the detail.
    def head(title):  # same look as section()
        return ["-" * 60, paint(title, "96"), "-" * 60]
    if rwz_files:
        out += head("Your own mailbox: import the rules file in Outlook classic") + [
                "  File > Manage Rules & Alerts > Options > Import Rules, then choose:"]
        out += [f"    {p}" for p in rwz_files]
        if any("stop processing" in w for r in rules for w in r["warnings"]):
            out += ["  If Outlook asks about 'stop processing more rules', answer Yes."]
        if ps1 or not shared:  # with shared mailboxes and no script, the next section says it once
            out += ["  Or use the PowerShell script in place of importing: " +
                    ("answer y for it when the script asks." if ps1 and shared else "see below." if ps1
                     else "run this tool again with --ps1 to get it.")]
        out += [""]
    if shared and not ps1:
        out += head("Shared mailboxes: run this tool again with --ps1") + [
                "  That writes a PowerShell script that recreates their rules. It asks for each mailbox,",
                "  so it can restore your own too, in place of importing the rules file.",
                "  Without PowerShell: add the shared mailbox in Outlook (File > Add Account)",
                "  and recreate its rules by hand.",
                ""]
    if ps1:
        ps1 = Path(ps1)
        if rwz_files and shared:
            out += head("Shared mailboxes: run the script, it asks for each mailbox")
        elif rwz_files:
            out += head("No Outlook classic? Run the script instead, not both")
        else:
            out += head("Restore the rules: run the script in PowerShell"
                        + (" as an Exchange admin" if shared else ""))
        run = f"& '.\\{ps1.name}'"
        out += ["  In PowerShell:",
                f"    cd '{ps1.parent}'",
                f"    {run} -WhatIf".ljust(len(run) + 14) + "# preview, changes nothing",
                f"    {run}".ljust(len(run) + 14) + "# create the rules",
                "  It asks for each mailbox whether to restore its rules."]
        if rwz_files and shared:
            out += ["  Shared mailboxes need an Exchange admin sign-in.",
                    "  Answer n for your own mailbox if you import the rules file, or already have."]
        out += [""]
    if manual:
        out += head(f"{len(manual)} rule(s) the script can't create: recreate by hand in Outlook")
        out += [f"  - '{name}' in {mailbox}: {why}" for mailbox, name, why in manual[:10]]
        if len(manual) > 10:
            out += [f"  - and {len(manual) - 10} more, each marked SKIPPED in the script"]
        out += ["  Add --csv for a spreadsheet with each rule's full conditions and actions.", ""]
    print("\n".join(out).rstrip())


def build_parser():
    # The EXE and the script are run differently; show whichever this is.
    me = "Outlook-Rules-Recovery.exe" if getattr(sys, "frozen", False) else ".venv\\Scripts\\python outlook_rules_recovery.py"
    examples = (
        "Any value you don't pass is prompted for. Use --batch to never prompt.\n\n"
        "Examples:\n"
        "  Run interactively (prompts for the file and output folder):\n"
        f"    {me}\n\n"
        "  Extract rules from a backed-up OST or PST:\n"
        f"    {me} \"D:\\Backup\\user.ost\" C:\\Downloads\\Rules\n\n"
        "  Also save a CSV checklist and the full decoded rules:\n"
        f"    {me} \"D:\\Backup\\user.ost\" C:\\Downloads\\Rules --csv --json\n\n"
        "  Also write a PowerShell script that recreates the rules (shared mailboxes too):\n"
        f"    {me} \"D:\\Backup\\user.ost\" C:\\Downloads\\Rules --ps1\n\n"
        "  Troubleshooting: every output plus a line for every item and libpff error:\n"
        f"    {me} \"D:\\Backup\\user.ost\" C:\\Downloads\\Rules --debug\n\n"
        "Files are named after the OST or PST, so several mailboxes can share one output folder.\n"
        "By default only the .rwz file for Outlook's Import Rules is written.\n"
        "The file is opened read-only. If Outlook has it open, close Outlook or use a copy.\n"
    )
    p = argparse.ArgumentParser(description="Extract Outlook rules from an OST or PST file, offline.",
                                epilog=examples, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("--version", "-V", action="version", version="%(prog)s " + __version__)
    p.add_argument("ost", nargs="?", help="path to the .ost or .pst file (opened read-only)")
    p.add_argument("out", nargs="?", help="output directory (created if missing)")
    p.add_argument("--batch", action="store_true", help="never prompt; fail if the file path is missing")
    p.add_argument("--csv", action="store_true", help="also write rules.csv, one readable row per rule")
    p.add_argument("--json", action="store_true", help="also write rules.json, the full decoded rules for scripts")
    p.add_argument("--raw", action="store_true", help="also write a 'raw' folder, every property of every rule item")
    p.add_argument("--overwrite", action="store_true", help="replace existing output files without asking")
    p.add_argument("--ps1", action="store_true",
                   help="also write a PowerShell script that recreates the server rules with New-InboxRule")
    p.add_argument("--debug", action="store_true", help="troubleshooting: same as --csv --json --ps1 --raw -v")
    p.add_argument("-v", "--verbose", action="store_true", help="print every rule item found and every libpff error")
    return p


def prompt(label, default=None):
    suffix = f" [{default}]" if default else ""
    while True:
        value = input(f"{label}{suffix}: ").strip().strip('"').strip()  # pasted paths often come quoted
        if value:
            return value
        if default is not None:
            return default
        print("  A value is required.")


def resolve_settings(args):
    """Prompt for anything not given on the command line, unless --batch."""
    if not args.ost:
        if args.batch:
            say("fail", "Missing the OST or PST path in batch mode.")
            sys.exit(2)
        while True:
            args.ost = prompt("OST or PST file")
            if Path(args.ost).is_file():
                break
            print("  File not found.")
    if not args.out:
        # Downloads: always there, easy to find, and not synced to OneDrive the way Desktop often is.
        downloads = Path.home() / "Downloads"
        default = str(downloads / "Outlook-Rules-Recovery" if downloads.is_dir() else Path.cwd() / "output")
        args.out = default if args.batch else prompt("Output folder", default)


def main():
    global VERBOSE
    args = build_parser().parse_args()
    VERBOSE = args.verbose or args.debug
    print(f"Outlook-Rules-Recovery v{__version__} - Outlook rules extractor")
    try:
        resolve_settings(args)
    except (KeyboardInterrupt, EOFError):
        print("\nCancelled.")
        return 130
    if not Path(args.ost).is_file():
        say("fail", f"File not found: {args.ost}")
        return 2

    # Checked before the scan, which can take minutes on a large OST.
    want = {k for k in ("csv", "json", "ps1", "raw") if args.debug or getattr(args, k)}
    paths = output_paths(Path(args.out), args.ost, want)
    existing = [p for p in paths.values() if p.exists()]
    if existing and not args.overwrite:
        names = [p.name + ("\\" if p.is_dir() else "") for p in existing]
        if args.batch:
            say("fail", f"Output already exists in {args.out}: {', '.join(names)}",
                "Add --overwrite to replace it, or choose another output folder.")
            return 2
        say("warn", f"Output already exists in {args.out}:", *names)
        try:
            if not prompt("Overwrite (y/n)", "n").lower().startswith("y"):
                print("\nCancelled. Nothing was written.")
                return 130
        except (KeyboardInterrupt, EOFError):
            print("\nCancelled.")
            return 130

    t0 = time.monotonic()
    try:
        stats, ctx = defaultdict(int), Context()
        fh, pff = open_store(args.ost)
        try:
            found = scan(pff, ctx, stats)
            rules = decode_all(found, ctx, stats)
        finally:
            fh.close()
        offer_script(rules, paths, args)
        files = write_outputs(paths, args.ost, rules, stats, args.overwrite,
                              interactive=not args.batch and sys.stdin.isatty())
    except NotOutlookData:
        say("fail", f"{Path(args.ost).name} is not an Outlook data file.",
            "Give it the OST or PST file itself, not a file this tool wrote (.rwz, .ps1, .csv).")
        print("\nResult: extraction FAILED.")
        return 2
    except LockedFile:
        say("fail", "The file is locked, most likely by Outlook.",
            "Close Outlook, or copy the file somewhere else and run against the copy.")
        print("\nResult: extraction FAILED.")
        return 2
    except KeyboardInterrupt:
        _clear_progress()
        print("\nCancelled.")
        return 130
    except Exception as e:
        say("fail", f"Unexpected error: {e}")
        print("\nResult: extraction FAILED.")
        return 2

    problems = stats["decode_errors"] + stats["item_open_errors"]
    found_rules = sum(r["message_class"] in DECODED_CLASSES for r in rules)
    print(f"\nResult: {found_rules} rules found, "
          f"{'COMPLETED WITH ' + str(problems) + ' PROBLEM(S)' if problems else 'COMPLETE'} ({elapsed(t0)}).")
    print(f"Written to {args.out}: {', '.join(files)}" if files else "Nothing was written.")
    if files:
        print("\n" + paint(DONATE, "93") + "\n" + paint("  " + DONATE_URL, "93"))
    return 1 if problems else 0


if __name__ == "__main__":
    sys.exit(main())


