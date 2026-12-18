[![GitHub Downloads - All Releases](https://img.shields.io/github/downloads/asheroto/Outlook-Rules-Recovery/total?label=release%20downloads)](https://github.com/asheroto/Outlook-Rules-Recovery/releases)
[![Release](https://img.shields.io/github/v/release/asheroto/Outlook-Rules-Recovery)](https://github.com/asheroto/Outlook-Rules-Recovery/releases)
[![GitHub Release Date - Published_At](https://img.shields.io/github/release-date/asheroto/Outlook-Rules-Recovery)](https://github.com/asheroto/Outlook-Rules-Recovery/releases)

[![GitHub Sponsor](https://img.shields.io/github/sponsors/asheroto?label=Sponsor&logo=GitHub)](https://github.com/sponsors/asheroto?frequency=one-time&sponsor=asheroto)
<a href="https://ko-fi.com/asheroto"><img src="https://ko-fi.com/img/githubbutton_sm.svg" alt="Ko-Fi Button" height="20px"></a>
<a href="https://www.buymeacoffee.com/asheroto"><img src="https://cdn.buymeacoffee.com/buttons/v2/default-yellow.png" alt="Buy Me a Coffee" height="40px"></a>

# Outlook-Rules-Recovery

Recover Outlook inbox rules from an OST or PST file, offline. Point it at a
backed-up OST or PST and it writes an `.rwz` file you can import straight back
into Outlook, a PowerShell script that recreates the rules in Exchange Online,
or both, plus an optional CSV checklist and JSON of every decoded rule.

![Outlook-Rules-Recovery recovering 6 rules from an OST, with the steps to restore them](images/sample-output.png)

## Why

Outlook rules can get corrupted. When that happens, Outlook may show this:

> The rules on this computer do not match the rules on Microsoft Exchange. Only
> one set of rules can be kept. You will usually want to keep the rules on the
> server. Which rules do you want to keep?
>
> **Client** | **Server** | **Cancel**

![Outlook Rules Wizard asking whether to keep the client or server rules](images/rules-wizard.png)

Whichever you pick, the other set is discarded. If the prompt keeps coming
back, the usual advice is to run `outlook.exe /cleanrules`, which does exactly
what it says: every rule is deleted, in Outlook and on the server. If you never
exported your rules to an `.rwz` first, there is no undo and nothing left to
export.

Putting an old copy of the OST back doesn't help either. Offline, Outlook won't
let you open the rules to export them. Online, it syncs with the server, sees
the rules are gone there, and removes them from the OST as well.

Rules also get lost in other ways:

- **Migrations.** Moving a mailbox to Microsoft 365, to another tenant, or to a
  new mailbox often leaves the rules behind.
- **A new or rebuilt Outlook profile, a new PC, or a Windows reinstall**, with
  rules that only ran in Outlook ("client-only" rules).
- **A mailbox that was deleted or recreated**, for example when someone left,
  and now a successor or a shared mailbox needs the same rules.
- **Rules deleted by mistake**, by the user or by an admin running
  `Remove-InboxRule`.

If an OST or PST from before the rules were lost is still around (a backup, an old
profile, a copy from another PC), the rules are usually still in it, but
getting them out is the hard part.

- **Outlook's own Export Rules** only works on a profile that is still connected
  to the mailbox the rules came from.
- **MFCMAPI** can reach the hidden rule messages, but it needs a working MAPI
  profile, and you dig through binary properties by hand, one rule at a time.
- **Commercial OST converters** export mail, not rules.

Outlook-Rules-Recovery reads the OST or PST file directly with [libpff](https://github.com/libyal/libpff).
Outlook doesn't need to be installed or connected. The file is opened
read-only, and only the hidden rule items are read: mail is skipped unread.

### Finding an older OST or PST

The file only needs to date from before the rules were lost. Places one often
turns up:

- **A system image or disk backup.** Mount the image (Windows Backup's
  `.vhdx` files attach in Disk Management under Action > Attach VHD; Veeam,
  Macrium and similar tools have their own mount option) and look in
  `Users\<name>\AppData\Local\Microsoft\Outlook`.
- **An old PC or drive**, or a profile folder kept after a reinstall.
- **A PST that was an account's own data file**, such as a POP account's,
  which keeps that account's rules. A PST made with Outlook's Import/Export
  holds mail only, not rules.

Copy the file anywhere and point Outlook-Rules-Recovery at the copy.

## Usage

### Windows

Download `Outlook-Rules-Recovery.exe` from [Releases](https://github.com/asheroto/Outlook-Rules-Recovery/releases)
and run it. It's a single portable file with Python and libpff bundled inside.

### Python

Run the script with Python 3 and the libpff bindings:

```powershell
python -m venv .venv
.\.venv\Scripts\python -m pip install -r requirements.txt
.\.venv\Scripts\python outlook_rules_recovery.py
```

### Running it

Run it with no arguments and it prompts for the OST or PST file and the output
folder. If it finds shared mailboxes, it names
them and offers to write the PowerShell script, which recreates the rules of
every mailbox in the OST, yours included:

```powershell
.\Outlook-Rules-Recovery.exe
```

Or pass everything, and add `--batch` to never prompt:

```powershell
.\Outlook-Rules-Recovery.exe "D:\Backup\user@contoso.com - 365.ost" C:\Downloads\Rules --batch
```

If Outlook has the file open, it is locked. Close Outlook, or copy the file
somewhere else and point Outlook-Rules-Recovery at the copy.

A large file takes a while (about a minute and a half for 5 GB). A live status
line shows the folder being scanned.

### What you get

Files go straight into the output folder and are named after the OST or PST, so
several mailboxes can share one folder:

| File | Written | Use |
|------|---------|-----|
| `<mailbox>.rwz` | always | Import into Outlook (see below) |
| `<mailbox>.csv` | `--csv` | One readable row per rule: conditions, actions, warnings. A checklist after importing. |
| `<mailbox>.json` | `--json` | Every rule fully decoded, for your own scripts |
| `<mailbox>.ps1` | `--ps1` | PowerShell script that recreates the rules with `New-InboxRule`, for every mailbox in the OST |
| `<mailbox> raw\` | `--raw` | Every property of every rule item, for troubleshooting |

If any of those already exist, Outlook-Rules-Recovery asks before replacing them, before it
starts scanning. With `--batch` it stops instead; add `--overwrite` to replace.

### Rules file or script?

There are two ways to put rules back, and the tool tells you which one applies:

| | Outlook rules file (`.rwz`) | PowerShell script (`.ps1`) |
|---|---|---|
| Restores through | Outlook classic, Import Rules | Exchange Online, `New-InboxRule` |
| Use it for | Your own mailbox | Any mailbox: your own, or a shared one |
| Includes rules that only run in Outlook | Yes | No |
| Needs | Outlook classic | A sign-in to Exchange Online |

Use the rules file when there is one: it is the complete set. A mailbox whose
rules were never managed in Outlook classic has only server rules and no rules
file, so the script is written automatically and is the way to restore them.
New Outlook and Outlook on the web can't import a rules file, so use the script
there too (`--ps1`). Use one method per mailbox, not both.

The console lists each mailbox folder with its rule count and any problems,
grouped, then ends with **What to do next**: the exact import steps and
commands for the files it wrote, as in the screenshot at the top. Add `-v` to
see every rule with its conditions and actions.

### Importing the .rwz

In Outlook: **File > Manage Rules & Alerts > Options > Import Rules**, then
pick the `.rwz`.

- Rules that move mail to a folder point at the old mailbox's folders. Outlook
  may mark some as in error; open each one and pick the folder again.
- A rule that only Outlook can run (for example "through the specified
  account") and also has **stop processing more rules** makes Outlook ask
  whether to block later server rules. Answer **Yes** to keep the original
  behavior. Outlook-Rules-Recovery names these rules in its warnings beforehand.

### Running the script

`<mailbox>.ps1` works for any mailbox in the OST, your own or shared. It has
one `New-InboxRule` per rule, grouped by mailbox:

```powershell
& '.\user@contoso.com - 365.ps1' -WhatIf   # preview, changes nothing
& '.\user@contoso.com - 365.ps1'           # create the rules
```

- It asks for each mailbox whether to restore its rules. Answer n for a mailbox
  you restore another way, such as your own after importing the `.rwz`. Pass
  `-Mailbox 'name'` to pick mailboxes without being asked.
- It installs the ExchangeOnlineManagement module if missing and signs you in.
  Your own mailbox only needs your own sign-in; shared mailboxes need an
  Exchange admin, because Full Access alone does not allow `New-InboxRule` on
  another mailbox.
- Rules whose name already exists are skipped, so it is safe to rerun, also
  after importing the `.rwz`.
- Outlook caches a shared mailbox's folders without their parents, so for
  shared mailboxes the script finds each target folder by name in the live
  mailbox. A rule fails with a clear message if the folder no longer exists or
  the name matches more than one folder.
- Shared mailboxes are named as they appeared in Outlook. If a name isn't
  unique, replace it with the mailbox's address at the top of the script.
- Rules `New-InboxRule` can't express are written commented out with the
  reason, for example the Junk Email rule, automatic replies, client-only rules
  (those are in the `.rwz`), and conditions such as two separate subject
  conditions that must both match.

### Shared mailboxes

A shared mailbox's rules live in that mailbox on Exchange. Outlook in cached
mode downloads the shared mailboxes you have open into your OST, rules
included, so Outlook-Rules-Recovery finds and decodes them too. They are not part of the
`.rwz`, which only covers your own mailbox, and Outlook-Rules-Recovery lists them at the end
of its output. To recreate them, use one of:

- **PowerShell.** Run the script (`--ps1`) as described above.
- **Outlook classic.** Rules & Alerts only manages mailboxes that are added as
  their own account. With Full Access, add the shared mailbox through
  File > Add Account; it then appears under *Apply changes to this folder*, and
  you recreate the rules there with the CSV as a checklist.
- **Outlook on the web.** Open the shared mailbox (your profile picture > Open
  another mailbox), then Settings > Mail > Rules.

### Options

| Flag | Description |
|------|-------------|
| `ost` | OST or PST file. Prompted for if omitted. |
| `out` | Output folder, created if missing. Prompted for if omitted; defaults to `Downloads\Outlook-Rules-Recovery`. |
| `--csv` | Also write `<mailbox>.csv` |
| `--json` | Also write `<mailbox>.json` |
| `--ps1` | Also write `<mailbox>.ps1` |
| `--raw` | Also write the `<mailbox> raw\` folder |
| `--debug` | Same as `--csv --json --ps1 --raw -v` |
| `--overwrite` | Replace existing output without asking |
| `--batch` | Never prompt; fail if the file path is missing or output exists |
| `-v`, `--verbose` | List every rule, and every item libpff could not open |
| `--version`, `-V` | Print version and exit |

Exit codes: `0` success, `1` finished but some items could not be opened or
decoded, `2` failed, `130` cancelled.

## How it works

An OST or PST is a database of folders and messages. Outlook doesn't keep rules
in a settings file: each rule is a hidden message in the mailbox's Inbox, one
you never see in the message list, with the rule's conditions and actions
stored on it as binary data.

Outlook-Rules-Recovery works in three steps:

1. **Open the file.** [libpff](https://github.com/libyal/libpff), an
   open-source library for the OST/PST format, reads the file read-only without
   Outlook.
2. **Find the hidden rule messages.** It walks every folder and opens only the
   hidden items whose type marks them as rules. Normal mail is never opened.
3. **Decode them.** The binary conditions and actions are parsed into readable
   rules, and the folder IDs inside them are matched to folder paths.

Hidden messages are told apart by their message class, and two kinds matter:

- `IPM.Rule.Version2.Message` and `IPM.ExtendedRule.Message` hold the server
  rules, one message per rule. Their conditions and actions are decoded per
  Microsoft's
  [MS-OXORULE](https://learn.microsoft.com/en-us/openspecs/exchange_server_protocols/ms-oxorule/)
  and [MS-OXCDATA](https://learn.microsoft.com/en-us/openspecs/exchange_server_protocols/ms-oxcdata/)
  specifications. The PowerShell script, CSV and JSON come from these.
- `IPM.RuleOrganizer` holds Outlook's complete rules set, client-only rules
  included, in the same format as an `.rwz` export. That is what the `.rwz`
  file contains, byte for byte.

Anything that can't be decoded is kept as hex and Base64 in the JSON and raw
output, and flagged.

<details>
<summary>How the decoding works, byte by byte</summary>

Each rule message carries a few simple properties (name, enabled, order) and
two binary blobs: one for the conditions, one for the actions. Decoding is
reading those bytes in order, following Microsoft's published layout.

**Conditions are a tree.** The first byte says what kind of node comes next,
which tells the decoder what to read after it:

| Byte | Meaning | What follows |
|------|---------|--------------|
| `00` | AND | a count, then that many nodes |
| `01` | OR | a count, then that many nodes |
| `02` | NOT | one node |
| `03` | text match | how to match, which field, the text |
| `04` | compare | operator, which field, the value |

A rule like "from billing@contoso.com and subject contains Invoice" is stored
roughly as:

```
00            AND
02 00 00 00   2 parts follow
04 ...        compare: sender = billing@contoso.com
03 ...        text match: subject contains "Invoice"
```

The decoder reads a node, and when the node contains other nodes it reads each
of those the same way, so nesting works to any depth. Fields are numeric tags
(`0x0037` is the subject, for example) that are translated to names.

**Actions are a list.** A count, then for each action its length, a type byte
(move, copy, forward, delete, reply and so on) and data that depends on the
type. For a move, the data is the ID of the target folder.

**Folder IDs become paths.** The blob only holds a folder's ID. While scanning,
the tool records every folder's ID and path, so it can look the ID up and show
`Inbox/Vendors/Invoices`. Default folders such as Deleted Items use a different
ID on the server than in the OST, and those are matched by their known server
IDs.

**Every decode is checked.** If the bytes run out early or some are left over,
the layout guess was wrong. Older rules use 2-byte counts and newer ones 4-byte,
so the decoder tries the other variant. If neither fits, the rule is flagged and
its raw bytes are kept.

The `.rwz` needs none of this: it is a single blob Outlook already saved in its
export format, so it is copied out untouched.

</details>

## Build

`build.ps1` creates `.venv\` if needed, installs libpff-python and PyInstaller
into it, runs the self-check, builds one self-contained EXE, and smoke-tests it:

```powershell
.\build.ps1                       # uses icon.ico if present
.\build.ps1 -Icon path\to\my.ico  # embed a specific icon
```

Output: `dist\Outlook-Rules-Recovery.exe`.

The self-check runs on its own too, with synthetic data:

```powershell
.\.venv\Scripts\python test_outlook_rules_recovery.py
```

To retake the screenshot at the top, run the demo in a console. It prints a
real run with made-up rules, reads no mailbox, and writes only to a temp folder:

```powershell
.\.venv\Scripts\python screenshot_demo.py
```

To bump the version, edit `__version__` in `outlook_rules_recovery.py` and nothing else.
`build.ps1` generates the Windows version resource from it, so `-V` and the
`.exe` file properties always agree.
