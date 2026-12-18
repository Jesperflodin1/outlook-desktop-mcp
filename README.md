# outlook-desktop-mcp

[![PyPI](https://img.shields.io/pypi/v/outlook-desktop-mcp)](https://pypi.org/project/outlook-desktop-mcp/)
[![Python](https://img.shields.io/pypi/pyversions/outlook-desktop-mcp)](https://pypi.org/project/outlook-desktop-mcp/)
[![Platform](https://img.shields.io/badge/platform-Windows%20%7C%20macOS-blue)]()

**Turn your running Outlook Desktop into an MCP server.** No Microsoft Graph API, no Entra app registration, no OAuth tokens — just your local Outlook and the authentication you already have.

Any MCP client (Claude Code, Claude Desktop, etc.) can then send emails, manage your calendar, create tasks, handle attachments, and more — all through your existing Outlook session.

## Quick Start

**1. Install** (requires Python 3.12+):

```bash
pip install outlook-desktop-mcp
```

**2. Register with Claude Code:**

```bash
claude mcp add outlook-desktop -- outlook-desktop-mcp
```

**3. Open Outlook and start a Claude Code session.** That's it — tools are available immediately.

## How It Works — Platform Routing

When the server starts, it checks which operating system it is running on and takes one of two paths:

```
                        outlook-desktop-mcp starts
                                  |
                          sys.platform check
                         /                  \
                   "win32"                "darwin"
                      |                      |
              ┌───────┴────────┐    ┌────────┴────────┐
              │  server.py     │    │  server_mac.py   │
              │  COM Bridge    │    │  AppleScript     │
              │  (30 tools)    │    │  Bridge          │
              │                │    │  (65 tools)      │
              └───────┬────────┘    └────────┬─────────┘
                      |                      |
              OUTLOOK.EXE via         Microsoft Outlook
              COM / STA thread        via osascript
                      |                      |
              Exchange / M365         Exchange / M365
```

**Both paths use your locally running Outlook app and its existing authenticated session.** No cloud credentials, no Graph API tokens — the server inherits whatever account Outlook is signed into.

### Why two paths?

Windows Outlook (Classic) exposes a rich COM automation interface — the Outlook Object Model (`MSOUTL.OLB`). This has been the standard way to programmatically control Outlook on Windows for over 20 years. It provides deep access to mail rules, categories, MAPI properties, and the full folder hierarchy.

Mac Outlook does not support COM. Instead, it exposes an AppleScript dictionary that can be driven via the `osascript` command. The AppleScript interface covers the core operations — email, calendar, tasks — but does not expose rules, categories, or certain advanced MAPI features. This is a limitation of what Microsoft chose to include in Outlook for Mac's scripting dictionary, not a limitation of this project.

The server is structured as two parallel implementations with identical tool names and signatures, so MCP clients see the same interface regardless of platform. Tools that are not available on a given platform are simply not registered.

## Requirements

### Windows

- **Outlook Desktop (Classic)** — the `OUTLOOK.EXE` that comes with Microsoft 365 / Office. The new "modern" Outlook (`olk.exe`) does **not** support COM
- **Python 3.12+** (x64 or ARM64)
- **Outlook must be running** when the MCP server starts

Both x64 and ARM64 Windows are supported. On ARM64, all dependencies (`pywin32`, `mcp`, `pydantic-core`, `cryptography`, `cffi`, `rpds-py`) have prebuilt `win_arm64` wheels — see the [ARM64 install notes](#arm64-windows) below for the one extra `pip` flag you need.

#### Outlook "Programmatic Access" security prompts

When the MCP server first touches Outlook's COM API, Outlook may show a dialog: *"A program is trying to access email address information stored in Outlook"* (the Object Model Guard / Programmatic Access prompt). This is Outlook's protection against malicious automation.

You have three options:

1. **Click "Allow access for 10 minutes"** every time you start a session. Fine for casual use.
2. **Get the antivirus status to "Valid"** in *File > Options > Trust Center > Trust Center Settings > Programmatic Access*. When that line reads `Valid`, the "Never warn me about suspicious activity" radio becomes selectable and the prompts go away. On most personal machines with current Defender this works out of the box.
3. **Apply the registry policy** in [`docs/suppress-outlook-oom-prompts.reg`](docs/suppress-outlook-oom-prompts.reg). From an **elevated** PowerShell or Command Prompt (Win+X → *Terminal (Admin)*), run:

   ```powershell
   reg import "C:\path\to\outlook-desktop-mcp\docs\suppress-outlook-oom-prompts.reg"
   ```

   Then fully quit Outlook (check Task Manager for stray `OUTLOOK.EXE` processes) and reopen it. This writes `AdminSecurityMode=3` and approves all `PromptOOM*` categories under `HKLM\Software\Policies\Microsoft\Office\16.0\Outlook\Security`, which Outlook honors regardless of AV status. On Intune/MDM-managed corporate devices, `HKCU\Software\Policies\...\Outlook` is locked and the HKLM keys may be overwritten on next policy sync — if `reg import` fails or the prompts come back, ask IT to push the equivalent settings via Group Policy.

> **Windows 11 ARM64 note:** Defender does not register with Outlook's `IOfficeAntiVirus` interface on ARM64, so Trust Center shows *"Antivirus status: Invalid"* and the *"Never warn me about suspicious activity"* radio stays greyed out **even when Outlook is launched as Administrator**. Option 2 is unavailable on ARM64; the `reg import` from option 3 is the only durable suppression path.

### macOS

- **Microsoft Outlook for Mac** — version 16.x or later
- **Python 3.12+**
- **Outlook must be running** when the MCP server starts

#### Required macOS permissions

The first time a tool runs, macOS will show **two permission prompts** that you must approve:

1. **Privacy & Automation** — a system dialog asks: *"python3.12 wants to control Microsoft Outlook"*. Click **Allow** to let the server send AppleScript commands to Outlook.

2. **Accessibility** — to read your Exchange/M365 inbox, the server uses macOS UI scripting (System Events). This requires Accessibility access for `python3.12`:
   - Open **System Settings > Privacy & Security > Accessibility**
   - Find **python3.12** in the list (it appears after the first prompt)
   - Toggle it **on**

   Without Accessibility enabled, calendar, tasks, and local folder tools will work, but listing Exchange inbox messages will return empty results.

Both permissions are one-time setup — macOS remembers them for future sessions.

## Available Tools by Platform

### Email

| Tool | Windows | macOS | Description |
|------|:-------:|:-----:|-------------|
| `send_email` | yes | yes | Send an email with To/CC/BCC, plain text or HTML body; on macOS with attachments (then saved as a draft) |
| `save_draft` | — | yes | Save a new email in Drafts without sending, for review; with attachments |
| `send_draft` | — | yes | Send a message saved as a draft; never one with attachments, which the user sends from Outlook |
| `list_emails` | yes | yes | List recent emails from any folder; on macOS also filter by date range, sender, attachments, category or @-mention, in any account |
| `read_email` | yes | yes | Read full email content by entry ID or subject search |
| `search_emails` | yes | yes | Search subjects (Windows: and bodies); on macOS optionally bodies, date range, sender, attachments, category or @-mention |
| `save_reply_draft` | — | yes | Save a threaded reply or reply-all in the selected account's Drafts. Cannot send. |
| `reply_email` | yes | yes | Reply or reply-all, preserving the thread. On macOS `send=false` saves a draft with optional `account` and attachments. |
| `forward_email` | — | yes | Forward with attachments, and more can be added; `send=false` saves a draft |
| `get_email_links` | — | yes | Link targets (Safe Links unwrapped) with surrounding text, and the List-Unsubscribe headers; opens nothing |
| `get_email_headers` | — | yes | Sender authentication (SPF, DKIM, DMARC, verified against the receiving server), route, spam score and phishing warnings |
| `open_in_outlook` | — | yes | Open an email, draft, event, task, contact or note in its own Outlook window |
| `mark_as_read` | yes | yes | Mark a specific email as read |
| `mark_as_unread` | yes | yes | Mark a specific email as unread |
| `move_email` | yes | yes | Move an email to Archive, Trash, or any folder |
| `list_folders` | yes | yes | Browse the folder hierarchy with item counts |
| `delete_email` | — | yes | Move an email to Deleted Items |
| `mark_as_junk` | — | yes | Move an email to Junk Email |
| `bulk_update_emails` | — | yes | One action on up to 200 emails: read/unread, move, delete, junk, flag, categories, importance |
| `create_folder` | — | yes | Create a mail folder (in any folder, or at the top of the mailbox) |
| `rename_folder` | — | yes | Rename a mail folder (built-in folders are protected) |
| `delete_folder` | — | yes | Move a mail folder to Deleted Items (built-in folders are protected) |

On macOS, folder arguments accept the English keywords (`inbox`, `sent`,
`drafts`, `trash`, `junk`, `outbox`, `archive`), the Swedish, Norwegian,
Danish and German names of those folders (e.g. `Inkorg`), custom folder
names, and `Parent/Child` paths as `list_folders` reports them.

Attachments may be any regular file given by its absolute path, except
hidden ones (a name starting with `.`, folders macOS flags hidden such as
`/private`, and `~/Library`, `/Library` and `/System`) and files over 25 MB.
An email with attachments is always saved as a draft and is never sent by the
server, not even by `send_draft`: the user reviews it and sends it from
Outlook (`open_in_outlook` opens it).

### Whole mailbox (macOS)

These use Outlook's own database (see *Large folders* below).

| Tool | Windows | macOS | Description |
|------|:-------:|:-----:|-------------|
| `search_all_folders` | — | yes | Search every folder of every account at once; each result names its folder and account |
| `get_thread` | — | yes | Every email of a conversation, oldest first, from all folders including Sent Items |
| `mailbox_stats` | — | yes | The senders with the most email in a folder or the whole mailbox, with unread, attachment and size totals, for cleaning up |

### Calendar

| Tool | Windows | macOS | Description |
|------|:-------:|:-----:|-------------|
| `list_calendars` | — | yes | List calendars with IDs and event counts |
| `list_events` | yes | yes | List events within a date range; on macOS recurring meetings are expanded into occurrences |
| `get_event` | yes | yes | Read full event details by entry ID |
| `create_event` | yes | yes | Create a personal calendar appointment; on macOS also recurring (daily, weekly on chosen days, weekdays, monthly, yearly) |
| `create_meeting` | yes | yes | Create a meeting and send invitations (macOS: `send=false` saves without sending; recurring too) |
| `update_event` | yes | yes | Modify an existing event's subject, time, location, reminder, etc. |
| `delete_event` | yes | yes | Delete an appointment or cancel a meeting |
| `respond_to_meeting` | yes | yes | Accept, decline, or tentatively accept a meeting invite |
| `search_events` | yes | yes | Search calendar events by keyword within a date range |
| `get_free_busy` | — | yes | Free/busy slots for one or more people via Exchange |

### Tasks and Reminders

| Tool | Windows | macOS | Description |
|------|:-------:|:-----:|-------------|
| `list_tasks` | yes | yes | List pending or completed tasks, sorted by due date |
| `get_task` | yes | yes | Read full task details including body and completion status |
| `create_task` | yes | yes | Create a new task with subject, due date, importance; on macOS also start date and reminder |
| `update_task` | — | yes | Change a task's title, notes, dates, reminder or importance |
| `complete_task` | yes | yes | Mark a task as complete |
| `delete_task` | yes | yes | Remove a task |
| `list_reminders` | — | yes | Upcoming reminders of events (recurring included), tasks and flagged emails, soonest first |
| `set_reminder` | — | yes | Set or clear the reminder of a task, event or email |

### Attachments

| Tool | Windows | macOS | Description |
|------|:-------:|:-----:|-------------|
| `list_attachments` | yes | yes | List all attachments on an email or calendar event |
| `save_attachment` | yes | yes | Save an attachment to a local directory (safe file name, never overwrites) |

### Categories, Flags and Importance

| Tool | Windows | macOS | Description |
|------|:-------:|:-----:|-------------|
| `list_categories` | yes | yes | List categories (macOS: with #RRGGBB colors) |
| `set_category` / `set_categories` | yes | yes | Set categories; macOS `set_categories` adds, removes or replaces them on emails, events and tasks |
| `create_category` | — | yes | Create a category with an optional color |
| `flag_email` | — | yes | Flag for follow-up with due date, start date and reminder; complete or clear the flag |
| `list_flagged` | — | yes | Flagged emails with due dates |
| `set_importance` | — | yes | High, normal or low importance |

`read_email` on macOS also returns the email's categories, flag and due date.

### Contacts, Notes and Sync (macOS)

| Tool | Windows | macOS | Description |
|------|:-------:|:-----:|-------------|
| `search_contacts` | — | yes | Search saved contacts by name, company or email address |
| `get_contact` | — | yes | Every saved field of a contact: phones, emails, addresses, web pages, notes |
| `create_contact` / `update_contact` | — | yes | Save a new contact, or change one (birthdays cannot be set: Outlook for Mac stores dates set by AppleScript wrongly) |
| `list_notes` / `get_note` / `create_note` | — | yes | Outlook notes |
| `update_note` / `delete_note` | — | yes | Change a note's title or text, append to it, or delete it |
| `sync_mail` | — | yes | Ask Outlook to send and receive now |

### Accounts, Out of Office and Directory

| Tool | Windows | macOS | Description |
|------|:-------:|:-----:|-------------|
| `list_accounts` | yes | yes | List the configured accounts; pass one as `account` to read its mail |
| `get_out_of_office` | yes | yes | Check the Out of Office auto-reply settings |
| `set_out_of_office` | — | yes | Turn auto-replies on (optionally scheduled) or off |
| `resolve_names` | — | yes | Look up people in the Exchange directory (GAL) by name |

### Rules (Windows only)

Outlook for Mac's AppleScript dictionary has no mail rules, so these exist only on Windows.

| Tool | Windows | macOS | Description |
|------|:-------:|:-----:|-------------|
| `list_rules` | yes | — | List all mail rules with enabled/disabled status |
| `toggle_rule` | yes | — | Enable or disable a mail rule by name |

**Total: 30 tools on Windows, 65 tools on macOS.**

On macOS all dates and times are returned as local ISO 8601
(`2026-12-16T07:45:00`), and every `entry_id` must be a plain number:
anything else is rejected before it reaches AppleScript.

With several accounts, `inbox` and the other built-in folder names mean the
default account's folders. On macOS, pass `account` (an email address or
account name from `list_accounts`) to `list_emails`, `search_emails`,
`read_email`, `list_flagged` or `list_folders` to read another account.

### Reply drafts for a specific account (macOS)

Use `list_accounts` to select an email address or unique account name.
Read the original message in that account, then pass its ID to
`save_reply_draft`. For example, with a message from the work inbox:

```json
{"entry_id": "12345", "account": "work@example.org", "body": "Thanks for the update."}
```

The tool checks that the account owns the original message, sets the reply's
account and saves it in that account's Drafts. A successful response includes
`status: "draft_saved"`, the resolved `account` and the saved draft's
`entry_id`. If Outlook cannot confirm the save, check that account's Drafts
before retrying. It never falls back to another mailbox.

Use `list_emails` with the same `account` and `folder="drafts"` to find
saved replies. Unsent replies can lack a received date. In that case
`received_time` stays empty and the list uses `modified_time` when available.
Omit received-date filters when looking for such drafts.

For a bot that should only prepare replies, grant `save_reply_draft` instead
of `reply_email`. Existing clients may also use `reply_email` with
`send=false` and `account`. Supplying `account` with `send=true` (the default)
returns an error before contacting Outlook. Calls without `account` keep
their previous behavior.

## Architecture Details

### Windows: COM Bridge (`com_bridge.py`)

All Outlook COM operations run on a dedicated thread using the Single-Threaded Apartment (STA) model, as required by COM. The async MCP event loop dispatches tool calls to this thread via a queue and awaits results, keeping COM threading rules respected and the MCP protocol non-blocking.

```
MCP tool call (async)
  → bridge.call(func, args)
    → queued to STA thread
      → func(outlook, namespace, args) executes on COM thread
    → result returned via threading.Event
  → JSON response back to MCP client
```

Each tool's inner function receives the live `Outlook.Application` and `MAPI.Namespace` COM objects and works directly with the Outlook Object Model — `GetItemFromID`, `CreateItem`, `Items.Restrict` with DASL filters, and so on.

### macOS: AppleScript Bridge (`applescript_bridge.py`)

Each tool call builds an AppleScript string and executes it as a subprocess via `osascript`. There is no persistent connection — every call is stateless.

```
MCP tool call (async)
  → build AppleScript string
    → asyncio.create_subprocess_exec("osascript", "-e", script)
    → parse stdout text into structured data
  → JSON response back to MCP client
```

Each tool constructs a single AppleScript that fetches all needed data in one `osascript` call (no per-message subprocess loops). Results come back as delimited text, which the server parses into the same JSON structure the Windows server produces.

**Key differences from Windows:**

- Entry IDs on macOS are **numeric** (e.g. `42`), not hex strings. They identify items within their folder context.
- Folder references use AppleScript's **locale-independent keywords** (`inbox`, `sent items`, `drafts`, `deleted items`) rather than localized folder names.
- Search uses AppleScript's `whose` clause (e.g. `messages whose subject contains "query"`) instead of DASL filters, in folders up to 20 000 messages.
- User input is escaped for safe embedding in AppleScript strings to prevent script injection.

**Large folders.** A `whose` filter makes Outlook load every message of the folder: about 20 a second, all kept in memory. On an Inbox of 103 000 messages, it ran for over ten minutes and grew Outlook past 40 GB. Above 20 000 messages, filters and searches (`unread_only`, dates, `sender`, `search_emails`, `read_email`'s `subject_search`, `list_flagged`) therefore query Outlook's own database instead, as do, in any folder, the filters AppleScript cannot express (`has_attachments`, `category`, `mentions_me`) and `search_all_folders`, `get_thread`, `mailbox_stats` and the email part of `list_reminders`. That is `Outlook.sqlite` in the Outlook profile, opened read-only. It answers for the whole folder in under a second, and AppleScript then fetches only the matching messages. There, subjects are matched without their `RE:`/`SV:` prefix, and `search_body` matches only the start of the body (Outlook's preview). The first time, macOS may ask to allow access to data from other apps.

Each Outlook profile has its own database. The server uses one only after Outlook confirms an anchor message from it: the folder's newest message must have the same ID, folder and received time. So the database of a profile Outlook is not running is never trusted, even with a matching message count. The database schema is Outlook's own and can change. If no database can be confirmed or read, the server falls back to AppleScript and refuses filters on such folders rather than hang Outlook. Settings:

| Variable | Default | Meaning |
|----------|---------|---------|
| `OUTLOOK_MCP_FILTER_FOLDER_LIMIT` | `20000` | Folders above this many messages are filtered through the database |
| `OUTLOOK_MCP_DB` | every profile's database, checked against Outlook | Path to one `Outlook.sqlite` to use, or `off` to never use the database |
| `OUTLOOK_MCP_SCRIPT_TIMEOUT` | `120` | Seconds before an AppleScript call is given up |
| `OUTLOOK_MCP_MAX_ATTACHMENT_MB` | `25` | Largest file that may be attached |

## Install from Source

### Windows (x64)

```bash
git clone https://github.com/Aanerud/outlook-desktop-mcp.git
cd outlook-desktop-mcp
python -m venv .venv
.venv\Scripts\activate
pip install pywin32 "mcp[cli]" -e .
python .venv\Scripts\pywin32_postinstall.py -install
```

Register from source using the launcher script:

```bash
claude mcp add outlook-desktop -- powershell.exe -Command "& 'C:\path\to\outlook-desktop-mcp\outlook-desktop-mcp.cmd' mcp"
```

### Windows (ARM64)

The `[cli]` extra of `mcp` transitively pulls in `cryptography`, and pip's default resolver may pick a version that lacks a `win_arm64` wheel — which then fails to build because it requires a Rust toolchain plus OpenSSL. Install without the `cli` extra and force wheels-only resolution:

```powershell
git clone https://github.com/Aanerud/outlook-desktop-mcp.git
cd outlook-desktop-mcp
& "C:\Program Files\Python312-arm64\python.exe" -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install --only-binary=:all: pywin32 mcp
python -m pip install --no-deps -e .
python .venv\Scripts\pywin32_postinstall.py -install
```

The base `mcp` package is sufficient for running the stdio server — the `[cli]` extra is only needed for the `mcp` developer CLI tools (`mcp dev`, `mcp inspector`), which aren't used at runtime.

Register from source the same way as x64:

```bash
claude mcp add outlook-desktop -- powershell.exe -Command "& 'C:\path\to\outlook-desktop-mcp\outlook-desktop-mcp.cmd' mcp"
```

### macOS

```bash
git clone https://github.com/Aanerud/outlook-desktop-mcp.git
cd outlook-desktop-mcp
python3 -m venv .venv
source .venv/bin/activate
pip install "mcp[cli]" -e .
```

Register from source:

```bash
claude mcp add outlook-desktop -- /path/to/outlook-desktop-mcp/.venv/bin/python -m outlook_desktop_mcp
```

## Usage Examples

Once registered, just talk to Claude naturally:

- *"Show me my 10 most recent inbox emails"*
- *"Read the email from Taylor about MLADS"*
- *"Send an email to alice@example.com about the project update"*
- *"What's on my calendar this week?"*
- *"Create a meeting with bob@example.com tomorrow at 2pm for 30 minutes"*
- *"Save the attachment from that email to my Downloads folder"*
- *"Create a task to review the quarterly report, due Friday, high importance"*
- *"Mark that email as read and move it to archive"*

Windows-only examples:

- *"What categories do I have? Set this email to 'Follow-up'"*
- *"List my mail rules"*
- *"Am I set as Out of Office?"*

## Why Not Microsoft Graph?

| | Microsoft Graph | outlook-desktop-mcp |
|---|---|---|
| Entra app registration | Required | Not needed |
| Admin consent | Required for mail permissions | Not needed |
| OAuth token management | You handle refresh tokens | Not needed |
| Tenant configuration | Required | Not needed |
| Works offline / cached | No | Yes (reads from local cache) |
| Setup time | 30-60 minutes | 2 minutes |
| Auth requirement | **Your own OAuth flow** | **Outlook is open** |

## Project Structure

```
outlook-desktop-mcp/
  src/outlook_desktop_mcp/
    entrypoint.py            # Platform detection → routes to correct server
    server.py                # Windows MCP server (30 tools, COM automation)
    server_mac.py            # macOS MCP server (65 tools, AppleScript)
    com_bridge.py            # Async-to-COM threading bridge (Windows)
    applescript_bridge.py    # Async osascript execution (macOS)
    tools/
      _folder_constants.py   # Outlook enums and constants (Windows)
    utils/
      formatting.py          # Email/event/task data extraction (Windows)
      errors.py              # COM error formatting (Windows)
      applescript_helpers.py # AppleScript escaping, date formatting (macOS)
  tests/
    phase1_com_test.py       # Email COM validation
    phase3_mcp_test.py       # Email MCP test
    calendar_com_test.py     # Calendar COM validation
    calendar_mcp_test.py     # Calendar MCP test
    extras_com_test.py       # Tasks/attachments/categories/rules/OOF COM test
    extras_mcp_test.py       # Tasks/attachments/categories/rules/OOF MCP test
  outlook-desktop-mcp.cmd   # Windows launcher script
  pyproject.toml
```

## Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md) for the branching strategy and development setup.

## License

See [LICENSE](LICENSE) file.
