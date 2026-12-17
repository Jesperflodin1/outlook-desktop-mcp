"""Tests for the macOS organize tools: categories, flags, importance,
folders, email actions, contacts, notes and sync (no Outlook required)."""
import asyncio
import json

import pytest

from outlook_desktop_mcp import server_mac
from outlook_desktop_mcp.utils.applescript_helpers import DELIM, RECORD_DELIM, SECTION_DELIM


class FakeBridge:
    def __init__(self, outputs):
        self.outputs, self.scripts = list(outputs), []

    async def run(self, script, timeout=None):
        self.scripts.append(script)
        return self.outputs.pop(0) if len(self.outputs) > 1 else self.outputs[0]


@pytest.fixture
def fake(monkeypatch):
    def install(*outputs):
        bridge = FakeBridge(outputs or [""])
        monkeypatch.setattr(server_mac, "bridge", bridge)
        return bridge
    return install


def run(coro):
    return asyncio.run(coro)


INJECTION = '1\nend tell\ndo shell script "touch /tmp/pwned"'


@pytest.mark.parametrize("tool,kwargs", [
    ("set_categories", {"categories": "A"}), ("flag_email", {}),
    ("set_importance", {"importance": "high"}), ("delete_email", {}),
    ("mark_as_junk", {}), ("get_note", {}),
])
def test_new_tools_reject_injected_ids(fake, tool, kwargs):
    bridge = fake("x")
    assert "Invalid entry_id" in run(getattr(server_mac, tool)(entry_id=INJECTION, **kwargs))
    assert bridge.scripts == []


def test_bulk_rejects_any_bad_id(fake):
    bridge = fake("x")
    assert "Invalid entry_id" in run(server_mac.bulk_update_emails(["1", INJECTION], "mark_read"))
    assert bridge.scripts == []
    assert "At most 200" in run(server_mac.bulk_update_emails([str(i) for i in range(201)], "delete"))


# --- categories -----------------------------------------------------------

def test_list_categories_colors(fake):
    fake(DELIM.join(["12", "Ultraljud", "16962", "39321", "0"]) + RECORD_DELIM
         + DELIM.join(["", "Lab", "", "", ""]) + RECORD_DELIM)
    result = json.loads(run(server_mac.list_categories()))
    assert result == [{"id": "12", "name": "Ultraljud", "color": "#429900"},
                      {"id": "", "name": "Lab", "color": ""}]


@pytest.mark.parametrize("mode,snippet", [
    ("add", 'if finalNames does not contain (w as text) then set end of finalNames'),
    ("remove", 'if {"Ultraljud", "Lab"} does not contain (n as text) then set end of finalNames'),
    ("replace", 'set finalNames to {"Ultraljud", "Lab"}'),
])
def test_set_categories_modes(fake, mode, snippet):
    bridge = fake("Ultraljud" + DELIM + "Lab")
    result = json.loads(run(server_mac.set_categories("5", "Ultraljud; Lab", mode=mode,
                                                      item_type="event")))
    script = bridge.scripts[0]
    assert "set targetItem to calendar event id 5" in script and snippet in script
    assert "set cRec to contents of c" in script  # two-step record access
    assert 'error "Category not found: "' in script
    assert result["categories"] == ["Ultraljud", "Lab"]


def test_set_categories_validation(fake):
    fake("")
    assert "item_type" in run(server_mac.set_categories("5", "A", item_type="contact"))
    assert "at least one" in run(server_mac.set_categories("5", " ; ", mode="add"))
    assert "mode" in run(server_mac.set_categories("5", "A", mode="toggle"))
    run(server_mac.set_categories("5", "", mode="replace"))  # clearing is allowed


def test_create_category(fake):
    bridge = fake("77")
    result = json.loads(run(server_mac.create_category("POCUS", "#3A7BD5")))
    assert "color:{14906, 31611, 54741}" in bridge.scripts[0] and result["id"] == "77"
    fake("EXISTS")
    assert "already exists" in run(server_mac.create_category("POCUS"))
    assert "hex" in run(server_mac.create_category("X", "blue"))


# --- flags and importance ---------------------------------------------------

def test_flag_email_with_dates(fake):
    bridge = fake(DELIM.join(["S", "not completed", "2026-12-19T00:00:00"]))
    result = json.loads(run(server_mac.flag_email("8", due_date="2026-12-19",
                                                  reminder="2026-12-18 09:00")))
    script = bridge.scripts[0]
    assert "set todo flag of m to not completed" in script
    assert "set due date of m to flagDue" in script and "set reminder date time of m to flagReminder" in script
    assert "set day of flagReminder to 18" in script and "set time of flagReminder to 32400" in script
    assert result["flag"] == "not completed" and result["due_date"] == "2026-12-19T00:00:00"


@pytest.mark.parametrize("action,state", [("complete", "completed"), ("clear", "not flagged")])
def test_flag_email_complete_and_clear(fake, action, state):
    bridge = fake(DELIM.join(["S", state, ""]))
    run(server_mac.flag_email("8", action=action, due_date="2026-12-19"))
    assert f"set todo flag of m to {state}" in bridge.scripts[0]
    assert "due date of m to" not in bridge.scripts[0]  # dates only with "flag"


def test_list_flagged_uses_equality_not_is_not(fake):
    rec = DELIM.join(["101", "Svara", "a@b.se", "A", "2026-12-15T10:00:00", "true", "0"]) + RECORD_DELIM
    bridge = fake(rec, DELIM.join(["101", "not completed", "2026-12-19T00:00:00"]) + RECORD_DELIM)
    result = json.loads(run(server_mac.list_flagged()))
    # "is not completed" would also match unflagged mail
    assert "whose todo flag = not completed" in bridge.scripts[0]
    assert "set mid to contents of midRef" in bridge.scripts[1]
    assert result[0]["flag"] == "not completed" and result[0]["due_date"] == "2026-12-19T00:00:00"


def test_set_importance(fake):
    bridge = fake("S")
    run(server_mac.set_importance("3", "High"))
    assert "set priority of m to priority high" in bridge.scripts[0]
    assert "importance must" in run(server_mac.set_importance("3", "urgent"))


# --- folders ------------------------------------------------------------------

def test_create_folder_in_path_and_top(fake):
    bridge = fake("250")
    run(server_mac.create_folder("Kurser", parent="Inkorg/POCUS"))
    assert 'set parentRef to mail folder "POCUS" of inbox' in bridge.scripts[0]
    run(server_mac.create_folder("Projekt", parent="top"))
    assert "set parentRef to root folder of acct" in bridge.scripts[1]
    assert "must not" in run(server_mac.create_folder("a/b"))


@pytest.mark.parametrize("folder", ["inbox", "Inkorg", "Skickat", "archive", "Arkiv", "trash"])
def test_builtin_folders_protected(fake, folder):
    bridge = fake("x")
    assert "Built-in" in run(server_mac.delete_folder(folder))
    assert "Built-in" in run(server_mac.rename_folder(folder, "X"))
    assert bridge.scripts == []


def test_delete_folder_reports_messages(fake):
    fake("POCUS" + DELIM + "12")
    assert "12 message(s)" in run(server_mac.delete_folder("Inkorg/POCUS"))


# --- email actions --------------------------------------------------------------

def test_delete_and_junk(fake):
    bridge = fake("S")
    run(server_mac.delete_email("4"))
    run(server_mac.mark_as_junk("4"))
    delete, junk = bridge.scripts
    assert "delete m" in delete and "permanently delete" not in delete
    # Deleting what is already in Deleted Items would be permanent: refused
    # first, also inside subfolders of Deleted Items.
    assert delete.index("deleted items of (account of m)") < delete.index("delete m")
    assert "set walkRef to container of walkRef" in delete
    # Fail closed: the account's Deleted Items and root must be found, and
    # the walk must reach the root, or nothing is deleted.
    assert delete.index("if trashId is missing value or rootId is missing value then error") < delete.index("delete m")
    assert delete.index("if not reachedRoot then error") < delete.index("delete m")
    # `junk mail` alone is the default account's folder.
    assert "set junkRef to junk mail of (account of m)" in junk and "move m to junkRef" in junk


@pytest.mark.parametrize("folder", ["Saapuneet", "Inkorg/POCUS"])
def test_folder_tools_check_builtin_folders_by_id(fake, folder):
    # Built-in folders in a language FOLDER_MAP lacks are found by name.
    bridge = fake("X" + DELIM + "0")
    run(server_mac.rename_folder(folder, "Y"))
    run(server_mac.delete_folder(folder))
    for script, verb in zip(bridge.scripts, ("renamed", "deleted")):
        assert "set end of builtinIds to id of (inbox of guardAcct)" in script
        assert "set end of builtinIds to id of (root folder of guardAcct)" in script
        assert f'error "Built-in folders cannot be {verb}"' in script
        # Fail closed: no account (On My Computer) or no built-in IDs read.
        assert "if guardAcct is missing value then error" in script
        assert "if (count of builtinIds) is 0 then error" in script
    assert "deleted items of (account of f)" in bridge.scripts[1]
    assert "if trashId is missing value or rootId is missing value then error" in bridge.scripts[1]
    assert "if not reachedRoot then error" in bridge.scripts[1]


def test_bulk_delete_refuses_items_in_deleted_items(fake):
    bridge = fake(SECTION_DELIM)
    run(server_mac.bulk_update_emails(["1"], "delete"))
    script = bridge.scripts[0]
    # The guard's error lands in the per-email `on error`, so it is reported
    # as failed for that email only.
    assert script.index("deleted items of (account of m)") < script.index("delete m")
    assert script.index("on error errMsg") > script.index("delete m")


def test_bulk_update_reports_successes_and_failures(fake):
    bridge = fake("1" + DELIM + "3" + DELIM + SECTION_DELIM + "2" + DELIM + "not found" + RECORD_DELIM)
    result = json.loads(run(server_mac.bulk_update_emails(["1", "2", "3"], "add_category", "Lab")))
    script = bridge.scripts[0]
    assert "repeat with midRef in {1, 2, 3}" in script and "on error errMsg" in script
    assert "set category of m to catRefs" in script
    assert "set failed" not in script  # `failed` is an Outlook constant
    assert result == {"action": "add_category", "succeeded": ["1", "3"],
                      "failed": [{"entry_id": "2", "error": "not found"}]}


@pytest.mark.parametrize("action,value,snippet", [
    ("mark_read", "", "set is read of m to true"),
    ("move", "Arkiv", "move m to destRef"),
    ("flag", "2026-12-20", "set due date of m to flagDue"),
    ("clear_flag", "", "set todo flag of m to not flagged"),
    ("set_importance", "low", "set priority of m to priority low"),
    ("junk", "", "set junkRef to junk mail of (account of m)"),
])
def test_bulk_actions(fake, action, value, snippet):
    bridge = fake(SECTION_DELIM)
    run(server_mac.bulk_update_emails("1, 2", action, value))
    assert snippet in bridge.scripts[0]


def test_bulk_needs_values(fake):
    fake("")
    assert "needs value" in run(server_mac.bulk_update_emails(["1"], "move"))
    assert "needs value" in run(server_mac.bulk_update_emails(["1"], "add_category"))
    assert "action must be" in run(server_mac.bulk_update_emails(["1"], "archive"))


# --- read_email, contacts, notes, sync ------------------------------------------

def test_search_contacts(fake):
    rec = DELIM.join(["9", "Linda Sandberg", "Region Norrbotten", "Läkare",
                      "linda@x.se;l.s@y.se;", "070", "missing value"]) + RECORD_DELIM
    bridge = fake(rec)
    result = json.loads(run(server_mac.search_contacts("Linda")))
    assert result[0]["emails"] == ["linda@x.se", "l.s@y.se"]
    assert result[0]["business_phone"] == ""
    assert 'display name contains "Linda" or company contains "Linda"' in bridge.scripts[0]
    assert "set eRec to contents of e" in bridge.scripts[0]


def test_notes(fake):
    bridge = fake(DELIM.join(["1", "Gammal", "2014-11-09T12:53:10", "a\nb"]) + RECORD_DELIM
                  + DELIM.join(["2", "Ny", "2026-12-01T10:00:00", "x"]) + RECORD_DELIM)
    result = json.loads(run(server_mac.list_notes()))
    assert [r["entry_id"] for r in result] == ["2", "1"] and result[1]["preview"] == "a b"
    fake("33")
    bridge = server_mac.bridge
    run(server_mac.create_note("Lista", "rad 1\nrad 2"))
    assert 'content:"<div>rad 1<br>rad 2</div>"' in bridge.scripts[0]


def test_sync(fake):
    bridge = fake("3")
    assert "3 account" in run(server_mac.sync_mail())
    assert "(exchange accounts & imap accounts & pop accounts)" in bridge.scripts[0]
    assert "if true then" in bridge.scripts[0] and "sync aRef" in bridge.scripts[0]
    run(server_mac.sync_mail('a@b.se" & x'))
    assert '(email address of aRef) is "a@b.se\\" & x"' in bridge.scripts[1]
    assert 'error "Account not found: ' in bridge.scripts[1]


def test_list_flagged_skips_messages_gone_since_first_query(fake):
    rec = DELIM.join(["101", "S", "a@b.se", "A", "2026-12-15T10:00:00", "true", "0"]) + RECORD_DELIM
    bridge = fake(rec, "")
    result = json.loads(run(server_mac.list_flagged()))
    second = bridge.scripts[1]
    assert second.index("try\n            set m to message id mid") < second.index("todo flag of m")
    assert result[0]["flag"] == "" and result[0]["due_date"] is None


def test_instructions_name_the_organize_tools():
    # CLAUDE.md: a new capability category must be named in `instructions`.
    text = server_mac.mcp.instructions
    for word in ("Categories, flags and importance", "bulk_update_emails", "mark as junk",
                 "create, rename and delete mail", "- Contacts:", "- Notes:", "sync",
                 "search_all_folders", "get_thread", "mailbox_stats", "Tasks and reminders",
                 "recurring ones", "with attachments", "open in Outlook", "headers"):
        assert word in text
