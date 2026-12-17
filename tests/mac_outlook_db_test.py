"""Tests for filtering large folders through Outlook's database, with a small
fixture database in Outlook's schema (no Outlook required)."""
import asyncio
import json
import sqlite3
from datetime import datetime

import pytest

from outlook_desktop_mcp import server_mac
from outlook_desktop_mcp.utils import outlook_db
from outlook_desktop_mcp.utils.applescript_helpers import DELIM, RECORD_DELIM
from outlook_desktop_mcp.utils.outlook_db import MessageFilter

FOLDER = 159


def ts(text):
    return int(datetime.fromisoformat(text).timestamp())


ROWS = [  # id, folder, received, read, flag, subject, sender, address, preview, hidden,
    #        attachment, mentions me, size, conversation
    (1, FOLDER, ts("2026-12-17 09:00"), 0, 1, "Faktura december", "Åsa Öberg", "asa@x.se", "Hej, här kommer", 0, 0, 0, 1000, 100),
    (2, FOLDER, ts("2026-12-16 09:00"), 1, 2, "Möte om ÖVERSIKT", "Bo", "bo@y.se", "agenda: budget", 0, 0, 1, 2000, 200),
    (3, FOLDER, ts("2026-11-01 09:00"), 0, 0, "Gammal faktura", "Bo", "BO@y.se", "", 0, 1, 0, 3000, None),
    (4, FOLDER, ts("2026-12-17 10:00"), 0, 0, "Dold faktura", "Bo", "bo@y.se", "", 1, 0, 0, 0, None),
    (5, 999, ts("2026-12-17 11:00"), 0, 0, "Faktura i okänd mapp", "Bo", "bo@y.se", "", 0, 0, 0, 0, None),
    (6, 160, ts("2026-12-15 09:00"), 1, 0, "Faktura december", "Jesper", "me@x.se", "", 0, 1, 0, 500, 100),
    (7, 149, ts("2026-12-17 12:00"), 1, 0, "Faktura raderad", "Bo", "bo@y.se", "", 0, 0, 0, 0, None),
    (8, 230, ts("2020-01-01 09:00"), 1, 0, "Faktura gamla kontot", "Bo", "bo@y.se", "", 0, 0, 0, 0, None),
]
FOLDERS = [  # id, name, parent, special type, account UID
    (139, None, -2, 99, (5 << 32) | 2), (159, "Inkorg", 139, 1, (5 << 32) | 2),
    (160, "Projekt", 159, 0, (5 << 32) | 2), (149, "Borttagna objekt", 139, 9, (5 << 32) | 2),
    (202, None, -2, 99, (14 << 32) | 4), (230, "Gammalt", 202, 0, (14 << 32) | 4),
]


@pytest.fixture
def db(tmp_path, monkeypatch):
    path = tmp_path / "Outlook.sqlite"
    con = sqlite3.connect(path)
    con.execute("""CREATE TABLE Mail (Record_RecordID INTEGER, Record_FolderID INTEGER,
        Message_TimeReceived DATETIME, Message_ReadFlag BOOLEAN, Record_FlagStatus INTEGER,
        Message_NormalizedSubject TEXT, Message_SenderList TEXT, Message_SenderAddressList TEXT,
        Message_Preview TEXT, Message_Hidden BOOLEAN, Message_HasAttachment BOOLEAN,
        Message_MentionedMe BOOLEAN, Message_Size INTEGER, Conversation_ConversationID INTEGER)""")
    con.executemany("INSERT INTO Mail VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)", ROWS)
    con.execute("""CREATE TABLE Folders (Record_RecordID INTEGER, Folder_Name TEXT,
        Folder_ParentID INTEGER, Folder_SpecialFolderType INTEGER, Record_AccountUID INTEGER)""")
    con.executemany("INSERT INTO Folders VALUES (?,?,?,?,?)", FOLDERS)
    con.execute("CREATE TABLE Categories (Record_RecordID INTEGER, Category_Name TEXT)")
    con.execute("INSERT INTO Categories VALUES (3, 'Ultraljud')")
    con.execute("CREATE TABLE Mail_Categories (Record_RecordID INTEGER, Record_FolderID INTEGER, Category_RecordID INTEGER)")
    con.execute("INSERT INTO Mail_Categories VALUES (1, 159, 3)")
    con.execute("CREATE TABLE AccountsMail (Record_RecordID INTEGER, Account_Name TEXT, Account_EmailAddress TEXT)")
    con.execute("INSERT INTO AccountsMail VALUES (4, 'Gamla kontot', 'old@x.se')")
    con.commit()
    con.close()
    monkeypatch.setenv("OUTLOOK_MCP_DB", str(path))
    return path


def ids(db, flt, total=4, limit=10):
    result = outlook_db.message_ids(db, FOLDER, total, flt, limit)
    return None if result is None else result.ids


def test_candidates_honour_the_override(db, monkeypatch):
    assert outlook_db.candidates() == [db]
    monkeypatch.setenv("OUTLOOK_MCP_DB", "off")
    assert outlook_db.candidates() == []


def test_candidates_list_every_profile_main_first(tmp_path, monkeypatch):
    for name in ("Arbete", "Main Profile", "Ö-profil"):
        (tmp_path / name / "Data").mkdir(parents=True)
        (tmp_path / name / "Data" / "Outlook.sqlite").touch()
    (tmp_path / "Tom").mkdir()  # no database
    monkeypatch.delenv("OUTLOOK_MCP_DB")
    monkeypatch.setattr(outlook_db, "PROFILES", tmp_path)
    assert [p.parent.parent.name for p in outlook_db.candidates()] == ["Main Profile", "Arbete", "Ö-profil"]


def test_result_names_the_folders_newest_message_as_anchor(db):
    result = outlook_db.message_ids(db, FOLDER, 4, MessageFilter(text="saknas"), 10)
    # Hidden message 4 is newer but not visible to AppleScript.
    assert result == outlook_db.Result([], 1, "2026-12-17T09:00:00", FOLDER, {})


def test_only_some_filters_need_the_database():
    assert not MessageFilter(text="x", unread_only=True, sender="y").needs_database()
    for flt in (MessageFilter(category="A"), MessageFilter(has_attachments=True),
                MessageFilter(mentions_me=True)):
        assert flt.needs_database()


# --- every folder, conversations, statistics ------------------------------------------

ALL = outlook_db.Scope(roots=(139,), all_mail_roots=True, exclude_trash=True)


@pytest.mark.parametrize("scope,expected", [
    (ALL, [1, 6, 3, 8]),  # subfolders and the unlisted account's root; no trash
    (outlook_db.Scope(roots=(139,), exclude_trash=True), [1, 6, 3]),  # one account
    (outlook_db.Scope(roots=(139,), all_mail_roots=True), [7, 1, 6, 3, 8]),  # with trash
])
def test_search_scopes(db, scope, expected):
    result = outlook_db.search(db, scope, MessageFilter(text="faktura"), 10)
    assert result.ids == expected
    assert result.folders[6] == 160 and result.anchor_id in expected


def test_thread_is_oldest_first_across_folders(db):
    result = outlook_db.thread(db, 1, outlook_db.Scope(all_mail_roots=True), 10)
    assert result.ids == [6, 1] and result.folders == {6: 160, 1: FOLDER}
    assert (result.anchor_id, result.anchor_folder) == (1, FOLDER)  # the message itself
    lone = outlook_db.thread(db, 3, outlook_db.Scope(all_mail_roots=True), 10)
    assert lone.ids == [3]  # no conversation ID
    assert outlook_db.thread(db, 12345, ALL, 10) is None


def test_sender_stats(db):
    stats = outlook_db.sender_stats(db, outlook_db.Scope(folder_id=FOLDER), MessageFilter(), 10)
    assert (stats.total, stats.size_bytes) == (3, 6000)
    bo, asa = stats.senders
    assert bo["sender"] == "bo@y.se" and bo["messages"] == 2  # case folded together
    assert (bo["unread"], bo["with_attachments"]) == (1, 1)
    assert bo["newest_entry_id"] == "2" and bo["newest"] == "2026-12-16T09:00:00"
    assert asa["sender_name"] == "Åsa Öberg"


def test_folder_paths(db):
    assert outlook_db.folder_paths(db, {160, 230, FOLDER}) == {
        160: (139, "Inkorg/Projekt", ""),
        230: (202, "Gammalt", "Gamla kontot"),  # a mail account's name from the database
        FOLDER: (139, "Inkorg", ""),
    }


@pytest.mark.parametrize("flt,expected", [
    (MessageFilter(), [1, 2, 3]),  # newest first; hidden and other folders left out
    (MessageFilter(text="faktura"), [1, 3]),
    (MessageFilter(text="översikt"), [2]),  # non-ASCII case folding
    (MessageFilter(text="budget"), []),
    (MessageFilter(text="budget", text_in_body=True), [2]),
    (MessageFilter(unread_only=True), [1, 3]),
    (MessageFilter(flag_states=(outlook_db.FLAGGED,)), [1]),
    (MessageFilter(flag_states=(outlook_db.FLAGGED, outlook_db.FLAG_COMPLETED)), [1, 2]),
    (MessageFilter(start=datetime(2026, 12, 1)), [1, 2]),
    (MessageFilter(end=datetime(2026, 12, 16, 23, 59, 59)), [2, 3]),
    (MessageFilter(sender="öberg"), [1]),
    (MessageFilter(sender="bo@y"), [2, 3]),
    (MessageFilter(category="ULTRALJUD"), [1]),
    (MessageFilter(category="Saknas"), []),
    (MessageFilter(has_attachments=True), [3]),
    (MessageFilter(mentions_me=True), [2]),
])
def test_filters(db, flt, expected):
    assert ids(db, flt) == expected


def test_limit(db):
    assert ids(db, MessageFilter(), limit=1) == [1]


def test_wrong_profile_or_schema_returns_none(db, tmp_path):
    # A count far from AppleScript's means another profile's database.
    assert ids(db, MessageFilter(), total=5000) is None
    broken = tmp_path / "broken.sqlite"
    sqlite3.connect(broken).execute("CREATE TABLE Other (x)").connection.close()
    assert outlook_db.message_ids(broken, FOLDER, 0, MessageFilter(), 10) is None


# --- the tools use the database for large folders only -----------------------------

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


def record(mid, received="2026-12-17T09:00:00"):
    return DELIM.join([str(mid), "S", "a@b.se", "A", received, "false", "0"]) + RECORD_DELIM


def test_large_folder_search_uses_the_database(db, fake, monkeypatch):
    monkeypatch.setattr(server_mac, "FILTER_FOLDER_LIMIT", 3)
    bridge = fake(f"{FOLDER}{DELIM}4", "OK", record(1) + record(3, "2026-11-01T09:00:00"))
    result = json.loads(run(server_mac.search_emails("faktura", account="Arbete")))
    probe, anchor, details = bridge.scripts
    assert "set folderRef to inbox of folderRefAcct" in probe and "count of messages of folderRef" in probe
    # The IDs are trusted only once Outlook confirms the anchor message.
    assert "set am to message id 1" in anchor
    assert f'(id of (folder of am)) is {FOLDER}' in anchor and 'is "2026-12-17T09:00:00"' in anchor
    assert "repeat with midRef in {1, 3}" in details and " whose " not in details
    assert [r["entry_id"] for r in result] == ["1", "3"]


def test_large_folder_with_no_match_returns_empty(db, fake, monkeypatch):
    monkeypatch.setattr(server_mac, "FILTER_FOLDER_LIMIT", 3)
    bridge = fake(f"{FOLDER}{DELIM}4", "OK")
    assert json.loads(run(server_mac.search_emails("saknas"))) == []
    assert len(bridge.scripts) == 2  # the probe and the anchor check


def test_read_email_subject_search_in_large_folder(db, fake, monkeypatch):
    monkeypatch.setattr(server_mac, "FILTER_FOLDER_LIMIT", 3)
    bridge = fake(f"{FOLDER}{DELIM}4", "OK", "")
    run(server_mac.read_email(subject_search="Möte"))
    assert "set m to message id 2" in bridge.scripts[2] and " whose " not in bridge.scripts[2]
    fake(f"{FOLDER}{DELIM}4", "OK")
    assert "No email found" in run(server_mac.read_email(subject_search="saknas"))


def test_another_profiles_database_is_not_trusted(db, fake, monkeypatch):
    # Same folder ID and a matching count, but Outlook does not have the
    # anchor message there: the IDs would name unrelated messages.
    monkeypatch.setattr(server_mac, "FILTER_FOLDER_LIMIT", 3)
    bridge = fake(f"{FOLDER}{DELIM}4", "MISMATCH", "")
    run(server_mac.search_emails("faktura"))
    assert len(bridge.scripts) == 3
    assert "repeat with midRef" not in bridge.scripts[2]
    assert "if filterTotal > 3 then error" in bridge.scripts[2]  # guarded AppleScript instead


def test_the_running_profiles_database_is_found_among_several(db, tmp_path, fake, monkeypatch):
    other = tmp_path / "other.sqlite"
    other.write_bytes(db.read_bytes())
    monkeypatch.setattr(outlook_db, "candidates", lambda: [other, db])
    monkeypatch.setattr(server_mac, "FILTER_FOLDER_LIMIT", 3)
    bridge = fake(f"{FOLDER}{DELIM}4", "MISMATCH", "OK", record(1))
    run(server_mac.search_emails("faktura"))
    assert [x.count("set am to message id") for x in bridge.scripts] == [0, 1, 1, 0]
    assert "repeat with midRef in {1, 3}" in bridge.scripts[3]


def test_small_folder_keeps_the_whose_filter(db, fake):
    bridge = fake(f"{FOLDER}{DELIM}4", record(1))
    run(server_mac.search_emails("faktura"))
    assert "every message of folderRef whose subject contains" in bridge.scripts[1]


def test_unusable_database_falls_back_to_the_guarded_whose(db, fake, monkeypatch):
    monkeypatch.setattr(server_mac, "FILTER_FOLDER_LIMIT", 3)
    bridge = fake(f"{FOLDER}{DELIM}50000", "")  # count disagrees: other profile
    run(server_mac.list_emails(unread_only=True))
    assert "if filterTotal > 3 then error" in bridge.scripts[1]


def test_unfiltered_listing_never_probes(db, fake):
    bridge = fake("")
    run(server_mac.list_emails(count=5))
    # (an empty inbox also tries the UI list, a second script)
    assert not any("((id of folderRef) as text)" in x for x in bridge.scripts)
    assert " whose " not in bridge.scripts[0]


def test_db_only_filter_uses_the_database_even_in_a_small_folder(db, fake):
    bridge = fake(f"{FOLDER}{DELIM}4", "OK", record(1))
    run(server_mac.list_emails(category="Ultraljud"))
    assert "repeat with midRef in {1}" in bridge.scripts[2]
    assert not any(" whose " in x for x in bridge.scripts)


def test_db_only_filter_without_database_says_why(fake, monkeypatch):
    monkeypatch.setenv("OUTLOOK_MCP_DB", "off")
    fake("")
    assert "Outlook's own database" in run(server_mac.search_emails("x", has_attachments=True))
    assert "Outlook's own database" in run(server_mac.search_all_folders("x"))


ACCOUNTS = "Arbete" + DELIM + "139" + RECORD_DELIM


def test_search_all_folders_labels_folder_and_account(db, fake):
    bridge = fake(ACCOUNTS, "OK", record(1) + record(6, "2026-12-15T09:00:00")
                  + record(3, "2026-11-01T09:00:00") + record(8, "2020-01-01T09:00:00"))
    result = json.loads(run(server_mac.search_all_folders("faktura", count=4)))
    assert [(r["entry_id"], r["folder"], r["account"]) for r in result] == [
        ("1", "Inkorg", "Arbete"), ("6", "Inkorg/Projekt", "Arbete"), ("3", "Inkorg", "Arbete"),
        ("8", "Gammalt", "Gamla kontot")]  # an account AppleScript does not list
    assert "repeat with midRef in {1, 6, 3, 8}" in bridge.scripts[2]


def test_search_all_folders_for_one_account(db, fake):
    bridge = fake(ACCOUNTS, "OK", "")
    run(server_mac.search_all_folders("faktura", account="Arbete", include_deleted=True))
    assert 'or (name of aRef) is "Arbete" then' in bridge.scripts[0]
    assert "repeat with midRef in {7, 1, 6, 3}" in bridge.scripts[2]  # no other account


def test_get_thread(db, fake):
    bridge = fake(ACCOUNTS, "OK", record(1) + record(6, "2026-12-15T09:00:00"))
    result = json.loads(run(server_mac.get_thread("1")))
    assert [r["entry_id"] for r in result] == ["6", "1"]  # oldest first
    assert "set am to message id 1" in bridge.scripts[1]


def test_mailbox_stats(db, fake):
    bridge = fake(f"{FOLDER}{DELIM}4", "OK")
    result = json.loads(run(server_mac.mailbox_stats()))
    assert result["messages"] == 3 and result["senders"][0]["sender"] == "bo@y.se"
    fake(ACCOUNTS, "OK")
    result = json.loads(run(server_mac.mailbox_stats(all_folders=True)))
    assert result["messages"] == 5  # 1, 2, 3, 6, 8: no trash, hidden or unknown folder
