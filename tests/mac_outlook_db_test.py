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


ROWS = [  # id, folder, received, read, flag, subject, sender, address, preview, hidden
    (1, FOLDER, ts("2026-12-17 09:00"), 0, 1, "Faktura december", "Åsa Öberg", "asa@x.se", "Hej, här kommer", 0),
    (2, FOLDER, ts("2026-12-16 09:00"), 1, 2, "Möte om ÖVERSIKT", "Bo", "bo@y.se", "agenda: budget", 0),
    (3, FOLDER, ts("2026-11-01 09:00"), 0, 0, "Gammal faktura", "Bo", "bo@y.se", "", 0),
    (4, FOLDER, ts("2026-12-17 10:00"), 0, 0, "Dold faktura", "Bo", "bo@y.se", "", 1),
    (5, 999, ts("2026-12-17 11:00"), 0, 0, "Faktura i annan mapp", "Bo", "bo@y.se", "", 0),
]


@pytest.fixture
def db(tmp_path, monkeypatch):
    path = tmp_path / "Outlook.sqlite"
    con = sqlite3.connect(path)
    con.execute("""CREATE TABLE Mail (Record_RecordID INTEGER, Record_FolderID INTEGER,
        Message_TimeReceived DATETIME, Message_ReadFlag BOOLEAN, Record_FlagStatus INTEGER,
        Message_NormalizedSubject TEXT, Message_SenderList TEXT, Message_SenderAddressList TEXT,
        Message_Preview TEXT, Message_Hidden BOOLEAN)""")
    con.executemany("INSERT INTO Mail VALUES (?,?,?,?,?,?,?,?,?,?)", ROWS)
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
    assert result == outlook_db.Result([], 1, "2026-12-17T09:00:00")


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
