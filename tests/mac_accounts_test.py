"""Tests for reading another account's mail on macOS: list_accounts and the
`account` argument of the reading tools (no Outlook required)."""
import asyncio
import json

import pytest

from outlook_desktop_mcp import server_mac
from outlook_desktop_mcp.utils.applescript_helpers import DELIM, RECORD_DELIM, folder_lines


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


# --- folder_lines with an account ------------------------------------------------

def test_without_account_lookup_is_unchanged():
    assert folder_lines("f", "inbox") == "set f to inbox"
    assert folder_lines("f", "Inkorg/POCUS") == 'set f to mail folder "POCUS" of inbox'


@pytest.mark.parametrize("folder,keyword", [("inbox", "inbox"), ("Inkorg", "inbox"),
                                            ("Skickat", "sent items"), ("junk", "junk mail")])
def test_builtin_names_use_the_accounts_own_folder(folder, keyword):
    script = folder_lines("folderRef", folder, "jesper@work.se")
    assert '(email address of acctCand) is "jesper@work.se" or (name of acctCand) is "jesper@work.se"' in script
    assert "repeat with acctItem in (exchange accounts & imap accounts & pop accounts)" in script
    assert f"set folderRef to {keyword} of folderRefAcct" in script
    assert 'error "Account not found: jesper@work.se.' in script


def test_custom_name_searches_the_accounts_tree_then_follows_the_path():
    script = folder_lines("folderRef", "Projekt/2026", "Arbete")
    assert "set folderQueue to {root folder of folderRefAcct}" in script
    assert 'if (name of fqRef) is "Projekt" then' in script
    assert script.index("set end of folderQueue to fqRef") > script.index('is "Projekt" then')
    assert script.rstrip().endswith('set folderRef to mail folder "2026" of folderRef')


def test_archive_is_looked_up_in_the_account_only():
    script = folder_lines("destRef", "Arkiv", "Arbete")
    assert "every mail folder of (root folder of destRefAcct) whose name is (archiveName as text)" in script
    assert "every mail folder whose name" not in script


def test_account_and_folder_are_escaped():
    script = folder_lines("folderRef", 'X" & y', 'a"b')
    assert '(email address of acctCand) is "a\\"b"' in script
    assert 'if (name of fqRef) is "X\\" & y" then' in script


# --- the reading tools pass the account on -----------------------------------------

REC = DELIM.join(["101", "S", "a@b.se", "A", "2026-12-15T10:00:00", "true", "0"]) + RECORD_DELIM


@pytest.mark.parametrize("call", [
    lambda: server_mac.list_emails(account="Arbete"),
    lambda: server_mac.search_emails("x", account="Arbete"),
    lambda: server_mac.list_flagged(account="Arbete"),
])
def test_message_queries_use_the_account(fake, call):
    bridge = fake(REC, "")
    run(call())
    assert "set folderRef to inbox of folderRefAcct" in bridge.scripts[0]


def test_list_emails_with_account_skips_the_ui_fallback(fake, monkeypatch):
    fake("")
    called = []

    async def ui(*args):
        called.append(1)
        return []
    monkeypatch.setattr(server_mac, "_ui_list_messages", ui)
    assert json.loads(run(server_mac.list_emails(account="Arbete"))) == []
    assert called == []  # the UI list is not limited to one account


def test_read_email_subject_search_uses_the_account(fake):
    bridge = fake("NOT_FOUND")
    run(server_mac.read_email(subject_search="Faktura", folder="Arkiv", account="Arbete"))
    assert "root folder of folderRefAcct" in bridge.scripts[0]


def test_list_folders_filters_accounts_and_never_falls_back(fake):
    bridge = fake(DELIM.join(["Arbete", "Inkorg", "5", "1"]) + RECORD_DELIM)
    result = json.loads(run(server_mac.list_folders(account="jesper@work.se")))
    script = bridge.scripts[0]
    assert 'if (email address of a) is "jesper@work.se" or (name of a) is "jesper@work.se" then' in script
    assert 'error "Account not found: jesper@work.se.' in script
    assert len(bridge.scripts) == 1 and result[0]["account"] == "Arbete"


def test_list_folders_without_account_keeps_on_my_computer(fake):
    bridge = fake("")
    run(server_mac.list_folders())
    assert "if true then" in bridge.scripts[0] and "set end of acctRefs to on my computer" in bridge.scripts[0]


def test_list_accounts(fake):
    fake(DELIM.join(["Arbete", "jesper@work.se", "exchange", "true"]) + RECORD_DELIM
         + DELIM.join(["Gmail", "missing value", "imap", "false"]) + RECORD_DELIM)
    result = json.loads(run(server_mac.list_accounts()))
    assert result == [
        {"name": "Arbete", "email": "jesper@work.se", "type": "exchange", "is_default": True},
        {"name": "Gmail", "email": "", "type": "imap", "is_default": False},
    ]


def test_instructions_explain_the_account_argument():
    text = server_mac.mcp.instructions
    assert "list_accounts" in text and "`account`" in text


# --- filters refuse very large folders ------------------------------------------

@pytest.mark.parametrize("call", [
    lambda: server_mac.list_emails(unread_only=True, account="Arbete"),
    lambda: server_mac.list_emails(start_date="2026-12-01"),
    lambda: server_mac.search_emails("x"),
    lambda: server_mac.list_flagged(),
    lambda: server_mac.read_email(subject_search="x"),
])
def test_filters_count_the_folder_before_any_whose(fake, call):
    # A whose clause on a 103 000-message Inbox hung Outlook for over ten
    # minutes and grew it past 40 GB: the size check must come first.
    bridge = fake("NOT_FOUND")
    run(call())
    script = bridge.scripts[0]
    guard = f"if filterTotal > {server_mac.FILTER_FOLDER_LIMIT} then error"
    assert guard in script
    assert script.index(guard) < script.index(" whose ")


def test_unfiltered_listing_has_no_size_limit(fake):
    # Without a filter, large folders are read by index, which stays fast.
    bridge = fake("")
    run(server_mac.list_emails(count=5, sender="a@b.se"))
    assert "filterTotal" not in bridge.scripts[0] and " whose " not in bridge.scripts[0]


def test_legacy_script_is_guarded_too():
    fast, legacy = server_mac._message_scripts("inbox", 5, ["is read is false"])
    for script in (fast, legacy):
        assert script.index("if filterTotal >") < script.index(" whose ")
    _, legacy_plain = server_mac._message_scripts("inbox", 5, [])
    assert "filterTotal" not in legacy_plain
