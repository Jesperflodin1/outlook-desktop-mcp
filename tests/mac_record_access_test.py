"""Static checks for macOS AppleScript record access (no Outlook required).

Outlook for Mac (16.x) cannot coerce a nested record property in one
expression: `address of sender of m` and `address of (email address of r)`
fail with "Can't make «class radd» of ... into type Unicode text". The
scripts swallow that error in a try block, so the field silently comes back
empty. Each record has to be read into a variable first.
"""
import pathlib
import re

from outlook_desktop_mcp.utils.applescript_helpers import resolve_folder_ref

SERVER_MAC = (
    pathlib.Path(__file__).resolve().parents[1]
    / "src" / "outlook_desktop_mcp" / "server_mac.py"
).read_text(encoding="utf-8")


def test_sender_is_not_read_in_one_expression():
    assert not re.search(r"(address|name) of sender of m\b", SERVER_MAC)


def test_recipients_and_attendees_are_not_read_in_one_expression():
    assert not re.search(r"address of \(email address of \w+\)", SERVER_MAC)
    assert not re.search(r"& address of (r|a) &", SERVER_MAC)


def test_localized_builtin_folder_names_use_keywords():
    assert resolve_folder_ref("Inkorg") == "inbox"
    assert resolve_folder_ref("Skickade objekt") == "sent items"
    assert resolve_folder_ref("Posteingang") == "inbox"
    assert resolve_folder_ref("Projekt X") == 'mail folder "Projekt X"'


def test_record_lists_are_stored_before_looping():
    # `repeat with c in (category of m)` yields references Outlook cannot
    # resolve ("Can't make item 1 of ... into type specifier"): the list must
    # be put in a variable first. Seen with categories and contact emails.
    assert not re.search(r"repeat with \w+ in \((category|email addresses) of ", SERVER_MAC)
