"""Tests for attachments, open_in_outlook and get_email_headers on macOS
(no Outlook required)."""
import asyncio
import json
import os

import pytest

from outlook_desktop_mcp import server_mac
from outlook_desktop_mcp.utils import mail_headers
from outlook_desktop_mcp.utils.applescript_helpers import DELIM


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


@pytest.fixture
def files(tmp_path):
    (tmp_path / "rapport.pdf").write_bytes(b"%PDF")
    (tmp_path / ".hemlig").mkdir()
    (tmp_path / ".hemlig" / "id_rsa").write_text("key")
    (tmp_path / "länk.pdf").symlink_to(tmp_path / ".hemlig" / "id_rsa")
    return tmp_path


# --- which files may be attached ---------------------------------------------------

def test_regular_files_are_resolved(files):
    assert server_mac._attachment_files([str(files / "rapport.pdf")]) == [str((files / "rapport.pdf").resolve())]
    assert server_mac._attachment_files(None) == []


@pytest.mark.parametrize("name,error", [
    (".hemlig/id_rsa", "Hidden"),
    ("länk.pdf", "Hidden"),  # a symlink into a hidden folder
    ("saknas.pdf", "not found"),
    ("", "Not a regular file"),  # the folder itself
])
def test_refused_files(files, name, error):
    with pytest.raises(ValueError, match=error):
        server_mac._attachment_files([str(files / name) if name else str(files)])


def test_relative_paths_and_big_files_are_refused(files, monkeypatch):
    with pytest.raises(ValueError, match="absolute"):
        server_mac._attachment_files(["rapport.pdf"])
    monkeypatch.setattr(server_mac, "MAX_ATTACHMENT_MB", 0)
    with pytest.raises(ValueError, match="over 0 MB"):
        server_mac._attachment_files([str(files / "rapport.pdf")])


def test_too_many_attachments(files):
    with pytest.raises(ValueError, match="At most"):
        server_mac._attachment_files([str(files / "rapport.pdf")] * 21)


# --- emails with attachments are drafts ------------------------------------------------

def test_send_email_with_attachment_saves_a_draft(files, fake):
    bridge = fake("88")
    result = json.loads(run(server_mac.send_email("a@b.se", "S", "B", attachments=[str(files / "rapport.pdf")])))
    script = bridge.scripts[0]
    assert script.startswith('set attachFile1 to POSIX file "')
    assert "make new attachment at newMsg with properties {file:attachFile1}" in script
    assert "send newMsg" not in script
    assert result["status"] == "draft_saved" and result["attachments"] == ["rapport.pdf"]
    assert "send_draft" in result["note"]


def test_send_email_without_attachment_still_sends(fake):
    bridge = fake("sent")
    assert "Email sent" in run(server_mac.send_email("a@b.se", "S", "B"))
    assert "send newMsg" in bridge.scripts[0]


@pytest.mark.parametrize("call,var", [
    (lambda f: server_mac.reply_email("5", "Hej", send=True, attachments=[f]), "replyMsg"),
    (lambda f: server_mac.forward_email("5", "a@b.se", send=True, attachments=[f]), "fwdMsg"),
])
def test_reply_and_forward_with_attachment_become_drafts(files, fake, call, var):
    bridge = fake("S" + DELIM + "77")
    result = json.loads(run(call(str(files / "rapport.pdf"))))
    script = bridge.scripts[0]
    assert f"make new attachment at {var} with properties {{file:attachFile1}}" in script
    assert f"send {var}" not in script and f"move {var} to drafts" in script
    assert script.index("make new attachment") < script.index(f"move {var} to drafts")
    assert result["status"] == "draft_saved" and result["entry_id"] == "77"


def test_refused_attachment_runs_nothing(files, fake):
    bridge = fake("x")
    assert "Hidden" in run(server_mac.save_draft("", "S", "B", attachments=[str(files / ".hemlig" / "id_rsa")]))
    assert bridge.scripts == []


# --- open_in_outlook ---------------------------------------------------------------------

@pytest.mark.parametrize("item_type,ref", [("email", "message id 5"), ("event", "calendar event id 5"),
                                           ("contact", "contact id 5"), ("note", "note id 5")])
def test_open_in_outlook(fake, item_type, ref):
    bridge = fake("Rubrik")
    assert "Rubrik" in run(server_mac.open_in_outlook("5", item_type))
    assert f"set theItem to {ref}" in bridge.scripts[0] and "open theItem" in bridge.scripts[0]
    assert "item_type" in run(server_mac.open_in_outlook("5", "folder"))


# --- headers -------------------------------------------------------------------------------

GOOD = """Received: from mail.x.se (mail.x.se [1.2.3.4]) by EX1.outlook.com with ESMTPS; Wed, 17 Dec 2026 09:00:00 +0000
Received: from internal.x.se by mail.x.se; Wed, 17 Dec 2026 08:59:59 +0000
Authentication-Results: spf=pass (sender IP is 1.2.3.4) smtp.mailfrom=x.se; dkim=pass
 (signature was verified) header.d=x.se;dmarc=pass action=none header.from=x.se;compauth=pass reason=100
X-Forefront-Antispam-Report: CIP:1.2.3.4;CTRY:SE;SFV:NSPM;SCL:1;
From: Åsa <asa@x.se>
Reply-To: asa@x.se
Subject: Hej
"""

SPOOF = """Authentication-Results: spf=fail smtp.mailfrom=evil.example; dkim=none (message not signed)
 header.d=none;dmarc=fail action=quarantine header.from=bank.se;compauth=fail reason=000
X-MS-Exchange-Organization-SCL: 6
From: "support@bank.se" <alerts@evil.example>
Reply-To: help@other.example
"""


def test_genuine_headers():
    r = mail_headers.analyse(GOOD)
    assert r["authentication"]["spf"] == "pass" and r["authentication"]["dkim"] == ["pass"]
    assert (r["authentication"]["dmarc"], r["authentication"]["compauth"]) == ("pass", "pass")
    assert r["spam"] == {"scl": 1, "filter_verdict": "NSPM", "connecting_ip": "1.2.3.4"}
    assert r["route"][0] == {"from": "mail.x.se", "by": "EX1.outlook.com", "date": "Wed, 17 Dec 2026 09:00:00 +0000"}
    assert r["warnings"] == []


def test_spoofed_headers_warn():
    warnings = " | ".join(mail_headers.analyse(SPOOF)["warnings"])
    for text in ("SPF fail", "DMARC fail", "COMPAUTH fail", "DKIM none", "another domain",
                 "display name shows an address", "SCL 6"):
        assert text in warnings


def test_missing_authentication_results_is_a_warning():
    assert "No Authentication-Results" in mail_headers.analyse("From: a@b.se\n")["warnings"][0]


def test_get_email_headers(fake):
    bridge = fake("Hej" + DELIM + GOOD)
    result = json.loads(run(server_mac.get_email_headers("5")))
    assert result["subject"] == "Hej" and "raw" not in result
    assert "set mheaders to headers of m" in bridge.scripts[0]
    fake("Utkast" + DELIM)
    assert "no headers" in run(server_mac.get_email_headers("5"))
