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
def files(tmp_path, monkeypatch):
    # pytest's tmp_path lies below /private, which macOS flags hidden.
    monkeypatch.setattr(server_mac, "_has_hidden_flag", lambda path: False)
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


def test_macos_hidden_and_system_folders():
    from pathlib import Path
    assert server_mac._is_hidden(Path("/private/etc/hosts"))  # flagged hidden
    assert server_mac._is_hidden(Path.home() / "Library" / "Keychains" / "x.db")
    assert server_mac._is_hidden(Path(str(Path.home()).upper()) / "LIBRARY" / "Cookies")
    assert server_mac._is_hidden(Path("/System/Library/x"))
    assert not server_mac._is_hidden(Path("/Volumes/USB/rapport.pdf"))  # the user's drives
    assert not server_mac._is_hidden(Path.home() / "Documents" / "rapport.pdf")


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
    assert "never sent" in result["note"] and "from Outlook" in result["note"]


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


@pytest.mark.parametrize("account", ["work@example.org", 'Mottagning "Öst"'])
def test_save_reply_draft_reports_the_verified_account_and_moved_id(fake, account):
    bridge = fake(DELIM.join(["Planering", "724", "work@example.org"]))
    result = json.loads(run(server_mac.save_reply_draft("41", "Hej!", account=account)))
    assert result == {"status": "draft_saved", "entry_id": "724", "account": "work@example.org",
                      "in_reply_to": "Planering", "reply_all": False}
    assert len(bridge.scripts) == 1


def test_account_reply_preserves_reply_all_and_attachments(files, fake):
    fake(DELIM.join(["Planering", "725", "work@example.org"]))
    result = json.loads(run(server_mac.reply_email(
        "41", "Se bilaga", account="Work", send=False, reply_all=True,
        attachments=[str(files / "rapport.pdf")])))
    assert result["status"] == "draft_saved" and result["account"] == "work@example.org"
    assert result["entry_id"] == "725" and result["reply_all"]
    assert result["attachments"] == ["rapport.pdf"]


def test_account_selection_never_sends_or_silently_uses_default(fake):
    bridge = fake()
    assert "error" in json.loads(run(server_mac.reply_email("41", "Hej", account="Work")))
    assert "error" in json.loads(run(server_mac.save_reply_draft("41", "Hej", account="  ")))
    assert "error" in json.loads(run(server_mac.reply_email("41", "Hej", send=False, account="")))
    assert bridge.scripts == []


@pytest.mark.parametrize("response", ["", DELIM.join(["S", "0", "Work"]), DELIM.join(["S", "33", ""])])
def test_account_draft_requires_confirmation_without_retry(fake, response):
    bridge = fake(response)
    result = json.loads(run(server_mac.save_reply_draft("41", "Hej", account="Work")))
    assert "error" in result and "entry_id" not in result
    assert len(bridge.scripts) == 1


def test_draft_only_mcp_tool_has_no_send_option():
    tools = {tool.name: tool.inputSchema for tool in run(server_mac.mcp.list_tools())}
    assert "account" in tools["save_reply_draft"]["required"]
    assert "send" not in tools["save_reply_draft"]["properties"]
    assert "account" in tools["reply_email"]["properties"]
    assert "account" not in tools["reply_email"]["required"]


# --- open_in_outlook ---------------------------------------------------------------------

@pytest.mark.parametrize("item_type,ref", [("email", "message id 5"), ("event", "calendar event id 5"),
                                           ("contact", "contact id 5"), ("note", "note id 5")])
def test_open_in_outlook(fake, item_type, ref):
    bridge = fake("Rubrik")
    assert "Rubrik" in run(server_mac.open_in_outlook("5", item_type))
    assert f"set theItem to {ref}" in bridge.scripts[0] and "open theItem" in bridge.scripts[0]
    assert "item_type" in run(server_mac.open_in_outlook("5", "folder"))


# --- headers -------------------------------------------------------------------------------

# Exchange Online order: internal hops at the top, the edge's verdict, then
# the hop where the mail arrived from outside, then the sender's own hops.
GOOD = """Received: from AM0PR02CA0001.eurprd02.prod.outlook.com (::1) by DB9PR02MB1.eurprd02.prod.outlook.com; Wed, 17 Dec 2026 09:00:02 +0000\r\
Received: from AM2PEPF0001.eurprd05.prod.outlook.com (2603:10a6:20b:659::19) by AM0PR02CA0001.outlook.office365.com; Wed, 17 Dec 2026 09:00:01 +0000\r\
Authentication-Results: spf=pass (sender IP is 1.2.3.4) smtp.mailfrom=x.se; dkim=pass\r\
 (signature was verified) header.d=x.se;dmarc=pass action=none header.from=x.se;compauth=pass reason=100\r\
Received: from mail.x.se (1.2.3.4) by AM2PEPF0001.mail.protection.outlook.com; Wed, 17 Dec 2026 09:00:00 +0000\r\
Received: from internal.x.se by mail.x.se; Wed, 17 Dec 2026 08:59:59 +0000\r\
From: Åsa <asa@x.se>\r\
Reply-To: asa@x.se\r\
Subject: Hej\r\
X-MS-Exchange-Organization-SCL: 1\r\
X-Forefront-Antispam-Report: CIP:1.2.3.4;CTRY:SE;SFV:NSPM;SCL:1;\r"""

SPOOF = """Authentication-Results: spf=fail smtp.mailfrom=evil.example; dkim=none (message not signed)
 header.d=none;dmarc=fail action=quarantine header.from=bank.se;compauth=fail reason=000
X-MS-Exchange-Organization-SCL: 6
From: "support@bank.se" <alerts@evil.example>
Reply-To: help@other.example
"""

# The receiving server added no verdict; the sender added a "pass" below
# the hop where the mail arrived.
FORGED = """Received: from mail.evil.example by mx.region.se; Wed, 17 Dec 2026 09:00:00 +0000
Received: from inside.evil.example by mail.evil.example; Wed, 17 Dec 2026 08:59:00 +0000
Authentication-Results: spf=pass; dkim=pass; dmarc=pass header.from=bank.se
From: Bank <info@bank.se>
"""


def test_genuine_headers():
    r = mail_headers.analyse(GOOD)
    a = r["authentication"]
    assert a["verified"] and a["spf"] == "pass" and a["dkim"] == ["pass"]
    assert (a["dmarc"], a["compauth"]) == ("pass", "pass")
    assert r["spam"] == {"scl": 1, "filter_verdict": "NSPM", "connecting_ip": "1.2.3.4"}
    assert r["route"][2]["from"] == "mail.x.se" and r["route"][2]["by"] == "AM2PEPF0001.mail.protection.outlook.com"
    assert r["warnings"] == []


def test_spoofed_headers_warn():
    warnings = " | ".join(mail_headers.analyse(SPOOF)["warnings"])
    for text in ("SPF fail", "DMARC fail", "COMPAUTH fail", "DKIM none", "another domain",
                 "display name shows an address", "SCL 6"):
        assert text in warnings


def test_a_verdict_below_the_entry_hop_is_unverified():
    r = mail_headers.analyse(FORGED)
    assert r["authentication"]["verified"] is False
    assert "may be forged" in r["warnings"][0]


def test_the_accounts_own_authserv_id_is_trusted():
    icloud = ("Received: by p45-mailgateway-smtp-1\n"
              "Received: from mail.x.se by p00-icloudmta.localdomain\n"
              "Authentication-Results: dkim-verifier.icloud.com; dkim=pass header.d=x.se\n"
              "Authentication-Results: spf.icloud.com; spf=pass smtp.mailfrom=x.se\n"
              "From: a@x.se\n")
    assert mail_headers.analyse(icloud, "me.com")["authentication"]["verified"]
    assert not mail_headers.analyse(icloud.replace("icloud.com", "evil.example"), "me.com")["authentication"]["verified"]
    # Exact names only: another *.icloud.com host is not trusted.
    other = icloud.replace("spf.icloud.com", "x.icloud.com").replace("dkim-verifier.icloud.com", "y.icloud.com")
    assert not mail_headers.analyse(other, "me.com")["authentication"]["verified"]


def test_results_are_read_per_rfc_8601():
    # A "spf=pass" inside a comment or a quoted string is no result.
    found = mail_headers.parse_auth_results(
        'mx.x.se; spf=fail (looks like spf=pass) smtp.mailfrom=a; dkim=none reason="dkim=pass"')
    assert found == {"spf": ["fail"], "dkim": ["none"]}
    r = mail_headers.analyse("Authentication-Results: spf=pass; spf=fail\nFrom: a@b.se\n")
    assert r["authentication"]["spf"] == "fail"  # the worst of conflicting results
    assert any("Conflicting SPF" in w for w in r["warnings"])


def test_missing_authentication_results_is_a_warning():
    assert "No Authentication-Results" in mail_headers.analyse("From: a@b.se\n")["warnings"][0]


def test_get_email_headers(fake):
    bridge = fake("Hej" + DELIM + "me@x.se" + DELIM + GOOD)
    result = json.loads(run(server_mac.get_email_headers("5")))
    assert result["subject"] == "Hej" and "raw" not in result
    assert "set mheaders to headers of m" in bridge.scripts[0]
    fake("Utkast" + DELIM + DELIM)
    assert "no headers" in run(server_mac.get_email_headers("5"))


# --- send_draft never sends attachments: the user does, from Outlook ------------------

def test_send_draft_sends_a_draft_without_attachments(fake):
    bridge = fake("SENT" + DELIM + "Rapport")
    assert "Draft sent: 'Rapport'" in run(server_mac.send_draft("9"))
    script = bridge.scripts[0]
    check = 'if (count of attachments of m) > 0 then return "HAS_ATTACHMENTS'
    assert check in script and script.index(check) < script.index("    send m")
    assert "display dialog" not in script


def test_send_draft_leaves_a_draft_with_attachments_for_the_user(fake):
    fake("HAS_ATTACHMENTS" + DELIM + "Rapport")
    result = json.loads(run(server_mac.send_draft("9")))
    assert "Not sent" in result["error"] and "still in Drafts" in result["error"]
    assert "from Outlook" in result["error"]


def test_a_helo_name_cannot_make_a_hop_internal():
    # The sender calls itself an Exchange Online host, but the receiving
    # server recorded its real address.
    spoofed = ("Received: from AM0PR02CA0001.eurprd02.prod.outlook.com (5.6.7.8) by "
               "AM2PEPF0001.mail.protection.outlook.com\n"
               "Authentication-Results: spf=pass; dmarc=pass header.from=bank.se\n"
               "From: Bank <info@bank.se>\n")
    assert not mail_headers.analyse(spoofed)["authentication"]["verified"]
    assert mail_headers._internal_hop("from a (::1) by b", "apple")
    assert mail_headers._internal_hop("from a (relay.x.se [10.1.2.3]) by b", "x.se")
    assert not mail_headers._internal_hop("from a (host [10.1.2.3]) by b", "x.se")  # rDNS not its own
    # A provider's public cloud proves nothing: anyone can rent an address there.
    assert not mail_headers._internal_hop("from a (2603:10a6:20b::5) by b", "google")
    assert not mail_headers._internal_hop("from a by b", "apple")  # nothing recorded


def test_exchange_online_trust_ends_at_its_inbound_edge():
    edge = "Received: from x (2603:1030::5) by AM2PEPF0001.mail.protection.outlook.com\n"
    # Even from an Azure address, the edge hop is where outside mail entered.
    forged = (edge + "Received: from y (::1) by AM0PR.prod.outlook.com\n"
              "Authentication-Results: spf=pass; dmarc=pass\nFrom: a@b.se\n")
    assert not mail_headers.analyse(forged)["authentication"]["verified"]
    # A non-Microsoft Received line above the edge: nothing is trusted.
    above = ("Received: from a (::1) by DB9PR.prod.outlook.com\n"
             "Received: from b (::1) by mx.evil.example\n"
             "Authentication-Results: spf=pass\n" + edge + "From: a@b.se\n")
    assert not mail_headers.analyse(above)["authentication"]["verified"]
    # Without an edge line (mail inside the tenant), nothing is positional.
    inside = ("Received: from a (::1) by DB9PR.prod.outlook.com\n"
              "Authentication-Results: spf=pass\nFrom: a@b.se\n")
    assert not mail_headers.analyse(inside)["authentication"]["verified"]


def test_a_forged_verdict_directly_below_the_entry_hop_is_unverified():
    forged = ("Received: from mail.evil.example (5.6.7.8) by AM2PEPF0001.mail.protection.outlook.com\n"
              "Authentication-Results: spf=pass; dkim=pass; dmarc=pass header.from=bank.se\n"
              "From: Bank <info@bank.se>\n")
    assert not mail_headers.analyse(forged)["authentication"]["verified"]


def test_an_unknown_receiving_host_ends_trust():
    padded = ("Received: from a by mx.region.se\n"
              "Received: from b by 10.0.0.1\n"  # added by the sender to stretch trust
              "Authentication-Results: spf=pass\nFrom: a@b.se\n")
    assert not mail_headers.analyse(padded)["authentication"]["verified"]


def test_authserv_id_is_trusted_only_for_known_providers():
    hdr = "Received: from x by mx.region.se\nAuthentication-Results: mx.region.se; spf=pass\nFrom: a@b.se\n"
    # Below the entry hop, and region.se is no provider known to strip it.
    assert not mail_headers.analyse(hdr.replace("from x", "from mail.evil.example"), "region.se")["authentication"]["verified"]
    gmail = "Received: by 2002:a05::1\nAuthentication-Results: mx.google.com; spf=pass\nFrom: a@b.se\n"
    assert mail_headers.analyse(gmail, "gmail.com")["authentication"]["verified"]
    assert not mail_headers.analyse(gmail, "region.se")["authentication"]["verified"]


def test_two_label_public_suffixes():
    assert mail_headers._org("mx.example.co.uk") == "example.co.uk"
    assert mail_headers._org("mail.evil.co.uk") != mail_headers._org("mx.example.co.uk")
    assert mail_headers._org("AM0PR02.outlook.office365.com") == mail_headers._org("x.prod.outlook.com")


@pytest.mark.parametrize("received,expected", [
    ("from a (::1) by b", ("", "::1")),
    ("from x (unknown [17.111.110.43]) by y", ("unknown", "17.111.110.43")),
    ("from mail.x.se (mail.x.se [1.2.3.4]) by y", ("mail.x.se", "1.2.3.4")),
    # Exim: the part before helo= is the server's; helo= is the sender's.
    ("from mail.evil ([5.6.7.8] helo=[10.0.0.1]) by y", ("", "5.6.7.8")),
    ("from [5.6.7.8] (helo=[10.0.0.1]) by y", ("", "5.6.7.8")),
    # qmail: the (HELO ...) comment is skipped.
    ("from unknown (HELO [10.0.0.1]) (5.6.7.8) by y", ("", "5.6.7.8")),
    ("from x (weird comment 10.0.0.1) by y", ("", None)),  # ambiguous
    ("from x by y", ("", None)),
])
def test_recorded_source(received, expected):
    rdns, ip = mail_headers.recorded_source(received)
    assert (rdns, None if ip is None else str(ip)) == expected


def test_a_private_helo_address_never_makes_a_hop_internal():
    forged = ("Received: from evil (HELO [10.0.0.1]) (5.6.7.8) by mx.corp.se\n"
              "Received: from evil by evil\n"
              "Authentication-Results: spf=pass\nFrom: a@b.se\n")
    assert not mail_headers.analyse(forged)["authentication"]["verified"]


def test_private_address_alone_is_no_proof_outside_known_providers():
    # Behind a NAT or proxy, outside mail can arrive from a private address.
    natted = ("Received: from evil.example (unknown [172.17.0.1]) by mail.corp.se\n"
              "Authentication-Results: spf=pass\nFrom: a@b.se\n")
    assert not mail_headers._internal_hop(natted.splitlines()[0][10:], "corp.se")
    own = "from relay.corp.se (relay.corp.se [10.1.2.3]) by mail.corp.se"
    assert mail_headers._internal_hop(own, "corp.se")
    assert mail_headers._internal_hop("from a (10.1.2.3) by b", "google")


@pytest.mark.parametrize("received,expected", [
    # A HELO-like word in the recorded name is no HELO comment: the
    # server's "name [ip]" wins over the sender's [10.0.0.1].
    ("from [10.0.0.1] (helo.evil.example [5.6.7.8]) by mx.google.com", ("helo.evil.example", "5.6.7.8")),
    ("from x (ehlo-gw.example [5.6.7.8]) by y", ("ehlo-gw.example", "5.6.7.8")),
    ("from mail.evil (relay.x [5.6.7.8]:25 helo=[10.0.0.1]) by y", ("relay.x", "5.6.7.8")),
    ("from [10.0.0.1] (HELO evil) by y", ("", None)),  # the literal only after "helo="
    ("from x (please helo=[10.0.0.1]) by y", ("", None)),  # not at the start
])
def test_helo_is_recognised_only_by_its_exact_syntax(received, expected):
    rdns, ip = mail_headers.recorded_source(received)
    assert (rdns, None if ip is None else str(ip)) == expected


def test_helo_named_host_is_not_an_internal_hop():
    hop = "from [10.0.0.1] (helo.evil.example [5.6.7.8]) by mx.google.com"
    assert not mail_headers._internal_hop(hop, "google")


@pytest.mark.parametrize("call,var", [
    (lambda: server_mac.forward_email("5", "a@b.se", send=True), "fwdMsg"),
    (lambda: server_mac.reply_email("5", "Hej", send=True), "replyMsg"),
])
def test_a_message_carrying_attachments_is_never_sent_directly(fake, call, var):
    # Forwarding a draft that has attachments (or any email with them) must
    # not send them: the outgoing message is checked, and kept as a draft.
    bridge = fake("S" + DELIM + "77" + DELIM + "true")
    result = json.loads(run(call()))
    script = bridge.scripts[0]
    check = f"if (count of attachments of {var}) > 0 then"
    assert check in script and script.index(check) < script.index(f"    send {var}")
    assert script.index(f"move {var} to drafts") < script.index(f"    send {var}")
    assert result["status"] == "draft_saved" and "from Outlook" in result["note"]


def test_a_message_without_attachments_is_still_sent(fake):
    fake("S" + DELIM + "0" + DELIM + "false")
    assert "Forwarded" in run(server_mac.forward_email("5", "a@b.se", send=True))
    fake("S" + DELIM + "0" + DELIM + "false")
    assert "Reply sent" in run(server_mac.reply_email("5", "Hej", send=True))
