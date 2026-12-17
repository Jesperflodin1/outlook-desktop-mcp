"""Tests for get_email_links and utils/links.py (no Outlook required).

The fixture mimics a real pharma newsletter: every link wrapped in
Microsoft Safe Links around the sender's own click tracking, two links both
called "här" (one unsubscribes, one is the privacy policy), and RFC 8058
List-Unsubscribe headers next to DKIM signatures that mention the same
header names.
"""
import asyncio
import json
from urllib.parse import quote

import pytest

from outlook_desktop_mcp import server_mac
from outlook_desktop_mcp.utils.applescript_helpers import DELIM
from outlook_desktop_mcp.utils.links import (
    extract_links, list_unsubscribe, parse_headers, unwrap)


def safelink(url):
    return ("https://eur03.safelinks.protection.outlook.com/?url=" + quote(url, safe="")
            + "&amp;data=05%7C02%7C&amp;reserved=0")


HEADERS = (
    "Received: from a.example (1.2.3.4) by b.example; Thu, 17 Dec 2026 07:30:58 +0000\n"
    "DKIM-Signature: v=1; a=rsa-sha256; d=example.com;\n"
    "\th=List-Unsubscribe:List-Unsubscribe-Post:Content-Type:Subject;\n"
    "\tbh=abc=; b=def\n"
    "List-Unsubscribe-Post: List-Unsubscribe=One-Click\n"
    "List-Unsubscribe: <https://track.example.com/u/TOKEN?emailAddress=X>,\n"
    " <mailto:unsub-123@bounce.example.com?subject=unsubscribe>\n"
    "Subject: Nyhetsbrev\n"
    "\n"
    "body text with List-Unsubscribe: <https://not-a-header.example>\n"
)

HTML = f"""<html><head><style>a {{color: red}}</style></head><body>
<p><a href="{safelink('https://track.example.com/v/VIEW')}">View in Browser</a></p>
<p>Ring oss: <a href="tel:+46406501500">+46 (0)40 650 15 00</a></p>
<p>© 2026 Exempel AB</p>
<p>Om du inte längre vill ta emot marknadsföring via e-post från oss, kan du avsluta
din prenumeration <a href="{safelink('https://track.example.com/AAA')}">här</a>.
Du kan läsa mer om dina rättigheter i vår sekretesspolicy som du hittar
<a href="{safelink('https://track.example.com/BBB')}">här</a>.</p>
<p><a href="mailto:info@example.com">Kontakt</a>
<a href="https://example.com/unsubscribe?id=1"><img alt="Unsubscribe"></a></p>
</body></html>"""


def test_parse_headers_ignores_names_inside_other_headers():
    headers = parse_headers(HEADERS)
    assert headers["list-unsubscribe-post"] == ["List-Unsubscribe=One-Click"]
    assert len(headers["list-unsubscribe"]) == 1
    assert "not-a-header" not in json.dumps(headers)


def test_list_unsubscribe_one_click_and_mailto():
    result = list_unsubscribe(HEADERS)
    assert result == {
        "web": ["https://track.example.com/u/TOKEN?emailAddress=X"],
        "mailto": ["mailto:unsub-123@bounce.example.com?subject=unsubscribe"],
        "one_click": True,
    }
    assert list_unsubscribe("Subject: x\n") == {"web": [], "mailto": [], "one_click": False}


def test_unwrap_safelinks_only():
    assert unwrap(safelink("https://a.example/x?y=1")) == "https://a.example/x?y=1"
    assert unwrap("https://track.example.com/AAA") == "https://track.example.com/AAA"
    assert unwrap("https://evil.example/?url=https://x") == "https://evil.example/?url=https://x"
    assert unwrap("https://safelinks.protection.outlook.com.evil.example/?url=https://x") \
        == "https://safelinks.protection.outlook.com.evil.example/?url=https://x"
    upper = "HTTPS://EUR03.SAFELINKS.PROTECTION.OUTLOOK.COM/?url=https%3A%2F%2Fa.example"
    assert unwrap(upper) == "https://a.example"


SL = "eur03.safelinks.protection.outlook.com"
INNER = "url=https%3A%2F%2Fgood.example%2F"


@pytest.mark.parametrize("url", [
    # A browser reads "\" as "/" and opens evil.example.
    f"https://evil.example\\@{SL}/?{INNER}",
    f"https://evil.example\\.{SL}/?{INNER}",
    # User info before the host.
    f"https://evil.example@{SL}/?{INNER}",
    f"https://{SL}:x@{SL}/?{INNER}",
    # Not https.
    f"http://{SL}/?{INNER}",
    f"javascript://{SL}/?{INNER}",
    # Whitespace or control characters, which browsers drop or strip.
    f"https://evil.example\t\\@{SL}/?{INNER}",
    f"https://{SL}/?{INNER}\n",
    f" https://{SL}/?{INNER}",
    f"https://{SL}\x00/?{INNER}",
    f"https://{SL}/?{INNER} ",
    # Percent-encoded or odd characters in the host.
    f"https://evil.example%2F.{SL}/?{INNER}",
    f"https://evil.example%2f@{SL}/?{INNER}",
    f"https://evil_example.{SL}/?{INNER}",
    # An invalid port, or two url parameters to choose from.
    f"https://{SL}:99999/?{INNER}",
    f"https://{SL}/?{INNER}&url=https%3A%2F%2Fevil.example",
])
def test_unwrap_leaves_ambiguous_urls_alone(url):
    assert unwrap(url) == url


def test_extract_links_does_not_unwrap_a_backslash_lookalike():
    fake = f"https://evil.example\\@{SL}/?{INNER}"
    links = extract_links(f'<a href="{fake}">Granska</a> <a href="https://{SL}/?{INNER}">OK</a>')
    assert [l["target"] for l in links] == [fake, "https://good.example/"]


def test_extract_links_decodes_entities_in_href_once():
    # A browser decodes the href once, to ".com&sol;@evil.example": the part
    # before "@" is user info, so it opens evil.example. Decoding twice
    # would turn "&sol;" into "/" and make the link look like Safe Links.
    href = f"https://{SL}&amp;sol;@evil.example/?{INNER}"
    once = f"https://{SL}&sol;@evil.example/?{INNER}"
    link = extract_links(f'<a href="{href}">Granska</a>')[0]
    assert link["url"] == once
    assert link["target"] == once


def test_extract_links_tells_the_two_har_links_apart():
    links = extract_links(HTML)
    by_text = [(l["text"], l["target"], l["kind"], l["likely_unsubscribe"]) for l in links]
    assert by_text == [
        ("View in Browser", "https://track.example.com/v/VIEW", "web", False),
        ("+46 (0)40 650 15 00", "tel:+46406501500", "phone", False),
        ("här", "https://track.example.com/AAA", "web", True),
        ("här", "https://track.example.com/BBB", "web", False),
        ("Kontakt", "mailto:info@example.com", "email", False),
        ("[image: Unsubscribe]", "https://example.com/unsubscribe?id=1", "web", True),
    ]
    assert "avsluta din prenumeration [här]" in links[2]["context"]
    assert "sekretesspolicy som du hittar [här]" in links[3]["context"]
    assert "&amp;" not in links[2]["url"]  # entities in href are decoded


def run(coro):
    return asyncio.run(coro)


class FakeBridge:
    def __init__(self, output):
        self.output, self.scripts = output, []

    async def run(self, script, timeout=None):
        self.scripts.append(script)
        return self.output


def test_get_email_links_tool(monkeypatch):
    fake = FakeBridge(DELIM.join(["Nyhetsbrev &#246;", "no-reply@example.com", "true",
                                  HEADERS, HTML]))
    monkeypatch.setattr(server_mac, "bridge", fake)
    result = json.loads(run(server_mac.get_email_links("223406")))
    assert result["subject"] == "Nyhetsbrev ö"
    assert result["list_unsubscribe"]["one_click"] is True
    assert len(result["links"]) == 6
    script = fake.scripts[0]
    assert "set m to message id 223406" in script and "headers of m" in script
    assert "open location" not in script and "curl" not in script  # never opens links

    only = json.loads(run(server_mac.get_email_links("223406", only_unsubscribe=True)))
    assert [l["index"] for l in only["links"]] == [3, 6]


def test_get_email_links_plain_text_mail(monkeypatch):
    body = "Hej!\nAvregistrera dig: https://example.com/optout?u=1\nMvh"
    monkeypatch.setattr(server_mac, "bridge", FakeBridge(DELIM.join(["S", "a@b.se", "false", "", body])))
    result = json.loads(run(server_mac.get_email_links("5")))
    assert result["links"][0]["target"] == "https://example.com/optout?u=1"
    assert result["links"][0]["likely_unsubscribe"] is True


def test_get_email_links_rejects_bad_id(monkeypatch):
    fake = FakeBridge("")
    monkeypatch.setattr(server_mac, "bridge", fake)
    assert "Invalid entry_id" in run(server_mac.get_email_links('1"\nend tell'))
    assert fake.scripts == []
