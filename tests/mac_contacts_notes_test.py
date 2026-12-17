"""Tests for get_contact, create_contact, update_contact, update_note and
delete_note on macOS (no Outlook required)."""
import asyncio
import json

import pytest

from outlook_desktop_mcp import server_mac
from outlook_desktop_mcp.utils.applescript_helpers import DELIM, RECORD_DELIM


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


def field(key, value):
    return key + DELIM + value + RECORD_DELIM


def test_get_contact_returns_fields_with_a_value(fake):
    bridge = fake(field("display_name", "Linda Sandberg") + field("company", "Region")
                  + field("mobile", "070") + field("home_city", "missing value")
                  + field("emails", "l@x.se|work;l@y.se|home;") + field("notes", "Ring efter 9")
                  + "categories" + DELIM + "Lab;")
    result = json.loads(run(server_mac.get_contact("478")))
    assert result == {"entry_id": "478", "display_name": "Linda Sandberg", "company": "Region",
                      "mobile": "070", "emails": [{"address": "l@x.se", "type": "work"},
                                                  {"address": "l@y.se", "type": "home"}],
                      "notes": "Ring efter 9", "categories": ["Lab"]}
    script = bridge.scripts[0]
    assert "set v to business street address of c" in script and "set eRec to contents of e" in script
    assert "birthday" not in script  # Outlook stores contact dates wrongly


def test_create_contact(fake):
    bridge = fake("478" + DELIM + "MCP Test")
    result = json.loads(run(server_mac.create_contact(
        first_name="MCP", last_name="Test", emails="a@x.se; home:b@y.se; other:c@z.se",
        notes="Rad 1\nRad 2", fields={"business_city": "Luleå"})))
    script = bridge.scripts[0]
    assert "set c to make new contact" in script
    assert ('set email addresses of c to {{address:"a@x.se", type:work}, '
            '{address:"b@y.se", type:home}, {address:"c@z.se", type:other}}') in script
    assert 'set business city of c to "Luleå"' in script
    assert 'set note of c to "<div>Rad 1<br>Rad 2</div>"' in script
    assert result == {"status": "created", "entry_id": "478", "name": "MCP Test"}


def test_create_contact_validation(fake):
    fake("")
    assert "at least a name" in run(server_mac.create_contact())
    assert "Unknown contact field: birthday" in run(server_mac.create_contact("A", fields={"birthday": "1990-05-17"}))


def test_update_contact(fake):
    bridge = fake("MCP Test")
    run(server_mac.update_contact("478", job_title="Chef", fields={"department": ""}))
    script = bridge.scripts[0]
    assert "set c to contact id 478" in script
    assert 'set job title of c to "Chef"' in script and 'set department of c to ""' in script
    assert "email addresses" not in script  # unchanged unless given
    assert "Nothing to change" in run(server_mac.update_contact("478"))


def test_update_note(fake):
    bridge = fake("Ny titel")
    run(server_mac.update_note("9", title="Ny titel", append="Ny rad"))
    script = bridge.scripts[0]
    assert 'set name of n to "Ny titel"' in script
    assert 'set content of n to (content of n) & "<div>Ny rad</div>"' in script
    assert "body or append" in run(server_mac.update_note("9", body="a", append="b"))
    assert "Nothing to change" in run(server_mac.update_note("9"))


def test_delete_note(fake):
    bridge = fake("Lista")
    assert "Note deleted: 'Lista'" in run(server_mac.delete_note("9"))
    assert "delete n" in bridge.scripts[0]
