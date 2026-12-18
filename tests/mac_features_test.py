"""Unit tests for the macOS fixes and new tools (no Outlook required).

The AppleScript bridge is replaced with a fake that records each script and
returns canned output, so these run anywhere: `python -m pytest tests`.
"""
import asyncio
import json
import os
from datetime import date, datetime

import pytest

from outlook_desktop_mcp import server_mac
from outlook_desktop_mcp.utils.applescript_helpers import (
    DELIM,
    RECORD_DELIM,
    SECTION_DELIM,
    folder_lines,
    resolve_folder_ref,
    validate_id,
)
from outlook_desktop_mcp.utils.recurrence import expand_series, series_rules


class FakeBridge:
    def __init__(self, outputs=None):
        self.scripts = []
        self.outputs = list(outputs or [""])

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


# --- security: IDs -----------------------------------------------------

INJECTION = '1\nend tell\ndo shell script "touch /tmp/pwned"\ntell application "Microsoft Outlook"'


def test_validate_id_accepts_digits_only():
    assert validate_id(" 223165 ") == 223165
    assert validate_id("536870911") == 536870911
    for bad in [INJECTION, "12a", "", "-1", "1 2", "ui-1", "1.0", "999999999"]:
        with pytest.raises(ValueError):
            validate_id(bad)


@pytest.mark.parametrize("tool,kwargs", [
    ("read_email", {}), ("mark_as_read", {}), ("mark_as_unread", {}),
    ("move_email", {}), ("reply_email", {"body": "x"}),
    ("forward_email", {"to": "a@b.se"}), ("send_draft", {}),
    ("get_event", {}), ("update_event", {"subject": "x"}),
    ("delete_event", {}), ("respond_to_meeting", {"response": "accept"}),
    ("get_task", {}), ("complete_task", {}), ("delete_task", {}),
    ("list_attachments", {}), ("save_attachment", {}),
])
def test_every_id_tool_rejects_injection_without_running_script(fake, tool, kwargs):
    bridge = fake("should not run")
    result = run(getattr(server_mac, tool)(entry_id=INJECTION, **kwargs))
    assert "Invalid entry_id" in result
    assert bridge.scripts == []


# --- security: attachment paths ----------------------------------------

def test_safe_attachment_path_stays_in_directory(tmp_path):
    for evil in ["../../Library/LaunchAgents/x.plist", "/etc/passwd",
                 "..\\..\\x.txt", ".bashrc", "a\x00b.pdf", ""]:
        path = server_mac.safe_attachment_path(str(tmp_path), evil)
        assert os.path.dirname(path) == os.path.realpath(tmp_path), evil
        assert not os.path.basename(path).startswith(".")


def test_safe_attachment_path_never_overwrites(tmp_path):
    (tmp_path / "report.pdf").write_text("old")
    (tmp_path / "report (1).pdf").write_text("old")
    path = server_mac.safe_attachment_path(str(tmp_path), "report.pdf")
    assert os.path.basename(path) == "report (2).pdf"


def test_save_attachment_saves_to_sanitized_path(fake, tmp_path):
    bridge = fake("../../evil.sh", "ok")
    result = json.loads(run(server_mac.save_attachment("42", 1, str(tmp_path))))
    assert result["path"] == os.path.join(os.path.realpath(tmp_path), "evil.sh")
    assert "../" not in bridge.scripts[1]
    assert f'POSIX file "{result["path"]}"' in bridge.scripts[1]


# --- delimiters ---------------------------------------------------------

def test_subjects_with_old_delimiters_parse_intact(fake):
    rec = DELIM.join(["7", "=== VIKTIGT === a|||b", "x@y.se", "X", "2026-12-11T17:25:40",
                      "false", "0"]) + RECORD_DELIM
    fake(rec)
    result = json.loads(run(server_mac.list_emails(count=5)))
    assert len(result) == 1
    assert result[0]["subject"] == "=== VIKTIGT === a|||b"
    assert result[0]["received_time"] == "2026-12-11T17:25:40"


# --- email --------------------------------------------------------------

def msg(eid, subject, sender="x@y.se", name="X"):
    return DELIM.join([eid, subject, sender, name, "2026-12-11T10:00:00", "true", "0"])


def test_list_emails_date_range_and_sender_filter(fake):
    recs = RECORD_DELIM.join([msg("1", "a", "info@pocusera.se", "POCUSera"),
                              msg("2", "b", "other@x.se", "Other")]) + RECORD_DELIM
    bridge = fake(recs)
    result = json.loads(run(server_mac.list_emails(
        count=5, start_date="2026-12-01", end_date="2026-12-11", sender="pocusera")))
    script = bridge.scripts[0]
    assert "time received ≥ rangeStart and time received ≤ rangeEnd" in script
    assert "set day of rangeEnd to 11" in script and "set time of rangeEnd to 86399" in script
    assert [r["entry_id"] for r in result] == ["1"]


def test_search_emails_body_option(fake):
    bridge = fake("")
    run(server_mac.search_emails("POCUS", search_body=True))
    assert '(subject contains "POCUS" or plain text content contains "POCUS")' in bridge.scripts[0]


def test_read_email_flags_partial_download(fake):
    raw = DELIM.join(["9", "S", "a@b.se", "A", "2026-12-11T10:00:00", "false", "0",
                      "to@b.se; ", "", "true", "Ultraljud;Lab;", "not completed",
                      "2026-12-19T00:00:00", ""])
    fake(raw)
    result = json.loads(run(server_mac.read_email(entry_id="9")))
    assert result["partially_downloaded"] is True
    assert "Only the headers" in result["body"]
    assert result["categories"] == ["Ultraljud", "Lab"]
    assert result["flag"] == "not completed" and result["due_date"] == "2026-12-19T00:00:00"


def test_reply_uses_valid_syntax_and_draft_mode(fake):
    bridge = fake("Subj" + DELIM + "500")
    result = json.loads(run(server_mac.reply_email("9", "Hej!\nRad två", reply_all=True, send=False)))
    script = bridge.scripts[0]
    assert "reply all to" not in script
    assert "reply to m opening window false reply to all true" in script
    assert "send replyMsg" not in script and "move replyMsg to drafts" in script
    assert "Hej!<br>Rad två" in script and 'set bodyPos to offset of "<body" in oldContent' in script
    assert result == {"status": "draft_saved", "entry_id": "500", "in_reply_to": "Subj",
                      "reply_all": True}


def test_forward_adds_recipients_and_sends(fake):
    bridge = fake("Subj" + DELIM + "501")
    run(server_mac.forward_email("9", "a@b.se; c@d.se", body="FYI"))
    script = bridge.scripts[0]
    assert "forward m opening window false" in script
    assert script.count("make new to recipient at fwdMsg") == 2
    assert "send fwdMsg" in script


def test_save_draft_does_not_send(fake):
    bridge = fake("777")
    result = json.loads(run(server_mac.save_draft("a@b.se", "S", "B", html_body="<b>x</b>")))
    assert "send newMsg" not in bridge.scripts[0]
    assert "html content" not in bridge.scripts[0] and 'content:"<b>x</b>"' in bridge.scripts[0]
    assert result["entry_id"] == "777"


def test_folder_paths_localized_names_and_archive():
    assert resolve_folder_ref("Inkorg/Projekt X") == 'mail folder "Projekt X" of inbox'
    assert resolve_folder_ref("Kunder/2026") == 'mail folder "2026" of mail folder "Kunder"'
    lines = folder_lines("destRef", "archive")
    assert '"Arkiv"' in lines and "repeat with archiveName" in lines


# --- calendar -----------------------------------------------------------

ICAL_WEEKLY = """BEGIN:VCALENDAR
BEGIN:VEVENT
DTSTART;TZID="W. Europe Standard Time":20260902T074500
RRULE:FREQ=WEEKLY;UNTIL=20280114T235959;INTERVAL=1;BYDAY=WE;WKST=SU
EXDATE;TZID="W. Europe Standard Time":20261209T074500
SUMMARY:Onsdagskvart
END:VEVENT
BEGIN:VEVENT
RECURRENCE-ID:20261125T074500
RRULE:FREQ=DAILY
END:VEVENT
END:VCALENDAR"""


def test_series_rules_reads_master_only():
    rules, exdates = series_rules(ICAL_WEEKLY)
    assert rules == ["FREQ=WEEKLY;UNTIL=20280114T235959;INTERVAL=1;BYDAY=WE;WKST=SU"]
    assert exdates == {date(2026, 12, 9)}


def test_expand_series_skips_exdates_and_replaced():
    occ = expand_series(datetime(2026, 9, 2, 7, 45), datetime(2026, 9, 2, 8, 0), ICAL_WEEKLY,
                        datetime(2026, 12, 1), datetime(2026, 12, 31, 23, 59),
                        skip_dates={date(2026, 12, 23)})
    assert [s.day for s, _ in occ] == [2, 16, 30]
    assert occ[0][1] == datetime(2026, 12, 2, 8, 0)


def test_expand_series_utc_until_and_folded_lines():
    ical = "BEGIN:VEVENT\nRRULE:FREQ=DAILY;UNTIL=20261\n 203T120000Z\nEND:VEVENT"
    occ = expand_series(datetime(2026, 12, 1, 9), datetime(2026, 12, 1, 10), ical,
                        datetime(2026, 12, 1), datetime(2026, 12, 31))
    assert len(occ) in (2, 3)  # depends on the local UTC offset of the test machine


def event(eid, subject, start, end):
    return DELIM.join([eid, subject, start, end, "", "", "false"])


def test_list_events_expands_series_and_replaces_moved_occurrence(fake):
    singles = event("1625", "Onsdagskvart (flyttad)", "2026-12-17T07:45:00",
                    "2026-12-17T08:00:00") + RECORD_DELIM
    occurrences = DELIM.join(["1615", "2026-12-16T07:45:00"]) + RECORD_DELIM
    series = DELIM.join(["1615", "Onsdagskvart", "2026-09-02T07:45:00", "2026-09-02T08:00:00",
                         "Teams", "org@x.se", "false", ICAL_WEEKLY]) + RECORD_DELIM
    bridge = fake(singles + SECTION_DELIM + occurrences + SECTION_DELIM + series)
    result = json.loads(run(server_mac.list_events("2026-12-14", "2026-12-24", count=20)))
    script = bridge.scripts[0]
    assert "is recurring is false" in script and "icalendar data of" in script
    assert "recurrence id of" in script and "get occurrence of" not in script
    starts = [(e["subject"], e["start"]) for e in result]
    assert starts == [("Onsdagskvart (flyttad)", "2026-12-17T07:45:00"),
                      ("Onsdagskvart", "2026-12-23T07:45:00")]
    assert result[1]["recurring"] is True and result[1]["series_id"] == "1615"


def test_search_events_uses_date_range_and_subject(fake):
    bridge = fake("")
    run(server_mac.search_events("APT", start_date="2026-03-01", end_date="2026-03-31"))
    script = bridge.scripts[0]
    assert "set month of rangeStart to 3" in script and "set day of rangeEnd to 31" in script
    assert 'subject contains "APT"' in script


def test_create_meeting_sends_invitations_only_when_asked(fake):
    bridge = fake("88")
    sent = json.loads(run(server_mac.create_meeting("M", "2026-12-20 10:00", "2026-12-20 11:00",
                                                    "a@b.se")))
    assert "send meeting newEvt" in bridge.scripts[0] and sent["status"] == "invitations_sent"
    run(server_mac.create_meeting("M", "2026-12-20 10:00", "2026-12-20 11:00", "a@b.se",
                                  send=False))
    assert "send meeting" not in bridge.scripts[1]


def test_create_event_reminder_and_all_day(fake):
    bridge = fake("5" + DELIM + "S" + DELIM + "2026-12-24T00:00:00" + DELIM + "2026-12-25T00:00:00")
    run(server_mac.create_event("Julafton", "2026-12-24", "2026-12-24", all_day=True,
                                reminder_minutes=30))
    script = bridge.scripts[0]
    assert "has reminder:true, reminder time:30" in script
    assert "set day of d to 25" in script  # one-day all-day event ends next midnight
    run(server_mac.create_event("X", "2026-12-24 10:00", "2026-12-24 11:00", reminder_minutes=0))
    assert "has reminder:false" in bridge.scripts[1]


def test_respond_to_meeting_commands(fake):
    bridge = fake("Möte")
    run(server_mac.respond_to_meeting("12", "tentative", comment="Kanske"))
    assert 'accept tentatively meeting e comment "Kanske" sending response true' in bridge.scripts[0]
    assert "error" in run(server_mac.respond_to_meeting("12", "perhaps"))


def test_free_busy_parsing_from_real_output_shape(fake):
    tokens = ["jesper@x.se", "2026-12-16 07:00:00 +0100", "Onsdagskvart", "Teams", "busy",
              "", "", "free", "", "", "free",
              "linda@x.se", "2026-12-16 07:00:00 +0100", "", "", "free", "", "", "free",
              "", "", "free"]
    fake(DELIM.join(tokens) + DELIM)
    result = json.loads(run(server_mac.get_free_busy("jesper@x.se; linda@x.se",
                                                     "2026-12-16 07:00", "2026-12-16 10:00", 60)))
    assert [r["attendee"] for r in result] == ["jesper@x.se", "linda@x.se"]
    assert result[0]["slots"][0] == {"start": "2026-12-16T07:00:00", "end": "2026-12-16T08:00:00",
                                     "status": "busy", "subject": "Onsdagskvart",
                                     "location": "Teams"}
    assert [s["status"] for s in result[1]["slots"]] == ["free", "free", "free"]


def test_set_out_of_office_requires_message_and_schedules(fake):
    assert "required" in run(server_mac.set_out_of_office(True))
    bridge = fake("ok")
    run(server_mac.set_out_of_office(True, "Ledig", start="2026-12-23", end="2027-01-06"))
    assert "scheduled:true, start on:oofStart, end on:oofEnd" in bridge.scripts[0]
    assert 'autoreply message:"Ledig"' in bridge.scripts[0]


def test_iso_dates_in_all_detail_scripts(fake):
    bridge = fake("")
    for coro in [server_mac.read_email(entry_id="1"), server_mac.get_event("1"),
                 server_mac.get_task("1"), server_mac.list_tasks()]:
        run(coro)
    for script in bridge.scripts:
        assert "«class isot»" in script
        assert " as string\n" not in script.replace("«class isot» as string", "")


def test_list_emails_newest_first_and_unescaped(fake):
    recs = RECORD_DELIM.join([
        DELIM.join(["99733", "F&#246;ljer upp", "a@b.se", "A", "", "true", "0"]),
        DELIM.join(["99800", "missing value", "a@b.se", "A", "", "true", "0"]),
        DELIM.join(["99700", "Gammal", "a@b.se", "A", "2026-01-01T10:00:00", "true", "0"]),
    ]) + RECORD_DELIM
    fake(recs)
    result = json.loads(run(server_mac.list_emails(folder="drafts", count=5)))
    assert [r["entry_id"] for r in result] == ["99700", "99800", "99733"]
    assert result[2]["subject"] == "Följer upp"
    assert result[1]["subject"] == "(no subject)"


def test_new_reply_draft_without_received_date_survives_count_limit(fake):
    # Outlook's native reply drafts have a modification date but no received date.
    older = msg("47", "Earlier draft")
    reply = DELIM.join(["48", "SV: Kurs", "", "", "", "true", "0", "2026-12-11T11:00:00"])
    fake(RECORD_DELIM.join([older, reply]) + RECORD_DELIM)
    result = json.loads(run(server_mac.list_emails(folder="utkast", account="Work", count=1)))
    assert [row["entry_id"] for row in result] == ["48"]
    assert result[0]["received_time"] == ""
    assert result[0]["modified_time"] == "2026-12-11T11:00:00"
