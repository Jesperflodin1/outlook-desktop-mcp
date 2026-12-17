"""Tests for recurring events, update_task and reminders on macOS
(no Outlook required)."""
import asyncio
import json
from datetime import datetime, timedelta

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


# --- recurring events -------------------------------------------------------------

def rec(**kw):
    args = dict(recurrence="weekly", interval=1, days="", until="", count=0)
    args.update(kw)
    return server_mac._recurrence_lines("newEvt", "2026-12-21 09:00", args["recurrence"], args["interval"],
                                        args["days"], args["until"], args["count"])


def test_weekly_on_given_days_until_a_date():
    prelude, lines, text = rec(days="mon, ons", until="2027-03-31")
    assert "set day of recStart to 21" in prelude and "set time of recStart to 0" in prelude
    assert "set day of recUntil to 31" in prelude
    assert ("set recurrence of newEvt to {recurrence type:weekly, days of week:{monday:true, tuesday:false, "
            "wednesday:true, thursday:false, friday:false, saturday:false, sunday:false}, occurrence interval:1, "
            "start date:recStart, end date:{end type:end date type, data:recUntil}}") in lines
    assert text == "every week on monday, wednesday until 2027-03-31"


@pytest.mark.parametrize("kw,snippet,text", [
    ({"recurrence": "daily", "interval": 2, "count": 10}, "recurrence type:daily",
     "every 2 days, 10 times"),
    ({"recurrence": "weekdays"}, "friday:true, saturday:false", "every week on monday, tuesday, wednesday, thursday, friday, no end"),
    ({"recurrence": "weekly"}, "monday:true, tuesday:false", "every week on monday, no end"),  # the start's day
    ({"recurrence": "monthly"}, "recurrence type:absolute monthly, day of month:21", "every month on day 21, no end"),
    ({"recurrence": "yearly"}, "day of month:21, month number:12", "every year on 21 December, no end"),
])
def test_patterns(kw, snippet, text):
    _, lines, description = rec(**kw)
    assert snippet in lines and description == text


@pytest.mark.parametrize("kw,error", [
    ({"recurrence": "hourly"}, "recurrence must be"),
    ({"interval": 0}, "1 to 99"),
    ({"days": "mon, funday"}, "Unknown day"),
    ({"until": "2027-01-01", "count": 3}, "not both"),
    ({"until": "2026-01-01"}, "before start"),
    ({"count": 5000}, "1 to 999"),
])
def test_recurrence_errors(kw, error):
    with pytest.raises(ValueError, match=error):
        rec(**kw)


def test_create_event_sets_recurrence_after_creating_it(fake):
    bridge = fake(DELIM.join(["44", "Rond", "2026-12-21T09:00:00", "2026-12-21T10:00:00"]))
    result = json.loads(run(server_mac.create_event("Rond", "2026-12-21 09:00", "2026-12-21 10:00",
                                                    recurrence="weekdays", recurrence_count=20)))
    script = bridge.scripts[0]
    assert script.startswith("set recStart to current date")
    assert script.index("make new calendar event") < script.index("set recurrence of newEvt")
    assert "end type:end numbered type, data:20" in script and result["recurrence"].endswith("20 times")


def test_create_meeting_sets_recurrence_before_sending(fake):
    bridge = fake("45")
    run(server_mac.create_meeting("Möte", "2026-12-21 09:00", "2026-12-21 10:00", "a@b.se",
                                  recurrence="monthly"))
    script = bridge.scripts[0]
    assert script.index("set recurrence of newEvt") < script.index("send meeting newEvt")


def test_no_recurrence_by_default(fake):
    bridge = fake(DELIM.join(["44", "S", "a", "b"]))
    run(server_mac.create_event("S", "2026-12-21 09:00", "2026-12-21 10:00"))
    assert "recurrence" not in bridge.scripts[0]


# --- tasks --------------------------------------------------------------------------

def test_update_task(fake):
    bridge = fake(DELIM.join(["Ny rubrik", "2026-12-24T00:00:00", "2026-12-23T09:00:00"]))
    result = json.loads(run(server_mac.update_task("7", subject="Ny rubrik", due_date="2026-12-24",
                                                   reminder="2026-12-23 09:00", importance="high")))
    script = bridge.scripts[0]
    assert "set due date of t to todoDueDate" in script and "set reminder date time of t to todoReminder" in script
    assert 'set name of t to "Ny rubrik"' in script and "set priority of t to priority high" in script
    assert result["reminder"] == "2026-12-23T09:00:00"


def test_update_task_clears_and_validates(fake):
    bridge = fake(DELIM.join(["T", "", ""]))
    run(server_mac.update_task("7", due_date="clear", reminder="clear"))
    assert "set due date of t to missing value" in bridge.scripts[0]
    assert "set reminder date time of t to missing value" in bridge.scripts[0]
    assert "Nothing to change" in run(server_mac.update_task("7"))
    assert "importance" in run(server_mac.update_task("7", importance="urgent"))
    assert "Invalid" in run(server_mac.update_task("7", due_date="nästa vecka"))


def test_create_task_with_start_and_reminder(fake):
    bridge = fake("12" + DELIM + "T")
    run(server_mac.create_task("T", start_date="2026-12-20", reminder="2026-12-22 08:30"))
    script = bridge.scripts[0]
    assert "set start date of newTask to todoStartDate" in script
    assert "set reminder date time of newTask to todoReminder" in script
    assert "set time of todoReminder to 30600" in script


def test_get_task_reports_the_reminder(fake):
    fake(DELIM.join(["7", "T", "", "not completed", "priority normal", "", "2026-12-23T09:00:00", "notes"]))
    assert json.loads(run(server_mac.get_task("7")))["reminder"] == "2026-12-23T09:00:00"


# --- reminders ------------------------------------------------------------------------

@pytest.mark.parametrize("kwargs,snippets", [
    ({"item_type": "task", "at": "2026-12-23 09:00"}, ["set x to task id 7", "set reminder date time of x to remAt"]),
    ({"item_type": "email", "at": "2026-12-23 09:00"},
     ["set x to message id 7", "if (todo flag of x) = not flagged then set todo flag of x to not completed"]),
    ({"item_type": "event", "minutes_before": 30}, ["set reminder time of x to 30", "set has reminder of x to true"]),
    ({"item_type": "event", "at": "2026-12-23 09:00"}, ["set remMinutes to ((start time of x) - remAt) div 60"]),
    ({"item_type": "event", "clear": True}, ["set has reminder of x to false"]),
    ({"item_type": "task", "clear": True}, ["set reminder date time of x to missing value"]),
])
def test_set_reminder(fake, kwargs, snippets):
    bridge = fake("Rubrik" + DELIM + "none")
    result = json.loads(run(server_mac.set_reminder("7", **kwargs)))
    for snippet in snippets:
        assert snippet in bridge.scripts[0]
    assert result["subject"] == "Rubrik" and result["reminder"] is None


def test_set_reminder_validation(fake):
    fake("")
    assert "item_type" in run(server_mac.set_reminder("7", "contact", at="2026-12-23 09:00"))
    assert "Give at" in run(server_mac.set_reminder("7", "task"))
    assert "Give minutes_before" in run(server_mac.set_reminder("7", "event"))


def test_list_reminders(fake, monkeypatch):
    now = datetime.now().replace(microsecond=0)
    soon = (now + timedelta(hours=2)).isoformat()

    async def events(start, end, count, *args, **kw):
        return [{"entry_id": "1", "subject": "Rond", "start": (now + timedelta(hours=3)).isoformat()},
                {"entry_id": "2", "subject": "Utan påminnelse", "start": soon},
                {"entry_id": "3", "subject": "Serie", "start": (now + timedelta(days=1)).isoformat(),
                 "series_id": "9"}]
    monkeypatch.setattr(server_mac, "_collect_events", events)
    task = DELIM.join(["5", "Ring", (now + timedelta(hours=1)).isoformat(), ""]) + RECORD_DELIM
    old_task = DELIM.join(["6", "Gammal", (now - timedelta(days=1)).isoformat(), ""]) + RECORD_DELIM
    bridge = fake("1" + DELIM + "15" + RECORD_DELIM + "9" + DELIM + "60" + RECORD_DELIM, task + old_task)
    result = json.loads(run(server_mac.list_reminders(days=3)))
    assert [(r["type"], r["entry_id"]) for r in result["reminders"]] == [
        ("task", "5"), ("event", "1"), ("event", "3")]
    assert "repeat with eidRef in {1, 2, 9}" in bridge.scripts[0]
    assert "need Outlook's database" in result["note"]  # the tests run without it
