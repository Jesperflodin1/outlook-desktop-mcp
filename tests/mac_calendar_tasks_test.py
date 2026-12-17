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
    bridge = fake("", "1" + DELIM + "15" + RECORD_DELIM + "9" + DELIM + "60" + RECORD_DELIM, task + old_task)
    result = json.loads(run(server_mac.list_reminders(days=3)))
    assert [(r["type"], r["entry_id"]) for r in result["reminders"]] == [
        ("task", "5"), ("event", "1"), ("event", "3")]
    assert "reminder time > 10080" in bridge.scripts[0]
    assert "repeat with eidRef in {1, 2, 9}" in bridge.scripts[1]
    assert "need Outlook's database" in result["note"]  # the tests run without it


def test_an_event_reminder_weeks_ahead_is_found(fake, monkeypatch):
    # Starts in 20 days, reminder 19 days before: due tomorrow.
    now = datetime.now().replace(microsecond=0)
    start = (now + timedelta(days=20)).isoformat()
    windows = []

    async def events(ws, we, count, *args, **kw):
        windows.append((ws, we))
        return [{"entry_id": "4", "subject": "Kongress", "start": start}] if ws <= now + timedelta(days=20) <= we else []
    monkeypatch.setattr(server_mac, "_collect_events", events)
    offset = 19 * 24 * 60
    past = (now - timedelta(days=60)).isoformat()
    fake(DELIM.join([str(offset), "false", start]) + RECORD_DELIM
         + DELIM.join(["40000", "false", past]) + RECORD_DELIM,  # long over: no window
         "4" + DELIM + str(offset) + RECORD_DELIM, "")
    result = json.loads(run(server_mac.list_reminders(days=7)))
    assert [(r["entry_id"], r["reminder_at"]) for r in result["reminders"]] == [
        ("4", (now + timedelta(days=1)).isoformat())]
    assert len(windows) == 2 and windows[1][0] - windows[0][0] == timedelta(days=19)


def test_event_reminder_windows_are_merged_and_series_always_count(fake):
    now = datetime(2026, 12, 18, 9, 0)
    until = now + timedelta(days=7)
    fake(DELIM.join(["11520", "true", "2020-01-06T09:00:00"]) + RECORD_DELIM  # 8 days, a series
         + DELIM.join(["30000", "true", "2021-01-01T09:00:00"]) + RECORD_DELIM)
    notes = []
    windows = run(server_mac._event_reminder_windows(now, until, notes))
    # The 8-day window overlaps the first one, which looks 7 days further.
    assert windows == [(now, until + timedelta(days=8)),
                       (now + timedelta(minutes=30000), until + timedelta(minutes=30000))]
    assert not notes


def test_event_reminder_windows_report_a_failed_lookup(monkeypatch):
    class Failing:
        async def run(self, script, timeout=None):
            raise RuntimeError("boom")
    monkeypatch.setattr(server_mac, "bridge", Failing())
    notes = []
    now = datetime(2026, 12, 18, 9, 0)
    assert run(server_mac._event_reminder_windows(now, now + timedelta(days=7), notes)) == [
        (now, now + timedelta(days=14))]
    assert "could not be checked" in notes[0]


def test_email_reminders_are_filtered_by_time_before_any_cap(fake, monkeypatch):
    from types import SimpleNamespace
    now = datetime.now().replace(microsecond=0)
    calls = []

    async def from_db(query, scope, flt, limit):
        calls.append((flt, limit))
        return object(), SimpleNamespace(ids=list(range(1, 302)))

    async def no_events(*args, **kw):
        return []
    monkeypatch.setattr(server_mac, "_collect_events", no_events)
    monkeypatch.setattr(server_mac.outlook_db, "candidates", lambda: ["db"])
    monkeypatch.setattr(server_mac, "_from_database", from_db)
    monkeypatch.setattr(server_mac, "MAX_EMAIL_REMINDERS", 300)
    due = (now + timedelta(hours=5)).isoformat()
    bridge = fake("", "", DELIM.join(["7", "Faktura", due, ""]) + RECORD_DELIM, "")
    result = json.loads(run(server_mac.list_reminders(days=2)))
    assert calls[0][1] == 301 and calls[0][0].has_reminder
    # Oldest emails are still read, in batches, and the time is compared in Outlook.
    batches = [s for s in bridge.scripts if "repeat with midRef in" in s]
    assert len(batches) == 2 and "{1, 2, 3," in batches[0] and "300}" in batches[1]
    assert "301" not in batches[1]
    assert "mremDate ≥ remFrom and mremDate ≤ remUntil" in batches[0]
    assert [(r["type"], r["entry_id"]) for r in result["reminders"]] == [("email", "7")]
    assert "Only the 300 most recently received" in result["note"]


def test_reminder_lookup_asks_outlook_only_for_events_with_reminders():
    start = datetime(2026, 12, 18, 9, 0)
    fast, legacy = server_mac._event_scripts(start, start + timedelta(days=7), 1500, reminders_only=True)
    assert "is recurring is false and has reminder is true)" in fast
    assert "is recurring is true and start time ≤ rangeEnd and has reminder is true)" in fast
    # Every modified occurrence is still listed, so none is replaced by its series.
    assert "(every calendar event whose is occurrence is true)" in fast
    assert "(calendar events whose has reminder is true)" in legacy
    plain, plain_legacy = server_mac._event_scripts(start, start + timedelta(days=7), 1500)
    assert "has reminder" not in plain and "has reminder" not in plain_legacy


@pytest.mark.parametrize("full_above,calls,found,noted", [
    (timedelta(days=2), 7, 12, False),  # 8 days, 2×4, 4×2 days: these hold 3 each
    (timedelta(0), 15, 40, True),       # always full: split down to single days
])
def test_a_full_calendar_window_is_split(monkeypatch, full_above, calls, found, noted):
    start = datetime(2026, 12, 18)
    windows = []
    monkeypatch.setattr(server_mac, "_EVENT_FETCH", 5)

    async def events(ws, we, count, *args, reminders_only=False, **kw):
        assert reminders_only and count == 5
        windows.append((ws, we))
        n = count if we - ws > full_above else 3
        return [{"entry_id": f"{ws.isoformat()}-{i}", "start": ws.isoformat()} for i in range(n)]
    monkeypatch.setattr(server_mac, "_collect_events", events)
    notes = []
    result = run(server_mac._events_with_reminders(start, start + timedelta(days=8), notes))
    assert windows[0] == (start, start + timedelta(days=8))
    assert len(windows) == calls and len(result) == found
    assert (notes == ["Some event reminders may be missing: one day has too many events with reminders."]) == noted
