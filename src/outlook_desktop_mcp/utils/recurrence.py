"""Expand recurring Outlook for Mac calendar series into occurrences.

Outlook's AppleScript `calendar events` holds one item per series (the
master, `is recurring` = true) whose start time is the FIRST occurrence, plus
one item per modified occurrence (`is occurrence` = true, `recurrence id` =
the original start). A date-range filter on start time therefore misses every
later occurrence of a weekly meeting.

`get occurrence of` can return single occurrences, but per Outlook's
dictionary it turns the occurrence into an exception item, so it is not safe
to call while merely reading. Instead the series' rule is read from its
`icalendar data` (RRULE, EXDATE) and expanded here with dateutil.

All datetimes are naive local time, the same as AppleScript's
`«class isot»` output. A series defined in another time zone may be off by
an hour around daylight-saving changes.
"""
from __future__ import annotations

import re
from datetime import date, datetime, timedelta, timezone

from dateutil.rrule import rrulestr


def unfold(ical: str) -> list[str]:
    """Unfold iCalendar content lines (RFC 5545 section 3.1)."""
    lines: list[str] = []
    for raw in ical.replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        if raw[:1] in (" ", "\t") and lines:
            lines[-1] += raw[1:]
        else:
            lines.append(raw)
    return lines


def _master_lines(ical: str) -> list[str]:
    """Content lines of the first VEVENT without a RECURRENCE-ID."""
    block: list[str] = []
    inside = False
    for line in unfold(ical):
        upper = line.upper()
        if upper.startswith("BEGIN:VEVENT"):
            inside, block = True, []
            continue
        if upper.startswith("END:VEVENT") and inside:
            if not any(b.upper().startswith("RECURRENCE-ID") for b in block):
                return block
            inside = False
            continue
        if inside:
            block.append(line)
    return []


def _parse_ical_dt(value: str) -> datetime | None:
    value = value.strip()
    for fmt in ("%Y%m%dT%H%M%SZ", "%Y%m%dT%H%M%S", "%Y%m%d"):
        try:
            dt = datetime.strptime(value, fmt)
        except ValueError:
            continue
        if value.endswith("Z"):
            dt = dt.replace(tzinfo=timezone.utc).astimezone().replace(tzinfo=None)
        return dt
    return None


def _local_until(rule: str) -> str:
    """Make a UTC UNTIL naive local, as dateutil wants with a naive DTSTART."""
    def fix(match: re.Match) -> str:
        dt = _parse_ical_dt(match.group(1))
        return "UNTIL=" + dt.strftime("%Y%m%dT%H%M%S") if dt else match.group(0)
    return re.sub(r"UNTIL=(\d{8}T\d{6}Z)", fix, rule)


def series_rules(ical: str) -> tuple[list[str], set[date]]:
    """Return (RRULE values, EXDATE dates) of the series master."""
    rules: list[str] = []
    exdates: set[date] = set()
    for line in _master_lines(ical):
        name, _, value = line.partition(":")
        key = name.split(";", 1)[0].upper()
        if key == "RRULE" and value:
            rules.append(_local_until(value.strip()))
        elif key == "EXDATE":
            for part in value.split(","):
                dt = _parse_ical_dt(part)
                if dt:
                    exdates.add(dt.date())
    return rules, exdates


def expand_series(
    first_start: datetime,
    first_end: datetime,
    ical: str,
    range_start: datetime,
    range_end: datetime,
    skip_dates: set[date] | None = None,
    limit: int = 500,
) -> list[tuple[datetime, datetime]]:
    """Occurrences of one series that start within [range_start, range_end].

    skip_dates holds the original dates of occurrences that exist as their
    own (modified) items, so they are not returned twice. Deleted occurrences
    (EXDATE) are left out. Matching is by date, which is robust to the
    time-zone notation of EXDATE/RECURRENCE-ID values.
    """
    rules, exdates = series_rules(ical)
    if not rules:
        return []
    duration = first_end - first_start if first_end >= first_start else timedelta(0)
    skip = set(skip_dates or ()) | exdates
    found: dict[datetime, datetime] = {}
    for rule in rules:
        try:
            recurrence = rrulestr("RRULE:" + rule, dtstart=first_start)
        except (ValueError, TypeError):
            continue
        for occurrence in recurrence.between(range_start, range_end, inc=True):
            if occurrence.date() in skip:
                continue
            found[occurrence] = occurrence + duration
            if len(found) >= limit:
                break
    return sorted(found.items())
