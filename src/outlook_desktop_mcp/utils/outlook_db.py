"""Read-only message lookups in Outlook for Mac's own database.

An AppleScript `whose` filter makes Outlook load every message of the
folder, about 20 a second, and keep them in memory: on an Inbox of 103 000
messages it ran for over ten minutes and grew Outlook past 40 GB. Outlook's
SQLite database (Outlook.sqlite in the profile) indexes the same messages:
record ID (the AppleScript `id`), folder, received time (UTC epoch seconds),
read and flag state, subject without its "RE:" prefix, sender, and the start
of the body. It answers for the whole folder in well under a second.

The database is opened read-only. Its schema is Outlook's own and can
change, so every failure returns None and the caller falls back to
AppleScript. Each profile has its own database, and Outlook runs one of
them: a result also names an anchor message (the folder's newest), which
the caller must confirm through AppleScript before trusting the IDs.
"""
import logging
import os
import sqlite3
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import NamedTuple
from urllib.parse import quote

logger = logging.getLogger("outlook_desktop_mcp.outlook_db")

PROFILES = (Path.home() / "Library" / "Group Containers" / "UBF8T346G9.Office"
            / "Outlook" / "Outlook 15 Profiles")

# Record_FlagStatus values, as AppleScript's `todo flag` reports them.
FLAGGED, FLAG_COMPLETED = 1, 2


@dataclass
class MessageFilter:
    unread_only: bool = False
    start: datetime | None = None  # local time, as parse_iso returns it
    end: datetime | None = None
    text: str = ""
    text_in_body: bool = False  # also match the start of the body
    flag_states: tuple[int, ...] = ()
    sender: str = ""


class Result(NamedTuple):
    ids: list[int]
    # The folder's newest message: its ID and local received time as
    # AppleScript's ISO coercion writes it. Outlook must report the same
    # for this ID, or the database belongs to another profile.
    anchor_id: int
    anchor_time: str


def candidates() -> list[Path]:
    """The Outlook.sqlite files that may belong to the running profile.

    OUTLOOK_MCP_DB names the one file to use; "off" uses none. Otherwise
    every profile's database, "Main Profile" (Outlook's default) first: the
    caller keeps the first one whose anchor Outlook confirms.
    """
    override = os.environ.get("OUTLOOK_MCP_DB")
    if override is not None:
        path = Path(override).expanduser()
        return [path] if override.strip() not in ("", "off") and path.is_file() else []
    try:
        found = sorted(p for p in PROFILES.iterdir() if (p / "Data" / "Outlook.sqlite").is_file())
    except OSError:
        return []
    found.sort(key=lambda p: p.name != "Main Profile")
    return [p / "Data" / "Outlook.sqlite" for p in found]


def _ci_contains(haystack, needle) -> bool:
    # SQLite's LIKE and lower() fold ASCII only; "Ö" must match "ö".
    return haystack is not None and needle.casefold() in str(haystack).casefold()


def message_ids(db: Path, folder_id: int, folder_total: int, flt: MessageFilter,
                limit: int) -> Result | None:
    """IDs of the folder's messages matching `flt`, newest first, with the
    anchor to confirm them by.

    folder_total is the folder's message count from AppleScript: when the
    database disagrees by more than 1 %, it is not the profile Outlook is
    using (or is out of date) and None is returned. A matching count does not
    prove the profile; the anchor does.
    """
    try:
        con = sqlite3.connect(f"file:{quote(str(db))}?mode=ro", uri=True, timeout=5)
    except sqlite3.Error as e:
        logger.warning("Cannot open Outlook's database %s: %s", db, e)
        return None
    try:
        con.create_function("ci_contains", 2, _ci_contains, deterministic=True)
        (n,) = con.execute("SELECT count(*) FROM Mail WHERE Record_FolderID = ?",
                           (folder_id,)).fetchone()
        if abs(n - folder_total) > max(100, folder_total // 100):
            logger.warning("Outlook's database has %s messages in folder %s, AppleScript %s; "
                           "not using it", n, folder_id, folder_total)
            return None
        anchor = con.execute(
            "SELECT Record_RecordID, Message_TimeReceived FROM Mail WHERE Record_FolderID = ? "
            "AND coalesce(Message_Hidden, 0) = 0 AND Message_TimeReceived IS NOT NULL "
            "ORDER BY Message_TimeReceived DESC, Record_RecordID DESC LIMIT 1", (folder_id,)).fetchone()
        if anchor is None:
            return None
        where = ["Record_FolderID = ?", "coalesce(Message_Hidden, 0) = 0"]
        args: list = [folder_id]
        if flt.unread_only:
            where.append("coalesce(Message_ReadFlag, 0) = 0")
        if flt.start is not None:
            where.append("Message_TimeReceived >= ?")
            args.append(int(flt.start.timestamp()))
        if flt.end is not None:
            where.append("Message_TimeReceived <= ?")
            args.append(int(flt.end.timestamp()))
        if flt.text:
            cols = ["Message_NormalizedSubject"] + (["Message_Preview"] if flt.text_in_body else [])
            where.append("(" + " OR ".join(f"ci_contains({c}, ?)" for c in cols) + ")")
            args += [flt.text] * len(cols)
        if flt.flag_states:
            where.append(f"Record_FlagStatus IN ({', '.join('?' * len(flt.flag_states))})")
            args += list(flt.flag_states)
        if flt.sender:
            where.append("(ci_contains(Message_SenderList, ?) OR ci_contains(Message_SenderAddressList, ?))")
            args += [flt.sender, flt.sender]
        sql = (f"SELECT Record_RecordID FROM Mail WHERE {' AND '.join(where)} "
               "ORDER BY Message_TimeReceived DESC, Record_RecordID DESC LIMIT ?")
        ids = [row[0] for row in con.execute(sql, (*args, limit))]
        anchor_time = datetime.fromtimestamp(anchor[1]).isoformat(timespec="seconds")
        return Result(ids, anchor[0], anchor_time)
    except sqlite3.Error as e:
        logger.warning("Query of Outlook's database failed, using AppleScript: %s", e)
        return None
    finally:
        con.close()
