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
# Folder_SpecialFolderType values: an account's mail root (Folder_ParentID
# -2), Deleted Items and Junk Email, the same in every account.
MAIL_ROOT, DELETED_ITEMS, JUNK_EMAIL = 99, 9, 12


@dataclass
class MessageFilter:
    unread_only: bool = False
    start: datetime | None = None  # local time, as parse_iso returns it
    end: datetime | None = None
    text: str = ""
    text_in_body: bool = False  # also match the start of the body
    flag_states: tuple[int, ...] = ()
    sender: str = ""
    # Only the database knows these; AppleScript cannot filter on them.
    has_attachments: bool = False
    mentions_me: bool = False
    category: str = ""
    has_reminder: bool = False

    def needs_database(self) -> bool:
        return (self.has_attachments or self.mentions_me or self.has_reminder
                or bool(self.category.strip()))


@dataclass
class Scope:
    """The folders a query covers: one folder, or every folder below the
    given account root folders, and with all_mail_roots below every mail
    root in the database (an account AppleScript does not list keeps its
    mail there too). exclude_trash leaves out Deleted Items and Junk Email."""
    folder_id: int | None = None
    roots: tuple[int, ...] = ()
    all_mail_roots: bool = False
    exclude_trash: bool = False


class Result(NamedTuple):
    ids: list[int]
    # A message in the scope (its newest): ID, local received time as
    # AppleScript's ISO coercion writes it, and folder. Outlook must report
    # the same for this ID, or the database belongs to another profile.
    anchor_id: int
    anchor_time: str
    anchor_folder: int
    folders: dict[int, int] | None = None  # message ID -> folder ID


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


def _ci_equals(a, b) -> bool:
    return a is not None and b is not None and str(a).casefold() == str(b).casefold()


def _connect(db: Path) -> sqlite3.Connection | None:
    try:
        con = sqlite3.connect(f"file:{quote(str(db))}?mode=ro", uri=True, timeout=5)
    except sqlite3.Error as e:
        logger.warning("Cannot open Outlook's database %s: %s", db, e)
        return None
    con.create_function("ci_contains", 2, _ci_contains, deterministic=True)
    con.create_function("ci_equals", 2, _ci_equals, deterministic=True)
    return con


def _scope_sql(scope: Scope) -> tuple[str, str, list]:
    """(WITH prefix, WHERE clause on Mail, their arguments in order)."""
    if scope.folder_id is not None:
        return "", "Record_FolderID = ?", [scope.folder_id]
    seeds = []
    if scope.roots:
        seeds.append(f"Record_RecordID IN ({', '.join('?' * len(scope.roots))})")
    if scope.all_mail_roots:
        seeds.append(f"(Folder_ParentID = -2 AND Folder_SpecialFolderType = {MAIL_ROOT})")
    skip = (f" WHERE coalesce(f.Folder_SpecialFolderType, 0) NOT IN ({DELETED_ITEMS}, {JUNK_EMAIL})"
            if scope.exclude_trash else "")
    cte = (f"WITH RECURSIVE scope_folders(id) AS (SELECT Record_RecordID FROM Folders "
           f"WHERE {' OR '.join(seeds) or '0'} UNION SELECT f.Record_RecordID FROM Folders f "
           f"JOIN scope_folders s ON f.Folder_ParentID = s.id{skip}) ")
    return cte, "Record_FolderID IN (SELECT id FROM scope_folders)", list(scope.roots)


def _filter_sql(flt: MessageFilter) -> tuple[list[str], list]:
    where, args = ["coalesce(Message_Hidden, 0) = 0"], []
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
    if flt.has_attachments:
        where.append("coalesce(Message_HasAttachment, 0) = 1")
    if flt.mentions_me:
        where.append("coalesce(Message_MentionedMe, 0) = 1")
    if flt.has_reminder:
        where.append("coalesce(Record_HasReminder, 0) = 1")
    if flt.category.strip():
        where.append("Record_RecordID IN (SELECT mc.Record_RecordID FROM Mail_Categories mc "
                     "JOIN Categories c ON c.Record_RecordID = mc.Category_RecordID "
                     "WHERE ci_equals(c.Category_Name, ?))")
        args.append(flt.category.strip())
    return where, args


def _local_iso(epoch: int) -> str:
    return datetime.fromtimestamp(epoch).isoformat(timespec="seconds")


def _anchor(con, scope: Scope) -> tuple[int, str, int] | None:
    cte, clause, args = _scope_sql(scope)
    row = con.execute(
        f"{cte}SELECT Record_RecordID, Message_TimeReceived, Record_FolderID FROM Mail "
        f"WHERE {clause} AND coalesce(Message_Hidden, 0) = 0 AND Message_TimeReceived IS NOT NULL "
        "ORDER BY Message_TimeReceived DESC, Record_RecordID DESC LIMIT 1", args).fetchone()
    return None if row is None else (row[0], _local_iso(row[1]), row[2])


def _run(db: Path, what: str, query):
    """Run `query(con)` on a read-only connection; None on any failure."""
    con = _connect(db)
    if con is None:
        return None
    try:
        return query(con)
    except sqlite3.Error as e:
        logger.warning("%s in Outlook's database failed: %s", what, e)
        return None
    finally:
        con.close()


def search(db: Path, scope: Scope, flt: MessageFilter, limit: int) -> Result | None:
    """Messages in `scope` matching `flt`, newest first, with their folders."""
    def query(con):
        anchor = _anchor(con, scope)
        if anchor is None:
            return None
        cte, clause, scope_args = _scope_sql(scope)
        where, args = _filter_sql(flt)
        rows = con.execute(
            f"{cte}SELECT Record_RecordID, Record_FolderID FROM Mail WHERE {clause} AND "
            f"{' AND '.join(where)} ORDER BY Message_TimeReceived DESC, Record_RecordID DESC LIMIT ?",
            (*scope_args, *args, limit)).fetchall()
        return Result([r[0] for r in rows], *anchor, {r[0]: r[1] for r in rows})
    return _run(db, "Search", query)


def message_ids(db: Path, folder_id: int, folder_total: int, flt: MessageFilter,
                limit: int) -> Result | None:
    """IDs of one folder's messages matching `flt`, newest first, with the
    anchor to confirm them by.

    folder_total is the folder's message count from AppleScript: when the
    database disagrees by more than 1 %, it is not the profile Outlook is
    using (or is out of date) and None is returned. A matching count does not
    prove the profile; the anchor does.
    """
    def query(con):
        (n,) = con.execute("SELECT count(*) FROM Mail WHERE Record_FolderID = ?",
                           (folder_id,)).fetchone()
        if abs(n - folder_total) > max(100, folder_total // 100):
            logger.warning("Outlook's database has %s messages in folder %s, AppleScript %s; "
                           "not using it", n, folder_id, folder_total)
            return None
        return True
    if _run(db, "Count", query) is None:
        return None
    return search(db, Scope(folder_id=folder_id), flt, limit)


def thread(db: Path, message_id: int, scope: Scope, limit: int) -> Result | None:
    """The conversation of `message_id` within `scope`, oldest first. The
    anchor is the message itself. Its folders are in Result.folders."""
    def query(con):
        row = con.execute("SELECT Conversation_ConversationID, Message_TimeReceived, Record_FolderID "
                          "FROM Mail WHERE Record_RecordID = ?", (message_id,)).fetchone()
        if row is None or row[1] is None:
            return None
        anchor = (message_id, _local_iso(row[1]), row[2])
        if row[0] is None:
            return Result([message_id], *anchor, {message_id: row[2]})
        cte, clause, scope_args = _scope_sql(scope)
        rows = con.execute(
            f"{cte}SELECT Record_RecordID, Record_FolderID FROM Mail WHERE {clause} AND "
            "Conversation_ConversationID = ? AND coalesce(Message_Hidden, 0) = 0 "
            "ORDER BY Message_TimeReceived ASC, Record_RecordID ASC LIMIT ?",
            (*scope_args, row[0], limit)).fetchall()
        return Result([r[0] for r in rows], *anchor, {r[0]: r[1] for r in rows})
    return _run(db, "Thread lookup", query)


class Stats(NamedTuple):
    total: int
    size_bytes: int
    senders: list[dict]
    anchor_id: int
    anchor_time: str
    anchor_folder: int


def sender_stats(db: Path, scope: Scope, flt: MessageFilter, limit: int) -> Stats | None:
    """Who sent the messages in `scope` matching `flt`: the senders with the
    most messages first, with unread, attachment and size totals."""
    def query(con):
        anchor = _anchor(con, scope)
        if anchor is None:
            return None
        cte, clause, scope_args = _scope_sql(scope)
        where, args = _filter_sql(flt)
        base = f"FROM Mail WHERE {clause} AND {' AND '.join(where)}"
        total, size = con.execute(f"{cte}SELECT count(*), coalesce(sum(Message_Size), 0) {base}",
                                  (*scope_args, *args)).fetchone()
        # With a single max() aggregate, SQLite takes the bare columns (name,
        # ID) from the row holding the maximum: the newest message.
        rows = con.execute(
            f"{cte}SELECT lower(coalesce(Message_SenderAddressList, '')) AS addr, count(*), "
            "sum(coalesce(Message_ReadFlag, 0) = 0), sum(coalesce(Message_HasAttachment, 0) = 1), "
            "coalesce(sum(Message_Size), 0), min(Message_TimeReceived), max(Message_TimeReceived), "
            f"Message_SenderList, Record_RecordID {base} GROUP BY addr "
            "ORDER BY count(*) DESC, max(Message_TimeReceived) DESC LIMIT ?",
            (*scope_args, *args, limit)).fetchall()
        senders = [{
            "sender": addr, "sender_name": name or "", "messages": n, "unread": unread or 0,
            "with_attachments": attach or 0, "size_mb": round((size_b or 0) / 1_048_576, 1),
            "oldest": _local_iso(oldest) if oldest else None,
            "newest": _local_iso(newest) if newest else None,
            "newest_entry_id": str(mid),
        } for addr, n, unread, attach, size_b, oldest, newest, name, mid in rows]
        return Stats(total, size, senders, *anchor)
    return _run(db, "Statistics", query)


def folder_paths(db: Path, folder_ids) -> dict[int, tuple[int, str, str]]:
    """folder ID -> (root folder ID, "Parent/Child" path below the root, the
    root's account name from the database, or "")."""
    def query(con):
        out, rows = {}, {}

        def row(fid):
            if fid not in rows:
                rows[fid] = con.execute("SELECT Folder_Name, Folder_ParentID, Record_AccountUID "
                                        "FROM Folders WHERE Record_RecordID = ?", (fid,)).fetchone()
            return rows[fid]
        for fid in set(folder_ids):
            path, cur = [], fid
            for _ in range(50):
                r = row(cur)
                if r is None:
                    break
                if r[1] == -2:  # an account's root folder
                    out[fid] = (cur, "/".join(reversed(path)), _account_name(con, r[2]))
                    break
                path.append(r[0] or "")
                cur = r[1]
        return out
    return _run(db, "Folder lookup", query) or {}


def _account_name(con, account_uid) -> str:
    # A mail account's UID is (14 << 32) | its AccountsMail record ID.
    if not account_uid or account_uid >> 32 != 14:
        return ""
    try:
        row = con.execute("SELECT Account_Name, Account_EmailAddress FROM AccountsMail "
                          "WHERE Record_RecordID = ?", (account_uid & 0xFFFFFFFF,)).fetchone()
    except sqlite3.Error:
        return ""
    return (row[0] or row[1] or "") if row else ""
