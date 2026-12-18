"""Helpers for building and parsing AppleScript safely."""
import html
import re
import secrets
from datetime import datetime

# AppleScript coercion of a date to local ISO 8601 text, e.g.
# "2026-12-16T07:45:00". Unlike `as string`, it does not depend on the
# macOS language or region settings.
ISO = "as «class isot» as string"

_ID_RE = re.compile(r"\d{1,15}")


def validate_id(value, what: str = "entry_id") -> int:
    """Return an Outlook for Mac item ID as an int, or raise ValueError.

    IDs are interpolated into AppleScript source (`message id 123`). Anything
    but plain digits could close the statement and inject other AppleScript,
    including `do shell script`, so every ID must be checked here first.
    """
    text = str(value).strip()
    # AppleScript integers stop at 2^29 - 1; a larger number becomes a real
    # and can never name an Outlook item.
    if not _ID_RE.fullmatch(text) or int(text) > 536870911:
        raise ValueError(
            f"Invalid {what} {value!r}: macOS Outlook IDs are plain numbers. "
            "Use the entry_id returned by a list or search tool."
        )
    return int(text)


def parse_iso(value: str, what: str = "date") -> datetime:
    """Parse an ISO 8601 date or date-time given by the caller."""
    try:
        dt = datetime.fromisoformat(str(value).strip())
    except ValueError:
        raise ValueError(
            f"Invalid {what} {value!r}: use ISO 8601, e.g. 2026-03-01 or "
            "2026-03-01 14:30"
        ) from None
    if dt.tzinfo is not None:
        dt = dt.astimezone().replace(tzinfo=None)
    return dt


def text_to_html(text: str) -> str:
    """Turn plain text into a small HTML fragment with line breaks kept.

    Outlook for Mac's `content` property is HTML for messages, events,
    tasks and notes, so plain text written to it must go through here:
    unconverted, it loses its line breaks and `<` is read as markup.
    """
    escaped = html.escape(text).replace("\r\n", "\n").replace("\r", "\n")
    return "<div>" + escaped.replace("\n", "<br>") + "</div>"


def escape(text: str) -> str:
    """Escape a string for safe embedding inside AppleScript double quotes.

    Handles backslashes, double quotes, and other special characters.
    """
    text = text.replace("\\", "\\\\")
    text = text.replace('"', '\\"')
    text = text.replace("\n", "\\n")
    text = text.replace("\r", "\\r")
    text = text.replace("\t", "\\t")
    return text


def format_date(dt: datetime) -> str:
    """Convert a Python datetime to a locale-independent AppleScript date.

    AppleScript's ``date "..."`` string coercion parses the string according
    to the *system locale*, so handing it an ISO string such as
    ``date "2026-03-22 14:00:00"`` is mis-read on non-US locales. On es_ES,
    for example, AppleScript turns that into 16 September 2027 — the date is
    scrambled while only the time survives.

    To stay locale-independent we build the date by assigning its numeric
    components (which AppleScript never reinterprets) and wrap the whole thing
    in ``run script`` so the result is still a single inline expression that
    can be interpolated everywhere format_date() is used (event properties,
    ``set start time of e to ...``, task due dates, etc.). The day is reset to
    1 before setting year/month to avoid end-of-month rollover (e.g. assigning
    a month while the day is 31).
    """
    inner = (
        "set d to current date\\n"
        "set day of d to 1\\n"
        f"set year of d to {dt.year}\\n"
        f"set month of d to {dt.month}\\n"
        f"set day of d to {dt.day}\\n"
        f"set hours of d to {dt.hour}\\n"
        f"set minutes of d to {dt.minute}\\n"
        f"set seconds of d to {dt.second}\\n"
        "d"
    )
    return f'(run script "{inner}")'


def parse_date(text: str) -> str:
    """Parse an AppleScript date string to ISO 8601 format.

    AppleScript dates look like: "Sunday, March 22, 2026 at 2:00:00 PM"
    or various locale-specific formats. We attempt several common patterns.
    """
    text = text.strip()
    # Remove day name prefix if present (e.g., "Sunday, ")
    text = re.sub(r"^\w+day,\s*", "", text)
    # Remove " at " between date and time
    text = text.replace(" at ", " ")
    # Try common formats
    for fmt in (
        "%B %d, %Y %I:%M:%S %p",   # March 22, 2026 2:00:00 PM
        "%d. %B %Y %H:%M:%S",       # 22. mars 2026 14:00:00 (Norwegian)
        "%Y-%m-%d %H:%M:%S",        # 2026-03-22 14:00:00
        "%d/%m/%Y %H:%M:%S",        # 22/03/2026 14:00:00
        "%m/%d/%Y %H:%M:%S",        # 03/22/2026 14:00:00
    ):
        try:
            dt = datetime.strptime(text, fmt)
            return dt.isoformat()
        except ValueError:
            continue
    # Fallback: return as-is
    return text


def date_component_lines(var: str, dt: datetime) -> str:
    """Build AppleScript that constructs a date in `var` from components.

    Unlike `date "..."` literals, component assignment does not depend on
    the system locale. Day is reset to 1 first so month assignment cannot
    overflow (e.g. current date Aug 31 -> month 2 would roll into March).
    """
    secs = dt.hour * 3600 + dt.minute * 60 + dt.second
    return (
        f"set {var} to current date\n"
        f"set day of {var} to 1\n"
        f"set year of {var} to {dt.year}\n"
        f"set month of {var} to {dt.month}\n"
        f"set day of {var} to {dt.day}\n"
        f"set time of {var} to {secs}"
    )


# Locale-independent AppleScript folder keywords
FOLDER_MAP = {
    "inbox": "inbox",
    "sent": "sent items",
    "sentmail": "sent items",
    "sent items": "sent items",
    "drafts": "drafts",
    "deleted": "deleted items",
    "deleted items": "deleted items",
    "trash": "deleted items",
    "junk": "junk mail",
    "spam": "junk mail",
    "outbox": "outbox",
    # Localized display names of the built-in folders. A name lookup such as
    # mail folder "Inkorg" can match the folder of another account (for
    # example the local "On My Computer" store) instead of the Exchange one,
    # so map these to the locale-independent keywords too.
    # Swedish
    "inkorg": "inbox",
    "skickat": "sent items",
    "skickade objekt": "sent items",
    "utkast": "drafts",
    "borttagna objekt": "deleted items",
    "papperskorg": "deleted items",
    "skräppost": "junk mail",
    "utkorg": "outbox",
    # Norwegian
    "innboks": "inbox",
    "sendte elementer": "sent items",
    "slettede elementer": "deleted items",
    "søppelpost": "junk mail",
    "utboks": "outbox",
    # Danish
    "indbakke": "inbox",
    "sendt post": "sent items",
    "kladder": "drafts",
    "slettet post": "deleted items",
    "uønsket mail": "junk mail",
    "udbakke": "outbox",
    # German
    "posteingang": "inbox",
    "gesendete elemente": "sent items",
    "entwürfe": "drafts",
    "gelöschte elemente": "deleted items",
    "junk-e-mail": "junk mail",
    "postausgang": "outbox",
}


def _segment_ref(segment: str) -> str:
    key = segment.lower().strip()
    if key in FOLDER_MAP:
        return FOLDER_MAP[key]
    return f'mail folder "{escape(segment.strip())}"'


def resolve_folder_ref(folder_name: str) -> str:
    """Map a user-facing folder name to an AppleScript folder reference.

    Returns an AppleScript expression like 'inbox' or 'mail folder "Archive"'.
    Built-in folders use locale-independent keywords; custom folders use name
    lookup. A "Parent/Child" path, as list_folders reports subfolders, is
    resolved level by level, e.g. 'mail folder "Child" of inbox'.
    """
    segments = [s for s in folder_name.split("/") if s.strip()]
    if len(segments) <= 1:
        return _segment_ref(folder_name)
    expr = _segment_ref(segments[0])
    for segment in segments[1:]:
        expr = f'mail folder "{escape(segment.strip())}" of {expr}'
    return expr


# The archive folder has no AppleScript keyword and its display name follows
# the mailbox language, so "archive" tries the common names in turn.
ARCHIVE_ALIASES = {"archive", "archives", "arkiv", "arkivet", "archiv", "arkisto"}
ARCHIVE_NAMES = ["Archive", "Arkiv", "Archiv", "Arkisto"]


def account_lines(var: str, account: str, *, unique: bool = False) -> str:
    """AppleScript lines that set `var` to the mail account (Exchange, IMAP
    or POP) whose email address or name is `account`, ignoring case.
    For writes, require a unique match instead of taking the first one.
    """
    safe = escape(account.strip())
    match = f"            set {var} to acctCand\n"
    if unique:
        match = (f'            if {var} is not missing value then error "Ambiguous account. Use a unique email address from list_accounts."\n'
                 + match)
    else:
        match += "            exit repeat\n"
    return (
        f"set {var} to missing value\n"
        f"    repeat with acctItem in (exchange accounts & imap accounts & pop accounts)\n"
        f"        set acctCand to contents of acctItem\n"
        f'        if (email address of acctCand) is "{safe}" or (name of acctCand) is "{safe}" then\n'
        f"{match}"
        f"        end if\n"
        f"    end repeat\n"
        f'    if {var} is missing value then error "Account not found: {safe}. '
        f'Use list_accounts to see the accounts."'
    )


def _account_folder_lines(var: str, folder_name: str, account: str) -> str:
    """folder_lines limited to one account's folders.

    Built-in names map to that account's own Inbox, Sent Items and so on. A
    custom name is searched through the account's whole folder tree,
    shallowest first, as the application-wide `mail folder "X"` lookup also
    finds nested folders. Later path segments name direct subfolders.
    """
    acct = f"{var}Acct"
    lines = [account_lines(acct, account)]
    key = folder_name.lower().strip().strip("/")
    segments = [s.strip() for s in folder_name.split("/") if s.strip()] or ["inbox"]
    if key in ARCHIVE_ALIASES:
        names = ", ".join(f'"{n}"' for n in ARCHIVE_NAMES)
        lines.append(
            f"set {var} to missing value\n"
            f"    set archiveBest to -1\n"
            f"    repeat with archiveName in {{{names}}}\n"
            f"        repeat with f in (every mail folder of (root folder of {acct}) whose name is (archiveName as text))\n"
            f"            set archiveN to count of messages of f\n"
            f"            if archiveN > archiveBest then\n"
            f"                set archiveBest to archiveN\n"
            f"                set {var} to contents of f\n"
            f"            end if\n"
            f"        end repeat\n"
            f"    end repeat\n"
            f'    if {var} is missing value then error "No archive folder found in account {escape(account.strip())}"'
        )
        segments = []
    elif segments[0].lower() in FOLDER_MAP:
        lines.append(f"set {var} to {FOLDER_MAP[segments[0].lower()]} of {acct}")
    else:
        safe = escape(segments[0])
        lines.append(
            f"set {var} to missing value\n"
            f"    set folderQueue to {{root folder of {acct}}}\n"
            f"    repeat while {var} is missing value and (count of folderQueue) > 0\n"
            f"        set fqParent to item 1 of folderQueue\n"
            f"        set folderQueue to rest of folderQueue\n"
            f"        repeat with fqItem in (mail folders of fqParent)\n"
            f"            set fqRef to contents of fqItem\n"
            f'            if (name of fqRef) is "{safe}" then\n'
            f"                set {var} to fqRef\n"
            f"                exit repeat\n"
            f"            end if\n"
            f"            set end of folderQueue to fqRef\n"
            f"        end repeat\n"
            f"    end repeat\n"
            f'    if {var} is missing value then error "Folder not found in account '
            f'{escape(account.strip())}: {safe}"'
        )
    for segment in segments[1:]:
        lines.append(f'set {var} to mail folder "{escape(segment)}" of {var}')
    return "\n    ".join(lines)


def folder_lines(var: str, folder_name: str, account: str = "") -> str:
    """AppleScript lines that set `var` to the folder named `folder_name`.

    With `account` (an email address or account name), the folder is looked
    up in that account only; otherwise built-in names mean the default
    account's folders and custom names are looked up in every account.
    """
    if account.strip():
        return _account_folder_lines(var, folder_name, account)
    if folder_name.lower().strip() in ARCHIVE_ALIASES:
        names = ", ".join(f'"{n}"' for n in ARCHIVE_NAMES)
        # Several may exist (an empty "Archive" next to the real "Arkiv"),
        # so take the one holding the most messages.
        return (
            f"set {var} to missing value\n"
            f"    set archiveBest to -1\n"
            f"    repeat with archiveName in {{{names}}}\n"
            f"        try\n"
            f"            repeat with f in (every mail folder whose name is (archiveName as text))\n"
            f"                set archiveN to count of messages of f\n"
            f"                if archiveN > archiveBest then\n"
            f"                    set archiveBest to archiveN\n"
            f"                    set {var} to contents of f\n"
            f"                end if\n"
            f"            end repeat\n"
            f"        end try\n"
            f"    end repeat\n"
            f'    if {var} is missing value then error "No archive folder found"'
        )
    return f"set {var} to {resolve_folder_ref(folder_name)}"


def calendar_lines(var: str, calendar: str) -> str:
    """AppleScript lines that set `var` to a calendar, by ID or by name.

    Several calendars can share a name (one "Calendar" per account), so a
    name picks the matching calendar that holds the most events.
    """
    calendar = str(calendar).strip()
    if _ID_RE.fullmatch(calendar):
        return f"set {var} to calendar id {int(calendar)}"
    safe = escape(calendar)
    return (
        f"set {var} to missing value\n"
        f"    set calBest to -1\n"
        f'    repeat with c in (every calendar whose name is "{safe}")\n'
        f"        set calN to count of calendar events of c\n"
        f"        if calN > calBest then\n"
        f"            set calBest to calN\n"
        f"            set {var} to contents of c\n"
        f"        end if\n"
        f"    end repeat\n"
        f'    if {var} is missing value then error "Calendar not found: {safe}"'
    )


def exchange_account_lines(var: str, account: str = "") -> str:
    """AppleScript lines that set `var` to an Exchange account.

    With no account given, the first Exchange account is used; otherwise the
    one whose email address or name matches.
    """
    if not account.strip():
        return (
            f'if (count of exchange accounts) is 0 then error "No Exchange account in Outlook"\n'
            f"    set {var} to item 1 of exchange accounts"
        )
    safe = escape(account.strip())
    return (
        f"set {var} to missing value\n"
        f"    repeat with a in exchange accounts\n"
        f'        if (email address of a) is "{safe}" or (name of a) is "{safe}" then\n'
        f"            set {var} to contents of a\n"
        f"            exit repeat\n"
        f"        end if\n"
        f"    end repeat\n"
        f'    if {var} is missing value then error "Exchange account not found: {safe}"'
    )


# Delimiters for structured AppleScript output. The scripts join Outlook
# fields with them and the tools split on them, so text inside a field must
# never contain one: an incoming email whose subject, sender name or body
# held a delimiter could forge fields or whole records, such as a fake
# entry_id for the model to act on. Any fixed string can be typed into an
# email, so each delimiter carries a random token drawn when the server
# starts. No sender can know it, and it never reaches the model: the tools
# return parsed fields, and bridge errors pass through redact_delimiters().
# The Unicode control pictures (SYMBOL FOR UNIT/RECORD/GROUP SEPARATOR)
# around the token keep raw output readable when debugging.
_DELIM_TOKEN = secrets.token_hex(16)
DELIM = f"␟{_DELIM_TOKEN}␟"
RECORD_DELIM = f"␞{_DELIM_TOKEN}␞"
SECTION_DELIM = f"␝{_DELIM_TOKEN}␝"


def redact_delimiters(text: str) -> str:
    """`text` with the delimiters' secret token removed.

    For error text that may reach the model, and from there a reply to the
    sender of the email being read.
    """
    return text.replace(_DELIM_TOKEN, "")
