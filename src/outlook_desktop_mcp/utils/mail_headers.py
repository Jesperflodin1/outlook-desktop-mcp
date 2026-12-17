"""Read an email's headers for where it came from and whether it is genuine.

The receiving server records its verdicts in Authentication-Results (SPF,
DKIM, DMARC; Microsoft adds compauth) and, at Microsoft, the spam score in
X-MS-Exchange-Organization-SCL and X-Forefront-Antispam-Report. Received
lines trace the servers the email passed through, newest first.

Any header could also have been written by the sender. A verdict counts
as verified when the user's own mail system wrote it:
- it appears above the entry hop: each server adds its headers at the top,
  so reading from the top, the user's servers' headers end with the first
  Received line where a server of the receiving organisation took the mail
  from a host that is not demonstrably its own. For Exchange Online that
  is the topmost Received line by its inbound edge, *.mail.protection.
  outlook.com (every line above it must be Microsoft's). Elsewhere a hop
  is the organisation's own only when the address the receiving server
  recorded for the sender (never the sender's HELO name) is private or
  loopback, and, outside Google and Apple, its recorded reverse-DNS name
  is the organisation's too (a NAT or proxy can make outside mail arrive
  from a private address). A provider's public cloud ranges prove
  nothing: anyone can rent an address there. An ambiguous Received line
  counts as the entry hop. Everything below the entry hop, or below a
  Received line by an unknown host, came from outside; or
- its authserv-id is exactly one a known provider uses for the user's
  account (Google, iCloud): RFC 8601 has receivers delete incoming
  Authentication-Results carrying their own authserv-id, and these
  providers do, so such a header cannot come from outside.
Other verdicts are reported as unverified.
"""
import ipaddress
import re
from email.utils import getaddresses, parseaddr

_METHODS = ("spf", "dkim", "dmarc", "compauth")
# Worst first: with conflicting results for a method, the worst is reported.
_RANK = ["fail", "permerror", "temperror", "softfail", "none", "neutral", "policy",
         "bestguesspass", "pass"]
_BAD = {"fail", "permerror", "temperror", "softfail", "none", "neutral"}


def ordered_headers(raw: str) -> list[tuple[str, str]]:
    """Unfold RFC 5322 headers into [(lower-case name, value)] in order."""
    out: list[tuple[str, str]] = []
    # Outlook for Mac separates header lines with a bare CR.
    for line in raw.replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        if not line.strip():
            if out:
                break  # the blank line ending the header block
            continue
        if line[0] in " \t" and out:
            out[-1] = (out[-1][0], out[-1][1] + " " + line.strip())
        elif ":" in line:
            name, _, value = line.partition(":")
            if name.strip() and " " not in name.strip():
                out.append((name.strip().lower(), value.strip()))
    return out


# A provider's servers use several domains (Exchange Online passes mail
# between outlook.com and office365.com hosts): each family is one
# organisation.
_FAMILIES = {
    "microsoft": ("outlook.com", "office365.com", "office.com", "exchangelabs.com",
                  "microsoft.com", "hotmail.com", "live.com"),
    "google": ("google.com", "gmail.com", "googlemail.com", "1e100.net"),
    "apple": ("icloud.com", "me.com", "mac.com", "apple.com"),
}
_INTERNAL = (".localdomain", ".local", ".internal", ".lan", ".localhost")
# authserv-ids of providers that delete incoming headers carrying them,
# trusted only for accounts of that provider. Exact names, no suffixes.
_AUTHSERV_IDS = {
    "google": ("mx.google.com",),
    "apple": ("spf.icloud.com", "dkim-verifier.icloud.com", "dmarc.icloud.com", "bimi.icloud.com"),
}
# Exchange Online's inbound edge: everything above its Received line is
# written by Microsoft.
_EOP_EDGE = ".mail.protection.outlook.com"
# Public suffixes of two labels: an organisation there is three labels.
_TWO_LABEL_SUFFIXES = {
    "co.uk", "org.uk", "ac.uk", "gov.uk", "me.uk", "ltd.uk", "plc.uk", "net.uk",
    "com.au", "net.au", "org.au", "edu.au", "gov.au", "co.nz", "org.nz", "net.nz",
    "co.jp", "ne.jp", "or.jp", "ac.jp", "go.jp", "com.br", "net.br", "org.br",
    "co.za", "org.za", "com.cn", "net.cn", "org.cn", "com.tw", "co.kr", "co.in",
    "net.in", "org.in", "com.mx", "com.ar", "com.tr", "co.il", "com.sg", "com.hk",
}


def _org(host: str) -> str:
    """The organisation a receiving host belongs to; "" when unknown (an IP
    literal or no host), which never ends the user's own block."""
    host = host.lower().rstrip(".").strip("[]")
    if (not host or "." not in host or host.endswith(_INTERNAL)
            or re.fullmatch(r"[0-9a-f:.]+", host)):
        return ""  # an IP literal or an internal name
    for family, domains in _FAMILIES.items():
        if any(host == d or host.endswith("." + d) for d in domains):
            return family
    labels = host.split(".")
    size = 3 if ".".join(labels[-2:]) in _TWO_LABEL_SUFFIXES else 2
    return ".".join(labels[-size:])


def _by_host(received: str) -> str:
    m = re.search(r"\bby\s+([^\s;()]+)", _strip_comments(received), re.I)
    return m.group(1) if m else ""


_SOURCE = re.compile(r"(?:(\S+)\s+)?\[([0-9a-fA-F:.]+)\]")
# HELO text by its exact syntax only: qmail's "HELO x" and Exim's "helo=x"
# at the start, or Exim's "[ip] helo=x" / "name [ip]:port helo=x".
_HELO_ONLY = re.compile(r"(?:helo|ehlo)[=\s]", re.I)
_EXIM_HELO = re.compile(r"(?:(\S+)\s+)?\[([0-9a-fA-F:.]+)\](?::\d+)?\s+helo=", re.I)


def _ip(text: str):
    try:
        return ipaddress.ip_address(text.strip("[]"))
    except ValueError:
        return None


def recorded_source(received: str) -> tuple[str, object]:
    """(reverse-DNS name or "", address) the receiving server recorded for
    the sender, or ("", None) when that cannot be read unambiguously.

    Only strict forms count, tried first: a comment that is exactly an
    address ("(1.2.3.4)", Exchange's "(::1)") or "(name [1.2.3.4])" (a
    HELO-like word inside the name changes nothing). HELO text, the
    sender's own words, is recognised by its exact syntax: Exim's
    "([1.2.3.4] helo=x)" counts for its address, qmail's "(HELO x)" is
    skipped, and Exim's "from [1.2.3.4] (helo=x)" uses the literal only
    when the first comment starts with "helo=". Anything else is ambiguous.
    """
    m = re.match(r"\s*from\s+(\S+)((?:\s*\([^()]*\))*)", received, re.I)
    if not m:
        return "", None
    token, comments = m.group(1), re.findall(r"\(([^()]*)\)", m.group(2))
    for i, comment in enumerate(c.strip() for c in comments):
        if ip := _ip(comment):
            return "", ip
        if ((found := _SOURCE.fullmatch(comment)) and (ip := _ip(found.group(2)))
                and (found.group(1) or "").lower() not in ("helo", "ehlo")):
            return found.group(1) or "", ip
        if (found := _EXIM_HELO.match(comment)) and (ip := _ip(found.group(2))):
            return found.group(1) or "", ip
        if _HELO_ONLY.match(comment):
            if i == 0 and comment[:5].lower() == "helo=" and token.startswith("[") and (ip := _ip(token)):
                return "", ip
            continue
        return "", None  # some other comment: ambiguous
    return "", None


def _internal_hop(received: str, org: str) -> bool:
    """Whether the receiving server recorded a sender inside `org`."""
    rdns, ip = recorded_source(received)
    if ip is None or not (ip.is_private or ip.is_loopback):
        return False
    return org in ("google", "apple") or (bool(rdns) and _org(rdns) == org)


def _strip_comments(text: str) -> str:
    """Remove RFC 5322 comments (nested parentheses) and quoted strings."""
    text = re.sub(r'"(?:[^"\\]|\\.)*"', '""', text)
    out, depth, escaped = [], 0, False
    for ch in text:
        if escaped:
            escaped = False
            continue
        if ch == "\\" and depth:
            escaped = True
        elif ch == "(":
            depth += 1
        elif ch == ")" and depth:
            depth -= 1
        elif not depth:
            out.append(ch)
    return "".join(out)


def parse_auth_results(value: str) -> dict[str, list[str]]:
    """{method: [results]} of one Authentication-Results value (RFC 8601):
    a method=result pair counts only at the start of a ;-separated segment,
    after comments and quoted strings are removed."""
    found: dict[str, list[str]] = {}
    for segment in _strip_comments(value).split(";"):
        m = re.match(r"\s*([a-z][a-z0-9_-]*)\s*=\s*([a-z]+)", segment, re.I)
        if m and m.group(1).lower() in _METHODS:
            found.setdefault(m.group(1).lower(), []).append(m.group(2).lower())
    return found


def _worst(results: list[str]) -> str:
    return min(results, key=lambda r: _RANK.index(r) if r in _RANK else 4) if results else ""


def _hops(received: list[str]) -> list[dict]:
    hops = []
    for value in received[:20]:
        text = " ".join(value.split())
        found = {key: m.group(1) for key in ("from", "by")
                 if (m := re.search(rf"\b{key}\s+([^\s;()]+)", text, re.I))}
        found["date"] = text.rpartition(";")[2].strip() if ";" in text else ""
        hops.append(found)
    return hops


def _domain(address: str) -> str:
    return parseaddr(address)[1].rpartition("@")[2].lower()


def _split_at_eop_edge(headers):
    """(own, foreign) for Exchange Online: own ends with the topmost
    Received line by its inbound edge, if every Received line above it is
    Microsoft's; otherwise nothing is own."""
    for i, (name, value) in enumerate(headers):
        if name != "received":
            continue
        by = _by_host(value).lower().rstrip(".")
        if _org(by) != "microsoft":
            break
        if by.endswith(_EOP_EDGE):
            return headers[:i + 1], headers[i + 1:]
    return [], list(headers)


def _authserv_trusted(value: str, provider: str) -> bool:
    """Whether the header's authserv-id is one `provider` strips from
    incoming mail."""
    head = _strip_comments(value).split(";", 1)[0].strip()
    if not provider or not head or "=" in head:
        return False
    sid = head.split()[0].lower().rstrip(".")
    return sid in _AUTHSERV_IDS.get(provider, ())


def analyse(raw: str, account_domain: str = "") -> dict:
    """The authentication verdicts, route, spam score and warnings of an
    email's raw headers. account_domain is the domain of the account that
    received it: for a Google or iCloud account, that provider's own
    authserv-ids are trusted."""
    headers = ordered_headers(raw)
    provider = _org(account_domain) if account_domain else ""
    provider = provider if provider in _AUTHSERV_IDS else ""

    def first(name: str) -> str:
        return next((v for n, v in headers if n == name), "")

    received = [v for n, v in headers if n == "received"]
    org = _org(_by_host(received[0])) if received else ""

    # The user's own headers end at the entry hop: the first Received line,
    # from the top, where the organisation's server took the mail from a
    # host that is not demonstrably its own. A Received line by an unknown
    # host ends them too, before it.
    if org == "microsoft":
        own, foreign = _split_at_eop_edge(headers)
    else:
        own, foreign = [], []
        inside = bool(org)
        for name, value in headers:
            if name == "received" and inside:
                if _org(_by_host(value)) != org:
                    inside = False
                    foreign.append((name, value))
                    continue
                own.append((name, value))
                if not _internal_hop(value, org):
                    inside = False  # the entry hop: everything below came from outside
                continue
            (own if inside else foreign).append((name, value))

    def collect(block, trusted_only=False):
        results: dict[str, list[str]] = {}
        for name, value in block:
            if name != "authentication-results":
                continue
            if trusted_only and not _authserv_trusted(value, provider):
                continue
            for method, found in parse_auth_results(value).items():
                results.setdefault(method, []).extend(found)
        return results

    verified = collect(own)
    for method, found in collect(foreign, trusted_only=True).items():
        verified.setdefault(method, []).extend(found)
    results = verified or collect(foreign)
    auth = {
        "verified": bool(verified),
        "spf": _worst(results.get("spf", [])),
        "dkim": results.get("dkim", []),
        "dmarc": _worst(results.get("dmarc", [])),
        "compauth": _worst(results.get("compauth", [])),
    }

    # Exchange's header firewall removes X-MS-Exchange-Organization-*
    # headers from mail arriving from outside, so its SCL is Exchange's own
    # wherever it stands. The Forefront report is informational.
    spam: dict = {}
    scl = first("x-ms-exchange-organization-scl")
    forefront = first("x-forefront-antispam-report")
    if not scl and (m := re.search(r"\bSCL:(-?\d+)", forefront)):
        scl = m.group(1)
    if scl:
        spam["scl"] = int(scl) if scl.strip().lstrip("-").isdigit() else scl
    if m := re.search(r"\bSFV:([A-Z]+)", forefront):
        spam["filter_verdict"] = m.group(1)
    if m := re.search(r"\bCIP:([0-9a-fA-F.:]+)", forefront):
        spam["connecting_ip"] = m.group(1)

    sender = first("from")
    result = {
        "from": sender,
        "reply_to": first("reply-to"),
        "return_path": first("return-path"),
        "to": first("to"),
        "date": first("date"),
        "message_id": first("message-id"),
        "authentication": auth,
        "spam": spam,
        "route": _hops(received),
    }

    warnings = []
    if not results:
        warnings.append("No Authentication-Results header: the receiving server's verdict is unknown")
    elif not verified:
        warnings.append("The Authentication-Results header was not added by your mail system "
                        "and may be forged: its verdicts are unverified")
    for method in ("spf", "dmarc", "compauth"):
        if auth[method] in _BAD:
            warnings.append(f"{method.upper()} {auth[method]}")
        if len(set(results.get(method, []))) > 1:
            warnings.append(f"Conflicting {method.upper()} results: {', '.join(results[method])}")
    if auth["dkim"] and all(v in _BAD for v in auth["dkim"]):
        warnings.append(f"DKIM {_worst(auth['dkim'])}")
    from_domain = _domain(sender)
    reply_domains = {_domain(x) for _, x in getaddresses([result["reply_to"]]) if x}
    if from_domain and reply_domains - {from_domain}:
        warnings.append(f"Replies go to another domain ({', '.join(sorted(reply_domains))}) "
                        f"than the sender's ({from_domain})")
    name, address = parseaddr(sender)
    shown = re.findall(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+", name)
    if any(addr.lower() != address.lower() for addr in shown):
        warnings.append(f"The display name shows an address ({shown[0]}) that is not the "
                        f"sending address ({address})")
    if isinstance(spam.get("scl"), int) and spam["scl"] >= 5:
        warnings.append(f"Microsoft rated it as spam (SCL {spam['scl']})")
    result["warnings"] = warnings
    return result
