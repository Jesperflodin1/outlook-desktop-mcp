"""Read an email's headers for where it came from and whether it is genuine.

The receiving server records its verdicts in Authentication-Results (SPF,
DKIM, DMARC; Microsoft adds compauth), Received-SPF and, at Microsoft,
X-Forefront-Antispam-Report and X-MS-Exchange-Organization-SCL. The
Received lines trace the servers the email passed through, newest first.

All of this is text the sender's servers could also have written. Only the
headers added by the user's own mail system are trustworthy, which is why
the first (topmost) Authentication-Results is the one used.
"""
import re
from email.utils import getaddresses, parseaddr

from outlook_desktop_mcp.utils.links import parse_headers

_VERDICT = r"(?:^|[\s;])({name})\s*=\s*([A-Za-z]+)"
_BAD = {"fail", "softfail", "permerror", "temperror", "none", "neutral"}


def _domain(address: str) -> str:
    return parseaddr(address)[1].rpartition("@")[2].lower()


def _verdicts(text: str, name: str) -> list[str]:
    return [m.group(2).lower() for m in re.finditer(_VERDICT.format(name=name), text, re.I)]


def _hops(received: list[str]) -> list[dict]:
    hops = []
    for value in received[:20]:
        text = " ".join(value.split())
        found = {key: m.group(1) for key in ("from", "by")
                 if (m := re.search(rf"\b{key}\s+([^\s;()]+)", text, re.I))}
        found["date"] = text.rpartition(";")[2].strip() if ";" in text else ""
        hops.append(found)
    return hops


def analyse(raw: str) -> dict:
    """The authentication verdicts, route, spam score and warnings of an
    email's raw headers."""
    h = parse_headers(raw)

    def first(name: str) -> str:
        return (h.get(name) or [""])[0]

    sender = first("from")
    auth = first("authentication-results")
    result = {
        "from": sender,
        "reply_to": first("reply-to"),
        "return_path": first("return-path"),
        "to": first("to"),
        "date": first("date"),
        "message_id": first("message-id"),
        "authentication": {
            "spf": (_verdicts(auth, "spf") or [""])[0],
            "dkim": _verdicts(auth, "dkim"),
            "dmarc": (_verdicts(auth, "dmarc") or [""])[0],
            "compauth": (_verdicts(auth, "compauth") or [""])[0],
            "received_spf": first("received-spf").split(" ", 1)[0].lower(),
            "results_header": auth,
        },
        "spam": {},
        "route": _hops(h.get("received", [])),
    }
    scl = first("x-ms-exchange-organization-scl")
    forefront = first("x-forefront-antispam-report")
    if not scl and (m := re.search(r"\bSCL:(-?\d+)", forefront)):
        scl = m.group(1)
    if scl:
        result["spam"]["scl"] = int(scl) if scl.lstrip("-").isdigit() else scl
    if m := re.search(r"\bSFV:([A-Z]+)", forefront):
        result["spam"]["filter_verdict"] = m.group(1)
    if m := re.search(r"\bCIP:([0-9a-fA-F.:]+)", forefront):
        result["spam"]["connecting_ip"] = m.group(1)
    if first("x-spam-status"):
        result["spam"]["x_spam_status"] = first("x-spam-status")

    warnings = []
    a = result["authentication"]
    for name in ("spf", "dmarc", "compauth"):
        if a[name] in _BAD:
            warnings.append(f"{name.upper()} {a[name]}")
    if a["dkim"] and all(v in _BAD for v in a["dkim"]):
        warnings.append(f"DKIM {a['dkim'][0]}")
    if not auth:
        warnings.append("No Authentication-Results header: the receiving server's verdict is unknown")
    from_domain = _domain(sender)
    reply_domains = {_domain(x) for _, x in getaddresses([result["reply_to"]]) if x}
    if from_domain and reply_domains - {from_domain}:
        warnings.append(f"Replies go to another domain ({', '.join(sorted(reply_domains))}) "
                        f"than the sender's ({from_domain})")
    name = parseaddr(sender)[0]
    shown = re.findall(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+", name)
    if any(addr.lower() != parseaddr(sender)[1].lower() for addr in shown):
        warnings.append(f"The display name shows an address ({shown[0]}) that is not the "
                        f"sending address ({parseaddr(sender)[1]})")
    if isinstance(result["spam"].get("scl"), int) and result["spam"]["scl"] >= 5:
        warnings.append(f"Microsoft rated it as spam (SCL {result['spam']['scl']})")
    result["warnings"] = warnings
    return result
