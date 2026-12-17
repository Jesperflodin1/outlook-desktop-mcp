"""Find the links in an email, and its unsubscribe targets, without opening them.

The plain-text body that read_email returns has lost every link target, so
"Unsubscribe" or "avsluta din prenumeration här" cannot be told apart from a
tracking link. This module reads the message's own data instead:

- the List-Unsubscribe / List-Unsubscribe-Post headers (RFC 2369, RFC 8058),
  the address a mail client's own "Unsubscribe" button uses;
- every <a href> in the HTML body, with its visible text and the sentence
  around it, and the real target when Microsoft Defender Safe Links has
  wrapped the URL.

Nothing here makes a network request. Opening a link, even only to see where
it redirects, can itself count as a click or an unsubscribe, so that is left
to the user.
"""
from __future__ import annotations

import re
from html.parser import HTMLParser
from urllib.parse import parse_qs, urlsplit

# Words that mark an unsubscribe link or the sentence around it, in English,
# Swedish, Norwegian, Danish, Finnish, German, Dutch, French and Spanish.
UNSUBSCRIBE_PATTERN = re.compile(
    r"unsubscri|opt[\s-]?out|email preferences|manage (your )?(subscription|preferences)"
    r"|avregistrer|avprenumerer|avsluta (din |dina )?prenumeration|säg upp (din )?prenumeration"
    r"|inte längre vill (ta emot|få)|avmeld|afmeld|ikke længere|peruuta tilaus|lopeta tilaus"
    r"|abmeld|abbestell|afmelden|uitschrijven|désinscri|desinscri|se désabonner|darse de baja"
    r"|cancelar (la )?suscripci",
    re.IGNORECASE,
)


# --- headers --------------------------------------------------------------

def parse_headers(raw: str) -> dict[str, list[str]]:
    """Unfold RFC 5322 headers into {lower-case name: [values]}.

    Only the header block is read (up to the first empty line), and only
    lines that start a header count as names, so header names quoted inside
    other headers (a DKIM `h=` list, say) are not mistaken for headers.
    """
    lines = raw.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    headers: dict[str, list[str]] = {}
    current = None
    for line in lines:
        if not line.strip():
            if current is not None:
                break  # end of the header block
            continue
        if line[0] in " \t" and current is not None:
            name, value = current
            current = (name, value + " " + line.strip())
            continue
        if current is not None:
            headers.setdefault(current[0], []).append(current[1].strip())
        name, sep, value = line.partition(":")
        current = (name.strip().lower(), value.strip()) if sep and name.strip() else None
    if current is not None:
        headers.setdefault(current[0], []).append(current[1].strip())
    return headers


def list_unsubscribe(raw_headers: str) -> dict:
    """The List-Unsubscribe targets of a message.

    Returns {"web": [...], "mailto": [...], "one_click": bool}. one_click is
    true when List-Unsubscribe-Post says "List-Unsubscribe=One-Click": then
    the web URL unsubscribes with a single POST request, which is what mail
    clients' Unsubscribe buttons send.
    """
    headers = parse_headers(raw_headers)
    web: list[str] = []
    mailto: list[str] = []
    for value in headers.get("list-unsubscribe", []):
        for target in re.findall(r"<([^>]+)>", value):
            target = target.strip()
            if target.lower().startswith("mailto:"):
                mailto.append(target)
            elif target.lower().startswith(("https://", "http://")):
                web.append(target)
    one_click = any("list-unsubscribe=one-click" in v.lower().replace(" ", "")
                    for v in headers.get("list-unsubscribe-post", []))
    return {"web": web, "mailto": mailto, "one_click": one_click and bool(web)}


# --- links in the HTML body -------------------------------------------------

_SAFELINKS_HOST = re.compile(r"([a-z0-9-]+\.)*safelinks\.protection\.outlook\.com")

# Characters on which urlsplit and browsers disagree: a browser reads "\" as
# "/" and drops tabs, newlines and control characters, so
# "https://evil.example\@eur03.safelinks.protection.outlook.com/?url=..." has
# a Safe Links host for urlsplit but opens evil.example in a browser.
_AMBIGUOUS_URL_CHARS = re.compile(r"[\\\s\x00-\x1f\x7f]")


def unwrap(url: str) -> str:
    """The URL inside a Microsoft Defender Safe Links wrapper, else the URL.

    Safe Links carries the original address in its `url` query parameter,
    so it can be read without following the link. Other redirects (a
    sender's own click tracking) cannot be resolved without opening them.

    A sender can write a link that only looks like Safe Links to this
    parser, so only a plain https URL is unwrapped: no user info before
    the host, a host of letters, digits, dots and hyphens, no backslash,
    whitespace or control characters, and exactly one `url` parameter.
    Anything else is returned unchanged.
    """
    if _AMBIGUOUS_URL_CHARS.search(url):
        return url
    try:
        parts = urlsplit(url)
        _ = parts.port  # raises ValueError for a port a browser would reject
    except ValueError:
        return url
    if (parts.scheme != "https" or "@" in parts.netloc or not parts.hostname
            or not _SAFELINKS_HOST.fullmatch(parts.hostname)):
        return url
    inner = parse_qs(parts.query).get("url", [])
    if len(inner) == 1 and inner[0]:
        return inner[0]
    return url


class _LinkParser(HTMLParser):
    """Collects the page's visible text, with a marker where each link is."""

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.text: list[str] = []
        self.links: list[dict] = []
        self._open: list[dict] = []
        self._skip = 0

    def handle_starttag(self, tag, attrs):
        if tag in ("script", "style", "head", "title"):
            self._skip += 1
        elif tag in ("br", "p", "div", "tr", "li", "td", "h1", "h2", "h3", "table"):
            self.text.append("\n")
        if tag == "a":
            href = dict(attrs).get("href") or ""
            link = {"href": href.strip(), "text": [], "start": len("".join(self.text))}
            self._open.append(link)
        elif tag == "img" and self._open:
            alt = dict(attrs).get("alt")
            if alt:
                self._open[-1]["text"].append(f"[image: {alt}]")

    def handle_endtag(self, tag):
        if tag in ("script", "style", "head", "title") and self._skip:
            self._skip -= 1
        elif tag == "a" and self._open:
            link = self._open.pop()
            link["end"] = len("".join(self.text))
            if link["href"]:
                self.links.append(link)

    def handle_data(self, data):
        if self._skip:
            return
        self.text.append(data)
        for link in self._open:
            link["text"].append(data)


def _squash(text: str) -> str:
    return " ".join(text.replace("\xa0", " ").split())


def _kind(url: str) -> str:
    lower = url.lower()
    for prefix, kind in (("mailto:", "email"), ("tel:", "phone"), ("#", "anchor"),
                         ("http://", "web"), ("https://", "web")):
        if lower.startswith(prefix):
            return kind
    return "other"


def extract_links(html_content: str, context_chars: int = 160) -> list[dict]:
    """Every link in an HTML body, with text, target and surrounding text.

    Each entry: index (1-based, document order), text (what the reader
    sees), url (the href as written), target (the URL inside a Safe Links
    wrapper, else the same as url), kind (web, email, phone, anchor,
    other), context (the text just before and after the link, so that two
    links both called "here" can be told apart) and likely_unsubscribe.
    """
    parser = _LinkParser()
    try:
        parser.feed(html_content)
        parser.close()
    except Exception:
        pass
    full = "".join(parser.text)
    results = []
    for i, link in enumerate(parser.links, start=1):
        # HTMLParser has already decoded the entities in the href once, as a
        # browser does. Decoding again would turn "&amp;sol;" into "/", so a
        # link a browser opens on another host could pass as Safe Links.
        url = link["href"]
        target = unwrap(url)
        text = _squash("".join(link["text"]))
        before = _squash(full[max(0, link["start"] - context_chars):link["start"]])
        after = _squash(full[link.get("end", link["start"]):link.get("end", link["start"]) + 60])
        context = f"{before} [{text or '…'}] {after}".strip()
        # Judge by the link's own text and the sentence it ends, not by the
        # whole context: the privacy link after an unsubscribe sentence
        # must not be flagged too.
        own_sentence = re.split(r"[.!?]\s", before)[-1] if before else ""
        likely = bool(UNSUBSCRIBE_PATTERN.search(text)
                      or UNSUBSCRIBE_PATTERN.search(own_sentence)
                      or re.search(r"unsubscri|optout|opt-out|/unsub", target, re.IGNORECASE))
        results.append({
            "index": i,
            "text": text,
            "url": url,
            "target": target,
            "kind": _kind(target),
            "context": context,
            "likely_unsubscribe": likely,
        })
    return results
