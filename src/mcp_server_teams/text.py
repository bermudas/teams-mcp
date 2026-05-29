"""Text helpers: HTML→plain-text conversion and ISO time-range utilities.

Teams message bodies arrive as HTML (``<p>``, ``<div>``, ``<at>`` mentions,
inline ``<emoji>``/``<img>`` tags). For an LLM that HTML is noisy and burns
tokens, so ``html_to_text`` flattens it to readable plain text using only the
standard library (no bs4 dependency).
"""
from __future__ import annotations

import re
from datetime import datetime, timedelta, timezone
from html import unescape
from html.parser import HTMLParser

_BLOCK_TAGS = {
    "p", "div", "br", "li", "tr", "ul", "ol",
    "h1", "h2", "h3", "h4", "h5", "h6", "blockquote",
}


class _TextExtractor(HTMLParser):
    """Collapse HTML into plain text, turning block elements into newlines."""

    def __init__(self) -> None:
        # convert_charrefs=True (default) → handle_data receives unescaped text
        super().__init__()
        self._parts: list[str] = []

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        if tag == "br":
            self._parts.append("\n")
        elif tag == "emoji":
            # <emoji alt="😀" ...> — keep the alt glyph if present
            alt = dict(attrs).get("alt")
            if alt:
                self._parts.append(alt)

    def handle_endtag(self, tag: str) -> None:
        if tag in _BLOCK_TAGS:
            self._parts.append("\n")

    def handle_data(self, data: str) -> None:
        self._parts.append(data)

    def get_text(self) -> str:
        raw = "".join(self._parts)
        raw = re.sub(r"[ \t]+\n", "\n", raw)   # trailing space before newline
        raw = re.sub(r"\n{3,}", "\n\n", raw)    # collapse blank-line runs
        return raw.strip()


def html_to_text(html: str) -> str:
    """Convert an HTML message body to readable plain text.

    Returns the input unchanged when it contains no tags. Falls back to a crude
    regex tag-strip if the parser chokes on malformed markup.
    """
    if not html:
        return ""
    if "<" not in html:
        return html.strip()
    extractor = _TextExtractor()
    try:
        extractor.feed(html)
        extractor.close()
    except Exception:
        return unescape(re.sub(r"<[^>]+>", " ", html)).strip()
    return extractor.get_text()


# ---------------------------------------------------------------------------
# ISO 8601 / UTC time helpers
# ---------------------------------------------------------------------------

def iso_utc_days_ago(days: int) -> str:
    """Return the UTC timestamp ``days`` days before now, as an ISO Z string."""
    dt = datetime.now(timezone.utc) - timedelta(days=max(0, days))
    return dt.strftime("%Y-%m-%dT%H:%M:%SZ")


def normalize_since(value: str) -> str:
    """Normalise a lower-bound date to an ISO Z timestamp (start of day)."""
    value = value.strip()
    if not value:
        return ""
    return value if "T" in value else f"{value}T00:00:00Z"


def normalize_until(value: str) -> str:
    """Normalise an upper-bound date to an ISO Z timestamp (end of day)."""
    value = value.strip()
    if not value:
        return ""
    return value if "T" in value else f"{value}T23:59:59Z"
