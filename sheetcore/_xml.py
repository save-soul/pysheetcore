"""XML safe-writing primitives for OOXML parts.

The library edits OOXML parts as text (never via a DOM parser) so that namespace
prefixes, MCE AlternateContent blocks and WPS private extensions survive round
trips untouched. Every piece of user-supplied data must pass through
``safe_text`` / ``safe_attr`` before entering an XML part.
"""

from __future__ import annotations

import html
import re
from typing import Callable, Iterable, Optional

_ILLEGAL_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
_WS = re.compile(r"\s+")


def has_illegal_xml_char(s: str) -> bool:
    return _ILLEGAL_XML.search(s) is not None


def strip_illegal_xml_char(s: str) -> str:
    return _ILLEGAL_XML.sub("", s)


def safe_text(value: object) -> str:
    """Escape user data for use in an XML text node or quoted attribute."""
    s = strip_illegal_xml_char(str(value))
    return (
        s.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def safe_attr(value: object) -> str:
    """Alias of ``safe_text`` for attribute contexts (documents intent)."""
    return safe_text(value)


def xml_unescape(s: str) -> str:
    return html.unescape(s)


def normalize_ws(s: str) -> str:
    return _WS.sub(" ", s).strip()


def attr_of(tag: str, name: str) -> str:
    """Return the value of attribute ``name`` on an opening tag, or ''."""
    m = re.search(r'\b' + re.escape(name) + r'="([^"]*)"', tag)
    return m.group(1) if m else ""


def set_attr(tag: str, name: str, value: str) -> str:
    """Set/replace an attribute on an opening tag. ``value`` must be safe/escaped."""
    pat = re.compile(r'(\s+)' + re.escape(name) + r'="[^"]*"')
    if pat.search(tag):
        return pat.sub(lambda m: m.group(1) + name + '="' + value + '"', tag, count=1)
    if tag.endswith("/>"):
        return tag[:-2].rstrip() + ' ' + name + '="' + value + '"/>'
    if tag.endswith(">"):
        return tag[:-1].rstrip() + ' ' + name + '="' + value + '">'
    return tag + ' ' + name + '="' + value + '"'


def remove_attr(tag: str, name: str) -> str:
    return re.sub(r'\s+' + re.escape(name) + r'="[^"]*"', "", tag, count=1)


def replace_attr(tag: str, name: str, transform: Callable[[str], str]) -> str:
    m = re.search(r'\b' + re.escape(name) + r'="([^"]*)"', tag)
    if m is None:
        return tag
    return tag[: m.start(1)] + transform(m.group(1)) + tag[m.end(1) :]


def insert_before_element(s: str, anchors: Iterable[str], block: str) -> str:
    for a in anchors:
        i = s.find(a)
        if i != -1:
            return s[:i] + block + s[i:]
    return s + block


def find_block(s: str, tag: str) -> Optional[re.Match[str]]:
    """Match ``<tag ...>...</tag>`` or self-closing ``<tag .../>``."""
    return re.search(
        r"(?s)<" + re.escape(tag) + r"\b[^>]*>.*?</" + re.escape(tag) + r">"
        r"|<" + re.escape(tag) + r"\b[^>]*/>",
        s,
    )


def replace_block_attrs(
    s: str, tag: str, transform: Callable[[str], str], all_blocks: bool = False
) -> str:
    """Apply ``transform`` to the opening tag of ``<tag>`` block(s)."""
    pat = re.compile(
        r"(?s)(<" + re.escape(tag) + r"\b[^>]*>)(.*?)(</" + re.escape(tag) + r">)"
        r"|(<" + re.escape(tag) + r"\b[^>]*/>)"
    )
    count = 0 if all_blocks else 1

    def repl(m: re.Match[str]) -> str:
        if m.group(4) is not None:
            return transform(m.group(4))
        return transform(m.group(1)) + m.group(2) + m.group(3)

    return pat.sub(repl, s, count=count)


def set_xmlns(s: str, prefix: str, uri: str) -> str:
    """Ensure ``xmlns:prefix="uri"`` is declared on the root element."""
    decl = ' xmlns:' + prefix + '="' + uri + '"'
    if 'xmlns:' + prefix + '=' in s:
        return s
    m = re.search(r"<[A-Za-z_][\w:.-]*\b[^>]*>", s)
    if m is None:
        return s
    tag = m.group(0)
    if tag.endswith("/>"):
        new_tag = tag[:-2].rstrip() + decl + "/>"
    else:
        new_tag = tag[:-1].rstrip() + decl + ">"
    return s[: m.start()] + new_tag + s[m.end() :]
