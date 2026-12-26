"""Formula reference shifting for row/column insert/delete operations.

Hand-written tokenizer (not regex-only) distinguishes string literals, quoted
sheet names, function names, absolute references and ranges. R1C1 formulas are
detected and left untouched, while string literals such as "RC" must not
trigger that detection.
"""

from __future__ import annotations

import re
from typing import Optional

from ._coords import col_letters_to_num0, col_num0_to_letters
from ._xml import safe_text, xml_unescape

_IDENT_CHARS = set("_$ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789.")
_SPACE_CHARS = set(" \t\n\r")
_CELL_REF_RE = re.compile(r"^\$?[A-Za-z]+\$?\d+$")
_R1C1_RE = re.compile(
    r"(?:^|[^A-Za-z0-9_.$])R(?:\[-?\d+\]|\d*)C(?:\[-?\d+\]|\d*)(?:$|[^A-Za-z0-9_.$])",
    re.IGNORECASE,
)
_F_TAG_RE = re.compile(r"(?s)(<f\b[^>]*>)(.*?)(</f>)")
_F_SELF_RE = re.compile(r"<f\b[^>]*/>")
_F_REF_ATTR_RE = re.compile(r'(\bref=")([^"]*)(")')


def is_cell_ref(ident: str) -> bool:
    return _CELL_REF_RE.match(ident) is not None


def blank_formula_literals(f: str) -> str:
    """Replace string literals and quoted sheet names with equal-length spaces."""
    b = list(f)
    n = len(b)
    i = 0
    while i < n:
        c = b[i]
        if c not in ('"', "'"):
            i += 1
            continue
        quote = c
        i += 1
        while i < n:
            if b[i] == quote:
                if i + 1 < n and b[i + 1] == quote:
                    b[i], b[i + 1] = " ", " "
                    i += 2
                    continue
                b[i] = " "
                i += 1
                break
            if b[i] not in ("\n", "\r"):
                b[i] = " "
            i += 1
    return "".join(b)


def is_r1c1_formula(f: str) -> bool:
    return _R1C1_RE.search(blank_formula_literals(f)) is not None


def shift_cell_ref_token(
    ident: str,
    pivot_row: int,
    pivot_col: int,
    delta_row: int,
    delta_col: int,
    del_rows: Optional[tuple[int, int]] = None,
    del_cols: Optional[tuple[int, int]] = None,
) -> str:
    abs_col = ident.startswith("$")
    s = ident[1:] if abs_col else ident
    ci = 0
    while ci < len(s) and "A" <= s[ci] <= "Z":
        ci += 1
    letters, rest = s[:ci], s[ci:]
    abs_row = rest.startswith("$")
    if abs_row:
        rest = rest[1:]
    try:
        col = col_letters_to_num0(letters) + 1
        row = int(rest)
    except (ValueError, Exception):
        return ident

    valid = True
    if not abs_row:
        if del_rows is not None and del_rows[0] <= row <= del_rows[1]:
            valid = False
        elif row >= pivot_row:
            row += delta_row
            if row < 1:
                valid = False
    if not abs_col:
        if del_cols is not None and del_cols[0] <= col <= del_cols[1]:
            valid = False
        elif col >= pivot_col:
            col += delta_col
            if col < 1:
                valid = False
    if not valid:
        return "#REF!"

    return ("$" if abs_col else "") + col_num0_to_letters(col - 1) + ("$" if abs_row else "") + str(row)


def shift_formula_text(
    f: str,
    pivot_row: int,
    pivot_col: int,
    delta_row: int,
    delta_col: int,
    del_rows: Optional[tuple[int, int]] = None,
    del_cols: Optional[tuple[int, int]] = None,
) -> str:
    if is_r1c1_formula(f):
        return f
    out: list[str] = []
    i = 0
    n = len(f)
    while i < n:
        c = f[i]
        if c in ('"', "'"):
            end = i + 1
            while end < n:
                if f[end] == c:
                    if end + 1 < n and f[end + 1] == c:
                        end += 2
                        continue
                    end += 1
                    break
                end += 1
            out.append(f[i:end])
            i = end
            continue
        if c in _IDENT_CHARS:
            start = i
            while i < n and f[i] in _IDENT_CHARS:
                i += 1
            ident = f[start:i]
            j = i
            while j < n and f[j] in _SPACE_CHARS:
                j += 1
            if j < n and f[j] == "!":
                out.append(ident + "!")
                i = j + 1
                continue
            if i < n and f[i] == "(":
                out.append(ident)
                continue
            if is_cell_ref(ident):
                new_ref = shift_cell_ref_token(ident, pivot_row, pivot_col, delta_row, delta_col, del_rows, del_cols)
                k = i
                while k < n and f[k] in _SPACE_CHARS:
                    k += 1
                if k < n and f[k] == ":":
                    k2 = k + 1
                    while k2 < n and f[k2] in _SPACE_CHARS:
                        k2 += 1
                    seg2_start = k2
                    while k2 < n and f[k2] in _IDENT_CHARS:
                        k2 += 1
                    ident2 = f[seg2_start:k2]
                    if is_cell_ref(ident2):
                        new_ref2 = shift_cell_ref_token(
                            ident2, pivot_row, pivot_col, delta_row, delta_col, del_rows, del_cols
                        )
                        if new_ref == "#REF!" or new_ref2 == "#REF!":
                            out.append("#REF!")
                        else:
                            out.append(new_ref + ":" + new_ref2)
                        i = k2
                        continue
                    out.append(new_ref + ":")
                    i = k2
                    continue
                out.append(new_ref)
                continue
            out.append(ident)
            continue
        out.append(c)
        i += 1
    return "".join(out)


def shift_range_str(
    rng: str,
    pivot_row: int,
    pivot_col: int,
    delta_row: int,
    delta_col: int,
    del_rows: Optional[tuple[int, int]] = None,
    del_cols: Optional[tuple[int, int]] = None,
) -> str:
    parts = rng.split(":")
    for i, p in enumerate(parts):
        if is_cell_ref(p):
            parts[i] = shift_cell_ref_token(p, pivot_row, pivot_col, delta_row, delta_col, del_rows, del_cols)
    return ":".join(parts)


def shift_f_attrs(
    tag: str,
    pivot_row: int,
    pivot_col: int,
    delta_row: int,
    delta_col: int,
    del_rows: Optional[tuple[int, int]] = None,
    del_cols: Optional[tuple[int, int]] = None,
) -> str:
    def repl(m: re.Match[str]) -> str:
        return m.group(1) + shift_range_str(m.group(2), pivot_row, pivot_col, delta_row, delta_col, del_rows, del_cols) + m.group(3)

    return _F_REF_ATTR_RE.sub(repl, tag)


def shift_formula_in_cell(
    c: str,
    pivot_row: int,
    pivot_col: int,
    delta_row: int,
    delta_col: int,
    del_rows: Optional[tuple[int, int]] = None,
    del_cols: Optional[tuple[int, int]] = None,
) -> str:
    """Shift <f> text and shared-formula ref attributes inside one <c> element."""

    def repl(m: re.Match[str]) -> str:
        inner = xml_unescape(m.group(2))
        new_inner = safe_text(
            shift_formula_text(inner, pivot_row, pivot_col, delta_row, delta_col, del_rows, del_cols)
        )
        return m.group(1) + new_inner + m.group(3)

    c = _F_TAG_RE.sub(repl, c)
    c = _F_SELF_RE.sub(
        lambda m: shift_f_attrs(m.group(0), pivot_row, pivot_col, delta_row, delta_col, del_rows, del_cols),
        c,
    )
    return shift_f_attrs(c, pivot_row, pivot_col, delta_row, delta_col, del_rows, del_cols)
