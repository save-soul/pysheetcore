"""Cell coordinate and range helpers (1-based public API, 0-based internal)."""

from __future__ import annotations

import re
from dataclasses import dataclass

MAX_COLUMN = 16384  # XFD
MAX_ROW = 1048576

_COORD_RE = re.compile(r"^([A-Za-z]+)(\d+)$")
_CELL_REF_RE = re.compile(r"^\$?[A-Za-z]+\$?\d+$")
_RANGE_RE = re.compile(r"^\$?[A-Za-z]+\$?\d+:\$?[A-Za-z]+\$?\d+$")


class SheetCoreError(Exception):
    """Base error for invalid references, bad files and unsupported operations."""


def col_letters_to_num0(name: str) -> int:
    """Column letters ('A', 'AK') to 0-based column index."""
    s = name.strip().upper()
    if not s:
        raise SheetCoreError("列名不能为空")
    n = 0
    for ch in s:
        if not ("A" <= ch <= "Z"):
            raise SheetCoreError(f"无效的列名: {name!r}")
        n = n * 26 + (ord(ch) - ord("A") + 1)
    n -= 1
    if n >= MAX_COLUMN:
        raise SheetCoreError(f"列名超出范围 (A-{col_num0_to_letters(MAX_COLUMN - 1)}): {name!r}")
    return n


def col_num0_to_letters(n: int) -> str:
    """0-based column index to letters ('A', 'AK')."""
    if n < 0 or n >= MAX_COLUMN:
        raise SheetCoreError(f"列索引超出范围: {n}")
    n += 1
    out = []
    while n:
        n, rem = divmod(n - 1, 26)
        out.append(chr(ord("A") + rem))
    return "".join(reversed(out))


def column_name_to_number(name: str) -> int:
    """Column letters to 1-based index ('AK' -> 37)."""
    return col_letters_to_num0(name) + 1


def column_number_to_name(num: int) -> str:
    """1-based column index to letters (37 -> 'AK')."""
    if num < 1 or num > MAX_COLUMN:
        raise SheetCoreError(f"列索引超出范围 (1-{MAX_COLUMN}): {num}")
    return col_num0_to_letters(num - 1)


def split_cell_name(cell: str) -> tuple[str, int]:
    m = _COORD_RE.match(str(cell).strip())
    if m is None:
        raise SheetCoreError(f"无效的单元格引用: {cell!r}")
    row = int(m.group(2))
    if row < 1 or row > MAX_ROW:
        raise SheetCoreError(f"行号超出范围 (1-{MAX_ROW}): {cell!r}")
    return m.group(1), row


def join_cell_name(col: str, row: int) -> str:
    column_name_to_number(col)
    if row < 1 or row > MAX_ROW:
        raise SheetCoreError(f"行号超出范围 (1-{MAX_ROW}): {row}")
    return col.strip().upper() + str(row)


def cell_name_to_coordinates(cell: str) -> tuple[int, int]:
    """'AK74' -> (37, 74), both 1-based."""
    col, row = split_cell_name(cell)
    return column_name_to_number(col), row


def coordinates_to_cell_name(col: int, row: int, abs_ref: bool = False) -> str:
    name = column_number_to_name(col)
    if row < 1 or row > MAX_ROW:
        raise SheetCoreError(f"行号超出范围 (1-{MAX_ROW}): {row}")
    if abs_ref:
        return f"${name}${row}"
    return f"{name}{row}"


def parse_cell_ref(cell: str) -> tuple[int, int]:
    """Internal 0-based (row, col) from 'A1'."""
    m = _COORD_RE.match(str(cell).strip())
    if m is None:
        raise SheetCoreError(f"无效的单元格引用: {cell!r}")
    row = int(m.group(2))
    if row < 1 or row > MAX_ROW:
        raise SheetCoreError(f"行号超出范围 (1-{MAX_ROW}): {cell!r}")
    return row - 1, col_letters_to_num0(m.group(1))


def ref_of(row0: int, col0: int) -> str:
    """Internal 0-based (row, col) to 'A1'."""
    return col_num0_to_letters(col0) + str(row0 + 1)


def new_cell_ref(s: str) -> str:
    """Validate and normalize a cell reference (strip $ markers)."""
    s = str(s).strip()
    if not _CELL_REF_RE.match(s):
        return ""
    return s.replace("$", "").upper()


@dataclass(frozen=True)
class RangeRect:
    top: int    # 0-based row
    col: int    # 0-based col
    h: int      # number of rows
    w: int      # number of cols


def new_range_rect(ref: str) -> RangeRect:
    s = str(ref).strip()
    if ":" not in s:
        ac = new_cell_ref(s)
        if not ac:
            raise SheetCoreError(f"无效的区域引用: {ref!r}")
        r, c = parse_cell_ref(ac)
        return RangeRect(r, c, 1, 1)
    a, b = s.split(":", 1)
    ac = new_cell_ref(a)
    bc = new_cell_ref(b)
    if not ac or not bc:
        raise SheetCoreError(f"无效的区域引用: {ref!r}")
    r1, c1 = parse_cell_ref(ac)
    r2, c2 = parse_cell_ref(bc)
    top, bottom = min(r1, r2), max(r1, r2)
    left, right = min(c1, c2), max(c1, c2)
    return RangeRect(top, left, bottom - top + 1, right - left + 1)


def new_range_ref(ref: str) -> str:
    s = str(ref).strip()
    if not _RANGE_RE.match(s):
        return ""
    return s.replace("$", "").upper()


def rect_cells(ref: str) -> list[str]:
    rc = new_range_rect(ref)
    return [ref_of(r, c) for r in range(rc.top, rc.top + rc.h) for c in range(rc.col, rc.col + rc.w)]


def join_cell_name_range(ref: str) -> str:
    return new_range_ref(ref)
