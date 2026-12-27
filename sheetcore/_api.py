"""Module-level convenience functions (Go-style snake_case wrappers)."""

from __future__ import annotations

from typing import Any, Optional

from ._book import Book, Cell, Range, Sheet, Style
from ._coords import (
    cell_name_to_coordinates, column_name_to_number, column_number_to_name,
    coordinates_to_cell_name, join_cell_name, split_cell_name,
)
from ._styles import NamedStyleRef, Style

def open_workbook(path: str) -> Book:
    return Book.open(path)


def create_workbook() -> Book:
    return Book.create()


def _with_sheet(path: str, sheet_ref: object, fn):
    b = Book.open(path)
    result = fn(b.sheet(sheet_ref))
    b.save()
    return result


# ---- Module-level convenience functions (snake_case) ----

def new_sheet(path: str, name: str) -> int:
    b = Book.open(path)
    idx = b.new_sheet(name)
    b.save()
    return idx


def delete_sheet(path: str, sheet_ref: object) -> None:
    b = Book.open(path)
    b.delete_sheet(sheet_ref)
    b.save()


def rename_sheet(path: str, old: object, new_name: str) -> None:
    b = Book.open(path)
    b.rename_sheet(old, new_name)
    b.save()


def move_sheet(path: str, ref: object, to_index: int) -> None:
    b = Book.open(path)
    b.move_sheet(ref, to_index)
    b.save()


def get_sheet_list(path: str) -> list[str]:
    return Book.open(path).sheet_names


def get_sheet_index(path: str, ref: object) -> int:
    return Book.open(path).get_sheet_index(ref)


def sheet_exists(path: str, ref: object) -> bool:
    return Book.open(path).sheet_exists(ref)


def get_cell_value(path: str, sheet_ref: object, cell: str) -> Any:
    return Book.open(path).sheet(sheet_ref).get_cell_value(cell)


def get_cell(path: str, sheet_ref: object, cell: str) -> str:
    return Book.open(path).sheet(sheet_ref).get_cell(cell)


def get_cell_formula(path: str, sheet_ref: object, cell: str) -> str:
    return Book.open(path).sheet(sheet_ref).get_cell_formula(cell)


def get_cell_type(path: str, sheet_ref: object, cell: str) -> str:
    return Book.open(path).sheet(sheet_ref).get_cell_type(cell)


def get_cell_style(path: str, sheet_ref: object, cell: str) -> Style:
    return Book.open(path).sheet(sheet_ref).get_cell_style(cell)


def set_cell_value(path: str, sheet_ref: object, cell: str, value: Any) -> None:
    _with_sheet(path, sheet_ref, lambda s: s.set_cell_value(cell, value))


def set_cell_str(path: str, sheet_ref: object, cell: str, value: str) -> None:
    _with_sheet(path, sheet_ref, lambda s: s.set_cell_str(cell, value))


def set_cell_int(path: str, sheet_ref: object, cell: str, value: int) -> None:
    _with_sheet(path, sheet_ref, lambda s: s.set_cell_int(cell, value))


def set_cell_numeric(path: str, sheet_ref: object, cell: str, value: float) -> None:
    _with_sheet(path, sheet_ref, lambda s: s.set_cell_numeric(cell, value))


def set_cell_bool(path: str, sheet_ref: object, cell: str, value: bool) -> None:
    _with_sheet(path, sheet_ref, lambda s: s.set_cell_bool(cell, value))


def set_cell_inline(path: str, sheet_ref: object, cell: str, value: str) -> None:
    _with_sheet(path, sheet_ref, lambda s: s.set_cell_inline(cell, value))


def set_cell_time(path: str, sheet_ref: object, cell: str, value: Any) -> None:
    _with_sheet(path, sheet_ref, lambda s: s.set_cell_time(cell, value))


def set_cell_default(path: str, sheet_ref: object, cell: str, value: str) -> None:
    _with_sheet(path, sheet_ref, lambda s: s.set_cell_default(cell, value))


def set_cell_formula(path: str, sheet_ref: object, cell: str, formula: str, result: str = "") -> None:
    _with_sheet(path, sheet_ref, lambda s: s.set_cell_formula(cell, formula, result))


def set_cell_array_formula(path: str, sheet_ref: object, cell: str, formula: str,
                           result: str = "", array_ref: Optional[str] = None) -> None:
    """写入数组公式；array_ref 指定作用区域（默认 cell 自身）。"""
    _with_sheet(path, sheet_ref,
                lambda s: s.set_cell_array_formula(cell, formula, result, array_ref))


def get_range(path: str, sheet_ref: object, ref: str) -> list[list[Any]]:
    return Book.open(path).sheet(sheet_ref).get_range(ref)


def set_range(path: str, sheet_ref: object, ref: str, rows) -> None:
    _with_sheet(path, sheet_ref, lambda s: s.set_range(ref, rows))


def get_sheet_data(path: str, sheet_ref: object) -> list[list[Any]]:
    return Book.open(path).sheet(sheet_ref).get_sheet_data()


def set_cell_style(path: str, sheet_ref: object, cell: str, style: Style) -> int:
    b = Book.open(path)
    idx = b.sheet(sheet_ref).set_cell_style(cell, style)
    b.save()
    return idx


def set_cell_style_range(path: str, sheet_ref: object, ref: str, style: Style) -> int:
    b = Book.open(path)
    idx = b.sheet(sheet_ref).set_cell_style_range(ref, style)
    b.save()
    return idx


def insert_rows(path: str, sheet_ref: object, row: int, n: int = 1) -> None:
    _with_sheet(path, sheet_ref, lambda s: s.insert_rows(row, n))


def remove_rows(path: str, sheet_ref: object, row: int, n: int = 1) -> None:
    _with_sheet(path, sheet_ref, lambda s: s.remove_rows(row, n))


def insert_cols(path: str, sheet_ref: object, col: int, n: int = 1) -> None:
    _with_sheet(path, sheet_ref, lambda s: s.insert_cols(col, n))


def remove_cols(path: str, sheet_ref: object, col: int, n: int = 1) -> None:
    _with_sheet(path, sheet_ref, lambda s: s.remove_cols(col, n))


def merge_cells(path: str, sheet_ref: object, ref: str) -> None:
    _with_sheet(path, sheet_ref, lambda s: s.merge_cells(ref))


def unmerge_cells(path: str, sheet_ref: object, ref: str) -> None:
    _with_sheet(path, sheet_ref, lambda s: s.unmerge_cells(ref))


def get_merge_cells(path: str, sheet_ref: object) -> list[str]:
    return Book.open(path).sheet(sheet_ref).get_merge_cells()


def set_col_width(path: str, sheet_ref: object, col: int, width: float) -> None:
    _with_sheet(path, sheet_ref, lambda s: s.set_col_width(col, width))


def set_col_width_range(path: str, sheet_ref: object, min_col: int, max_col: int, width: float) -> None:
    _with_sheet(path, sheet_ref, lambda s: s.set_col_width_range(min_col, max_col, width))


def get_col_width(path: str, sheet_ref: object, col: int) -> float:
    return Book.open(path).sheet(sheet_ref).get_col_width(col)


def set_row_height(path: str, sheet_ref: object, row: int, height: float) -> None:
    _with_sheet(path, sheet_ref, lambda s: s.set_row_height(row, height))


def set_row_visible(path: str, sheet_ref: object, row: int, visible: bool) -> None:
    _with_sheet(path, sheet_ref, lambda s: s.set_row_visible(row, visible))


def set_col_visible(path: str, sheet_ref: object, col: int, visible: bool) -> None:
    _with_sheet(path, sheet_ref, lambda s: s.set_col_visible(col, visible))


def is_row_hidden(path: str, sheet_ref: object, row: int) -> bool:
    return Book.open(path).sheet(sheet_ref).is_row_hidden(row)


def freeze_panes(path: str, sheet_ref: object, ref: str) -> None:
    _with_sheet(path, sheet_ref, lambda s: s.freeze_panes(ref))


def auto_filter(path: str, sheet_ref: object, ref: str) -> None:
    _with_sheet(path, sheet_ref, lambda s: s.auto_filter(ref))


def move_range(path: str, sheet_ref: object, from_ref: str, to_ref: str) -> None:
    _with_sheet(path, sheet_ref, lambda s: s.move_range(from_ref, to_ref))


def replace_text(path: str, sheet_ref: object, old: str, new: str) -> int:
    b = Book.open(path)
    n = b.sheet(sheet_ref).replace(old, new)
    b.save()
    return n


def group_rows(path: str, sheet_ref: object, r1: int, r2: int, level: int) -> None:
    _with_sheet(path, sheet_ref, lambda s: s.group_rows(r1, r2, level))


def group_cols(path: str, sheet_ref: object, c1: int, c2: int, level: int) -> None:
    _with_sheet(path, sheet_ref, lambda s: s.group_cols(c1, c2, level))


def collapse_rows(path: str, sheet_ref: object, r1: int, r2: int) -> None:
    _with_sheet(path, sheet_ref, lambda s: s.collapse_rows(r1, r2))


def expand_rows(path: str, sheet_ref: object, r1: int, r2: int) -> None:
    _with_sheet(path, sheet_ref, lambda s: s.expand_rows(r1, r2))


def set_outline_summary(path: str, sheet_ref: object, below: bool) -> None:
    _with_sheet(path, sheet_ref, lambda s: s.set_outline_summary(below))


def new_named_style(path: str, sheet_ref: object, name: str, style: Style) -> str:
    b = Book.open(path)
    got = b.sheet(sheet_ref).new_named_style(name, style)
    b.save()
    return got


def set_named_style(path: str, sheet_ref: object, ref: str, name: str) -> None:
    _with_sheet(path, sheet_ref, lambda s: s.set_named_style(ref, name))


def get_named_styles(path: str, sheet_ref: object) -> list[NamedStyleRef]:
    return Book.open(path).sheet(sheet_ref).get_named_styles()


def set_defined_name(path: str, name: str, ref: str, local_sheet_id: Optional[int] = None) -> None:
    b = Book.open(path)
    b.set_defined_name(name, ref, local_sheet_id)
    b.save()


def delete_defined_name(path: str, name: str, local_sheet_id: Optional[int] = None) -> None:
    b = Book.open(path)
    b.delete_defined_name(name, local_sheet_id)
    b.save()


def get_defined_name(path: str, name: str) -> Optional[str]:
    return Book.open(path).get_defined_name(name)


def set_doc_props(path: str, props: dict[str, str]) -> None:
    b = Book.open(path)
    b.set_doc_props(props)
    b.save()


def get_props(path: str) -> dict[str, str]:
    return Book.open(path).get_props()


def split_cell_name(cell: str) -> tuple[str, int]:
    from ._coords import split_cell_name as fn
    return fn(cell)


def join_cell_name(col: str, row: int) -> str:
    from ._coords import join_cell_name as fn
    return fn(col, row)


def column_name_to_number(name: str) -> int:
    from ._coords import column_name_to_number as fn
    return fn(name)


def column_number_to_name(num: int) -> str:
    from ._coords import column_number_to_name as fn
    return fn(num)


def cell_name_to_coordinates(cell: str) -> tuple[int, int]:
    from ._coords import cell_name_to_coordinates as fn
    return fn(cell)


def coordinates_to_cell_name(col: int, row: int, abs_ref: bool = False) -> str:
    from ._coords import coordinates_to_cell_name as fn
    return fn(col, row, abs_ref)


def get_rows(path: str, sheet_ref: object) -> list[list[str]]:
    return Book.open(path).sheet(sheet_ref).get_rows()


def set_sheet_data(path: str, sheet_ref: object, rows) -> None:
    """以 A1 为左上角整块写入二维数据（get_sheet_data 的写入端）。"""
    data = [list(r) for r in rows]
    if not data:
        return
    ncols = max((len(r) for r in data), default=0)
    if ncols == 0:
        return
    ref = f"A1:{column_number_to_name(ncols)}{len(data)}"
    _with_sheet(path, sheet_ref, lambda s: s.set_range(ref, data))


SetSheetData = set_sheet_data


def set_sheet_visible(path: str, name: str, state: str = "visible") -> None:
    b = Book.open(path)
    b.set_sheet_visible(name, state)
    b.save()


def get_sheet_visible(path: str, name: str) -> str:
    return Book.open(path).get_sheet_visible(name)


def get_workbook_protection(path: str):
    return Book.open(path).get_workbook_protection()


def copy_style(path: str, sheet_ref: object, from_ref: str, to_ref: str) -> None:
    _with_sheet(path, sheet_ref, lambda s: s.copy_style(from_ref, to_ref))


GetRows = get_rows
SetSheetVisible = set_sheet_visible
GetSheetVisible = get_sheet_visible
GetWorkbookProtection = get_workbook_protection
CopyStyle = copy_style
