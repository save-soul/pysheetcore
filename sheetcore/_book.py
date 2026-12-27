"""Book / Sheet / Range object API and module-level file helpers."""

from __future__ import annotations

import datetime as _dt
import os
import re
from dataclasses import dataclass
from typing import Any, Iterable, Optional

SHEET_VISIBLE = "visible"
SHEET_HIDDEN = "hidden"
SHEET_VERY_HIDDEN = "veryHidden"


@dataclass
class WorkbookProtection:
    lock_structure: bool = False
    lock_windows: bool = False
    lock_revision: bool = False
    password_hash: str = ""

from ._cell import (
    CellType,
    SharedStrings,
    cell_formula,
    cell_style_index,
    cell_type,
    cell_value,
    iter_cells,
    replace_or_insert_cell,
    set_cell_contents,
    set_cell_in_map,
)
from ._coords import (
    MAX_COLUMN,
    MAX_ROW,
    SheetCoreError,
    column_name_to_number,
    coordinates_to_cell_name,
    new_range_rect,
    parse_cell_ref,
    ref_of,
    rect_cells,
)
from ._ops import (
    auto_filter,
    collapse_rows,
    expand_rows,
    freeze_panes,
    get_col_width,
    get_merge_cells,
    group_cols,
    group_rows,
    insert_cols,
    insert_empty_rows,
    insert_rows,
    is_row_hidden,
    merge_cells,
    move_range,
    remove_cols,
    remove_rows,
    replace_text_in_xml,
    set_col_visible,
    set_col_width,
    set_col_width_range,
    set_row_height,
    set_row_visible,
    unmerge_cells,
)
from ._pkg import (
    NS_MAIN,
    NS_REL_DOC,
    add_sheet_in_map,
    blank_workbook_map,
    delete_sheet_in_map,
    ensure_styles_part,
    move_sheet_in_map,
    next_rid,
    read_zip,
    rename_sheet_in_map,
    resolve_sheet,
    set_text,
    sheet_infos,
    text_of,
    validate_sheet_name,
    write_zip,
)
from ._styles import (
    AlignmentStyle,
    BorderSide,
    BorderStyle,
    FillStyle,
    FontStyle,
    NamedStyleRef,
    Style,
    apply_named_style,
    apply_style_to_styles_xml,
    get_cell_style,
    list_named_styles,
    lookup_named_style_xf,
    set_cell_style_attr_in_ws,
    set_outline_summary,
)


def _excel_serial(value: Any) -> float:
    if isinstance(value, _dt.datetime):
        base = _dt.datetime(1899, 12, 30)
        return (value - base).total_seconds() / 86400.0
    if isinstance(value, _dt.date):
        return (value - _dt.date(1899, 12, 30)).days
    if isinstance(value, _dt.time):
        return (value.hour * 3600 + value.minute * 60 + value.second) / 86400.0
    raise SheetCoreError(f"不支持的时间类型: {type(value).__name__}")


class Cell:
    """Lightweight handle to one cell of a Sheet."""

    def __init__(self, sheet: "Sheet", ref: str):
        self.sheet = sheet
        self.ref = ref

    @property
    def value(self) -> Any:
        return self.sheet.get_cell_value(self.ref)

    @value.setter
    def value(self, v: Any) -> None:
        self.sheet.set_cell_value(self.ref, v)

    @property
    def formula(self) -> str:
        return self.sheet.get_cell_formula(self.ref)

    @formula.setter
    def formula(self, f: str) -> None:
        self.sheet.set_cell_formula(self.ref, f)

    @property
    def style(self) -> Style:
        return self.sheet.get_cell_style(self.ref)

    @style.setter
    def style(self, s: Style) -> None:
        self.sheet.set_cell_style(self.ref, s)

    @property
    def type(self) -> str:
        return self.sheet.get_cell_type(self.ref)


class Range:
    """Handle to a rectangular cell range."""

    def __init__(self, sheet: "Sheet", ref: str):
        self.sheet = sheet
        self.ref = ref

    @property
    def values(self) -> list[list[Any]]:
        return self.sheet.get_range(self.ref)

    @values.setter
    def values(self, rows: Iterable[Iterable[Any]]) -> None:
        self.sheet.set_range(self.ref, rows)

    def set_style(self, style: Style) -> int:
        return self.sheet.set_cell_style_range(self.ref, style)


class Sheet:
    """Worksheet handle backed by the owning Book's in-memory part map."""

    def __init__(self, book: "Book", ref: str, part: str):
        self.book = book
        self.ref = ref
        self.part = part

    @property
    def name(self) -> str:
        return resolve_sheet(self.book.files, self.ref)[1]

    @property
    def index(self) -> int:
        return resolve_sheet(self.book.files, self.ref)[2]

    @property
    def xml(self) -> str:
        return text_of(self.book.files, self.part)

    @xml.setter
    def xml(self, value: str) -> None:
        set_text(self.book.files, self.part, value)

    @property
    def sst(self) -> SharedStrings:
        return self.book.sst

    def cell(self, ref: str) -> Cell:
        return Cell(self, ref)

    def range(self, ref: str) -> Range:
        return Range(self, ref)

    # ---- Cell reading ----
    def get_cell_value(self, ref: str) -> Any:
        return cell_value(self.book.files, self.xml, ref)

    def get_cell(self, ref: str) -> str:
        v = self.get_cell_value(ref)
        return "" if v is None else str(v)

    def get_cell_formula(self, ref: str) -> str:
        return cell_formula(self.xml, ref)

    def get_cell_type(self, ref: str) -> str:
        return cell_type(self.xml, ref)

    def get_cell_style_index(self, ref: str) -> int:
        return cell_style_index(self.xml, ref)

    def get_cell_style(self, ref: str) -> Style:
        return get_cell_style(ensure_styles_part(self.book.files), self.get_cell_style_index(ref))

    def get_range(self, ref: str) -> list[list[Any]]:
        rc = new_range_rect(ref)
        return [
            [self.get_cell_value(ref_of(rc.top + r, rc.col + c)) for c in range(rc.w)]
            for r in range(rc.h)
        ]

    def get_sheet_data(self) -> list[list[Any]]:
        ws = self.xml
        cells = iter_cells(ws)
        if not cells:
            return []
        max_r = -1
        max_c = -1
        mapped: dict[tuple[int, int], Any] = {}
        for ref in cells:
            r0, c0 = parse_cell_ref(ref)
            max_r, max_c = max(max_r, r0), max(max_c, c0)
            v = cell_value(self.book.files, ws, ref)
            if v is not None:
                mapped[(r0, c0)] = v
        return [[mapped.get((r, c)) for c in range(max_c + 1)] for r in range(max_r + 1)]

    # ---- Cell writing ----
    def _write(self, ref: str, ct: CellType, value: str, result: str = "",
               array_ref: str = "") -> None:
        set_cell_in_map(self.book.files, self.part, ref, ct, value, result, self.sst, array_ref)

    def set_cell_value(self, ref: str, value: Any) -> None:
        if value is None:
            return
        if isinstance(value, bool):
            self.set_cell_bool(ref, value)
        elif isinstance(value, (int, float)):
            self.set_cell_numeric(ref, value)
        elif isinstance(value, (_dt.datetime, _dt.date, _dt.time)):
            self.set_cell_time(ref, value)
        elif isinstance(value, str):
            self.set_cell_str(ref, value)
        else:
            self.set_cell_str(ref, str(value))

    def set_cell_str(self, ref: str, value: str) -> None:
        self._write(ref, CellType.STRING, str(value))

    def set_cell_inline(self, ref: str, value: str) -> None:
        self._write(ref, CellType.INLINE, str(value))

    def set_cell_int(self, ref: str, value: int) -> None:
        self._write(ref, CellType.NUMERIC, str(int(value)))

    def set_cell_numeric(self, ref: str, value: float) -> None:
        if isinstance(value, float) and value.is_integer():
            s = str(int(value))
        else:
            s = repr(float(value))
        self._write(ref, CellType.NUMERIC, s)

    def set_cell_default(self, ref: str, value: str) -> None:
        self._write(ref, CellType.DEFAULT, str(value))

    def set_cell_bool(self, ref: str, value: bool) -> None:
        self._write(ref, CellType.BOOL, "1" if value else "0")

    def set_cell_time(self, ref: str, value: Any) -> None:
        self._write(ref, CellType.NUMERIC, repr(_excel_serial(value)))

    def set_cell_formula(self, ref: str, formula: str, result: str = "") -> None:
        self._write(ref, CellType.FORMULA, formula.lstrip("="), result)

    def set_cell_array_formula(self, ref: str, formula: str, result: str = "",
                               array_ref: Optional[str] = None) -> None:
        """写入数组公式（<f t="array" ref="...">）。

        array_ref 为数组公式作用区域，默认取 ref 自身（单格数组公式）。
        """
        self._write(ref, CellType.FORMULA, formula.lstrip("="), result,
                    array_ref or ref)

    def set_range(self, ref: str, rows: Iterable[Iterable[Any]]) -> None:
        rc = new_range_rect(ref)
        data = [list(r) for r in rows]
        if len(data) > rc.h or any(len(r) > rc.w for r in data):
            raise SheetCoreError(f"写入数据超出区域 {ref!r} 的形状 ({rc.h}x{rc.w})")
        ops = []
        for r, row in enumerate(data):
            for c, v in enumerate(row):
                if v is None:
                    continue
                cell_ref = ref_of(rc.top + r, rc.col + c)
                if isinstance(v, bool):
                    ct, val = CellType.BOOL, "1" if v else "0"
                elif isinstance(v, (int, float)):
                    ct, val = CellType.NUMERIC, str(int(v)) if isinstance(v, int) or float(v).is_integer() else repr(float(v))
                elif isinstance(v, (_dt.datetime, _dt.date, _dt.time)):
                    ct, val = CellType.NUMERIC, repr(_excel_serial(v))
                elif isinstance(v, str) and v.startswith("="):
                    ct, val = CellType.FORMULA, v[1:]
                else:
                    ct, val = CellType.STRING, str(self.sst.ensure(str(v)))
                t_attr = {
                    CellType.BOOL: ' t="b"',
                    # 无缓存结果的公式不写 t="str"，且公式应落在 <f> 而非 <v>
                    CellType.FORMULA: "",
                    CellType.STRING: ' t="s"',
                }.get(ct, "")
                ops.append((rc.top + r, rc.col + c, self._cell_xml(cell_ref, t_attr, val, ct)))
        self.xml = set_cell_contents(self.xml, ops)

    @staticmethod
    def _cell_xml(cell_ref: str, t_attr: str, val: str, ct: CellType = CellType.STRING) -> str:
        from ._xml import safe_text
        if ct == CellType.FORMULA:
            return f'<c r="{cell_ref}" s="0"{t_attr}><f>{safe_text(val)}</f></c>'
        return f'<c r="{cell_ref}" s="0"{t_attr}><v>{safe_text(val)}</v></c>'

    def set_cell_style(self, ref: str, style: Style) -> int:
        return self.set_cell_style_range(ref, style)

    def set_cell_style_range(self, ref: str, style: Style) -> int:
        styles_xml = ensure_styles_part(self.book.files)
        new_styles, idx = apply_style_to_styles_xml(styles_xml, style)
        set_text(self.book.files, "xl/styles.xml", new_styles)
        ws = self.xml
        for cell_ref in rect_cells(ref):
            ws = set_cell_style_attr_in_ws(ws, cell_ref, idx)
        self.xml = ws
        return idx

    def set_cell_style_index(self, ref: str, idx: int) -> None:
        ws = self.xml
        for cell_ref in rect_cells(ref):
            ws = set_cell_style_attr_in_ws(ws, cell_ref, idx)
        self.xml = ws

    # ---- Named styles & outline ----
    def new_named_style(self, name: str, style: Style) -> str:
        if not name:
            raise SheetCoreError("命名样式名不能为空")
        styles_xml = ensure_styles_part(self.book.files)
        new_styles, _ = apply_named_style(styles_xml, name, style)
        set_text(self.book.files, "xl/styles.xml", new_styles)
        return name

    def set_named_style(self, ref: str, name: str) -> None:
        styles_xml = ensure_styles_part(self.book.files)
        idx = lookup_named_style_xf(styles_xml, name)
        ws = self.xml
        for cell_ref in rect_cells(ref):
            ws = set_cell_style_attr_in_ws(ws, cell_ref, idx)
        self.xml = ws

    def get_named_styles(self) -> list[NamedStyleRef]:
        return list_named_styles(ensure_styles_part(self.book.files))

    def set_outline_summary(self, below: bool) -> None:
        self.xml = set_outline_summary(self.xml, below)

    def collapse_rows(self, r1: int, r2: int) -> None:
        self.xml = collapse_rows(self.xml, r1, r2)

    def expand_rows(self, r1: int, r2: int) -> None:
        self.xml = expand_rows(self.xml, r1, r2)

    def is_row_hidden(self, row: int) -> bool:
        return is_row_hidden(self.xml, row)

    def group_rows(self, r1: int, r2: int, level: int) -> None:
        self.xml = group_rows(self.xml, r1, r2, level)

    def group_cols(self, c1: int, c2: int, level: int) -> None:
        self.xml = group_cols(self.xml, c1, c2, level)

    # ---- Rows / columns ----
    def insert_rows(self, row: int, n: int = 1) -> None:
        insert_rows(self.book.files, self.part, row, n)
        self.sst._sync()

    def remove_rows(self, row: int, n: int = 1) -> None:
        remove_rows(self.book.files, self.part, row, n)
        self.sst._sync()

    def insert_cols(self, col: int, n: int = 1) -> None:
        insert_cols(self.book.files, self.part, col, n)
        self.sst._sync()

    def remove_cols(self, col: int, n: int = 1) -> None:
        remove_cols(self.book.files, self.part, col, n)
        self.sst._sync()

    def set_col_width(self, col: int, width: float) -> None:
        self.xml = set_col_width(self.xml, col, width)

    def set_col_width_range(self, c1: int, c2: int, width: float) -> None:
        self.xml = set_col_width_range(self.xml, c1, c2, width)

    def get_col_width(self, col: int) -> float:
        return get_col_width(self.xml, col)

    def set_row_height(self, row: int, height: float) -> None:
        self.xml = set_row_height(self.xml, row, height)

    def set_row_visible(self, row: int, visible: bool) -> None:
        self.xml = set_row_visible(self.xml, row, visible)

    def set_col_visible(self, col: int, visible: bool) -> None:
        self.xml = set_col_visible(self.xml, col, visible)

    # ---- Ranges / layout ----
    def merge_cells(self, ref: str) -> None:
        self.xml = merge_cells(self.xml, ref)

    def unmerge_cells(self, ref: str) -> None:
        self.xml = unmerge_cells(self.xml, ref)

    def get_merge_cells(self) -> list[str]:
        return get_merge_cells(self.xml)

    def freeze_panes(self, ref: str) -> None:
        self.xml = freeze_panes(self.xml, ref)

    def auto_filter(self, ref: str) -> None:
        self.xml = auto_filter(self.xml, ref)

    def move_range(self, from_ref: str, to_ref: str) -> None:
        self.xml = move_range(self.xml, from_ref, to_ref)

    def get_rows(self) -> list[list[str]]:
        """Return all rows as string matrices (matching Go's GetRows)."""
        from ._cell import cell_value
        from ._coords import parse_cell_ref

        ws = self.xml
        cells = iter_cells(ws)
        grouped: dict[int, list[tuple[int, str]]] = {}
        for ref in cells:
            r0, c0 = parse_cell_ref(ref)
            v = cell_value(self.book.files, ws, ref)
            if v is None:
                continue
            s = ("TRUE" if v else "FALSE") if isinstance(v, bool) else str(v)
            grouped.setdefault(r0, []).append((c0, s))
        if not grouped:
            return []
        max_r = max(grouped)
        # 按全局最大列号占位：早期版本只取 sorted(...) 的值、丢弃列号，
        # 中间空列被压缩，导致不同行的列错位（Go 版 extractRows 有 maxCol 占位）。
        max_c = max((c for cells in grouped.values() for c, _ in cells), default=-1)
        out: list[list[str]] = []
        for r in range(0, max_r + 1):
            row = [""] * (max_c + 1)
            for c, value in grouped.get(r, []):
                row[c] = ("TRUE" if value else "FALSE") if isinstance(value, bool) else value
            out.append(row)
        return out

    def copy_style(self, from_ref: str, to_ref: str) -> None:
        """Copy the style index of ``from_ref`` to ``to_ref`` on this sheet."""
        idx = cell_style_index(self.xml, from_ref)
        self.set_cell_style_index(to_ref, idx)

    def replace(self, old: str, new: str) -> int:
        ws, n = replace_text_in_xml(self.xml, old, new)
        self.xml = ws
        # Also replace in shared strings (workbook-wide table; only referenced strings change
        # visually, but shared strings are shared across sheets so we replace the table entries)
        ss = text_of(self.book.files, "xl/sharedStrings.xml")
        if ss and old:
            new_ss, n2 = replace_text_in_xml(ss, old, new)
            if n2:
                set_text(self.book.files, "xl/sharedStrings.xml", new_ss)
                self.sst._sync()
            n += n2
        return n


class Book:
    """In-memory OOXML workbook handle supporting faithful in-place editing."""

    def __init__(self, files: Optional[dict[str, bytes]] = None, infos: Optional[dict[str, Any]] = None, filename: Optional[str] = None):
        self.files: dict[str, bytes] = files if files is not None else blank_workbook_map()
        self.infos = infos or {}
        self.filename = filename
        self.sst = SharedStrings(self.files)

    @classmethod
    def open(cls, path: str) -> "Book":
        files, infos = read_zip(path)
        return cls(files, infos, path)

    @classmethod
    def create(cls) -> "Book":
        return cls()

    def save(self) -> None:
        if not self.filename:
            raise SheetCoreError("尚未指定文件名，请使用 save_as")
        write_zip(self.filename, self.files, self.infos)

    def save_as(self, path: str) -> None:
        write_zip(path, self.files, self.infos)
        self.filename = path

    @property
    def sheet_names(self) -> list[str]:
        return [s["name"] for s in sheet_infos(text_of(self.files, "xl/workbook.xml"))]

    def sheet(self, ref: object) -> Sheet:
        part, _, _, _ = resolve_sheet(self.files, ref)
        return Sheet(self, str(ref), part)

    def must_sheet(self, ref: object) -> Sheet:
        try:
            return self.sheet(ref)
        except SheetCoreError:
            return self.add_sheet(str(ref))

    def add_sheet(self, name: str) -> Sheet:
        part, _ = add_sheet_in_map(self.files, name)
        return Sheet(self, name, part)

    def new_sheet(self, name: str) -> int:
        return self.add_sheet(name).index

    def delete_sheet(self, ref: object) -> None:
        delete_sheet_in_map(self.files, ref)
        self.sst._sync()

    def remove_sheet(self, ref: object) -> None:
        self.delete_sheet(ref)

    def rename_sheet(self, old: object, new_name: str) -> None:
        rename_sheet_in_map(self.files, old, new_name)

    def move_sheet(self, ref: object, to_index: int) -> None:
        move_sheet_in_map(self.files, ref, to_index)

    def get_sheet_index(self, ref: object) -> int:
        return resolve_sheet(self.files, ref)[2]

    def sheet_exists(self, ref: object) -> bool:
        try:
            resolve_sheet(self.files, ref)
            return True
        except SheetCoreError:
            return False

    def set_sheet_visible(self, name: str, state: str = SHEET_VISIBLE) -> None:
        """Set workbook-level worksheet visibility: visible / hidden / veryHidden."""
        from ._xml import set_attr
        valid = (SHEET_VISIBLE, SHEET_HIDDEN, SHEET_VERY_HIDDEN, "")
        if state not in valid:
            raise SheetCoreError(f"无效的工作表可见状态: {state!r}")
        wb = text_of(self.files, "xl/workbook.xml")
        pat = re.compile(r'(?s)<sheet\b[^>]*\bname="' + re.escape(name) + r'"[^>]*/?>')
        m = pat.search(wb)
        if m is None:
            raise SheetCoreError(f"工作表 {name!r} 不存在")
        tag = m.group(0)
        tag = re.sub(r'\s+state="[^"]*"', "", tag)
        if state and state != SHEET_VISIBLE:
            tag = set_attr(tag, "state", state)
        set_text(self.files, "xl/workbook.xml", wb[: m.start()] + tag + wb[m.end() :])

    def get_sheet_visible(self, name: str) -> str:
        from ._xml import attr_of
        wb = text_of(self.files, "xl/workbook.xml")
        m = re.search(r'(?s)<sheet\b[^>]*\bname="' + re.escape(name) + r'"[^>]*/?>', wb)
        if m is None:
            raise SheetCoreError(f"工作表 {name!r} 不存在")
        return attr_of(m.group(0), "state") or SHEET_VISIBLE

    def get_workbook_protection(self) -> WorkbookProtection:
        from ._xml import attr_of
        wb = text_of(self.files, "xl/workbook.xml")
        m = re.search(r"(?s)<workbookProtection\b[^>]*/?>", wb)
        if m is None:
            return WorkbookProtection()
        tag = m.group(0)
        return WorkbookProtection(
            lock_structure=attr_of(tag, "lockStructure") == "1",
            lock_windows=attr_of(tag, "lockWindows") == "1",
            lock_revision=attr_of(tag, "lockRevision") == "1",
            password_hash=attr_of(tag, "workbookPassword"),
        )

    def set_defined_name(self, name: str, ref: str, local_sheet_id: Optional[int] = None) -> None:
        from ._xml import safe_attr, safe_text
        wb = text_of(self.files, "xl/workbook.xml")
        self.delete_defined_name(name, local_sheet_id)
        attrs = f' name="{safe_attr(name)}"'
        if local_sheet_id is not None:
            attrs += f' localSheetId="{local_sheet_id}"'
        entry = f"<definedName{attrs}>{safe_text(ref)}</definedName>"
        if "<definedNames>" in wb:
            wb = wb.replace("<definedNames>", "<definedNames>" + entry, 1)
        elif "<definedNames" in wb:
            m = re.search(r"(<definedNames\b[^>]*>)", wb)
            wb = wb[: m.end()] + entry + wb[m.end() :]
        else:
            wb = wb.replace("</workbook>", "<definedNames>" + entry + "</definedNames></workbook>", 1)
        set_text(self.files, "xl/workbook.xml", wb)

    def delete_defined_name(self, name: str, local_sheet_id: Optional[int] = None) -> None:
        wb = text_of(self.files, "xl/workbook.xml")
        pat = re.compile(r'(?s)<definedName\b([^>]*)>.*?</definedName>')
        def repl(m: re.Match[str]) -> str:
            attrs = m.group(1)
            nm = re.search(r'\bname="([^"]*)"', attrs)
            if not nm or nm.group(1) != name:
                return m.group(0)
            if local_sheet_id is not None:
                ls = re.search(r'\blocalSheetId="(\d+)"', attrs)
                if not ls or int(ls.group(1)) != local_sheet_id:
                    return m.group(0)
            return ""
        set_text(self.files, "xl/workbook.xml", pat.sub(repl, wb))

    def get_defined_name(self, name: str) -> Optional[str]:
        wb = text_of(self.files, "xl/workbook.xml")
        for m in re.finditer(r'(?s)<definedName\b([^>]*)>(.*?)</definedName>', wb):
            nm = re.search(r'\bname="([^"]*)"', m.group(1))
            if nm and nm.group(1) == name:
                from ._xml import xml_unescape
                return xml_unescape(m.group(2))
        return None

    def get_props(self) -> dict[str, str]:
        from ._xml import xml_unescape
        out = {}
        for part in ("docProps/core.xml", "docProps/app.xml"):
            xml = text_of(self.files, part)
            for m in re.finditer(r"(?s)<([A-Za-z0-9_:]+)>(.*?)</\1>", xml):
                out[m.group(1)] = xml_unescape(m.group(2))
        return out

    def set_doc_props(self, props: dict[str, str]) -> None:
        from ._xml import safe_text
        part = "docProps/core.xml"
        xml = text_of(self.files, part)
        if not xml:
            xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
                'xmlns:dc="http://purl.org/dc/elements/1.1/" '
                'xmlns:dcterms="http://purl.org/dc/terms/" '
                'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
                "</cp:coreProperties>"
            )
            set_text(self.files, part, xml)
            ct = text_of(self.files, "[Content_Types].xml")
            from ._pkg import insert_override_in_content_types
            set_text(self.files, "[Content_Types].xml", insert_override_in_content_types(
                ct, "/docProps/core.xml",
                "application/vnd.openxmlformats-package.core-properties+xml",
            ))
            rels = text_of(self.files, "_rels/.rels")
            rid = next_rid(rels)
            entry = (
                f'<Relationship Id="{rid}" '
                'Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" '
                'Target="docProps/core.xml"/>'
            )
            set_text(self.files, "_rels/.rels", rels.replace("</Relationships>", entry + "</Relationships>", 1))
        for k, v in props.items():
            tag = f"dc:{k}" if k in ("title", "subject", "creator", "description") else f"cp:{k}"
            elem = f"<{tag}>{safe_text(v)}</{tag}>"
            if re.search(r"<" + re.escape(tag) + r"\b[^>]*>.*?</" + re.escape(tag) + ">", xml, re.S):
                xml = re.sub(r"(?s)<" + re.escape(tag) + r"\b[^>]*>.*?</" + re.escape(tag) + ">", elem, xml, count=1)
            else:
                xml = xml.replace("</cp:coreProperties>", elem + "</cp:coreProperties>", 1)
        set_text(self.files, part, xml)

    def replace_text(self, old: str, new: str) -> int:
        count = 0
        for s in sheet_infos(text_of(self.files, "xl/workbook.xml")):
            part, _, _, _ = resolve_sheet(self.files, s["name"])
            ws, n = replace_text_in_xml(text_of(self.files, part), old, new)
            if n:
                set_text(self.files, part, ws)
            count += n
        ss = text_of(self.files, "xl/sharedStrings.xml")
        if ss and old:
            new_ss, n2 = replace_text_in_xml(ss, old, new)
            if n2:
                set_text(self.files, "xl/sharedStrings.xml", new_ss)
                self.sst._sync()
            count += n2
        return count

    # Mixins are attached by other modules to keep files focused.
    def copy_sheet(self, sheet_ref: object, new_name: str = "", **opts):
        from ._merge import book_copy_sheet
        return book_copy_sheet(self, sheet_ref, new_name, **opts)

    def copy_sheet_to(self, dst_file: str, sheet_ref: object, new_name: str = "", **opts):
        from ._merge import book_copy_sheet_to
        return book_copy_sheet_to(self, dst_file, sheet_ref, new_name, **opts)

    def merge(self, sources, **opts):
        from ._merge import book_merge
        return book_merge(self, sources, **opts)


# Attach extension methods to Sheet lazily via _extra/_media at import time in __init__.py


