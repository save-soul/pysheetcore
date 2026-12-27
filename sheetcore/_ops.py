"""Row/column insertion & deletion, range shifting, widths/heights and merges."""

from __future__ import annotations

import re
from typing import Optional

from ._cell import set_cell_contents
from ._coords import (
    MAX_COLUMN,
    SheetCoreError,
    col_letters_to_num0,
    col_num0_to_letters,
    new_range_rect,
    parse_cell_ref,
    ref_of,
)
from ._formula import shift_formula_in_cell
from ._pkg import part_rls, rel_infos, resolve_part, set_text, text_of
from ._xml import attr_of, remove_attr, set_attr

_ROW_TAG_RE = re.compile(r'(<row\b[^>]*\br=")(\d+)(")')
_CELL_FULL_RE = re.compile(r'(?s)<c\b[^>]*\br="([A-Za-z]+)(\d+)"[^>]*?(?:/>|>(.*?)</c>)')
_ROW_FULL_RE = re.compile(r'(?s)<row\b[^>]*\br="(\d+)"[^>]*?(?:/>|>(.*?)</row>)')
_ROW_OPEN_RE = re.compile(r'<row\b[^>]*\br="(\d+)"')
_SD_RE = re.compile(r"(?s)(<sheetData\b[^>]*>)(.*?)(</sheetData>)")
_MERGE_REF_RE = re.compile(r'(<mergeCell\b[^>]*\bref=")([^"]+)(")')
_PRINT_AREA_RE = re.compile(r'(?s)(<definedName\b[^>]*\bname="_xlnm\.Print_Area"[^>]*>)([^<]*)(</definedName>)')
_ROW_BRK_RE = re.compile(r'(<brk\b[^>]*\bid=")(\d+)(")')
_COL_BRK_RE = re.compile(r'(<brk\b[^>]*\bid=")(\d+)("[^>]*\baxis="1")')
_COL_DEF_RE = re.compile(r'(<col\b[^>]*\bmin=")(\d+)("[^>]*\bmax=")(\d+)(")')
_R_ATTR_RE = re.compile(r'\br="[A-Za-z]+\d+"')

_RE_DRAWING_ANCHOR = re.compile(r"(?s)<(?:xdr:)?(?:oneCellAnchor|twoCellAnchor)\b.*?</(?:xdr:)?(?:oneCellAnchor|twoCellAnchor)>")
_RE_ANCHOR_FROM = re.compile(r"(?s)<(?:xdr:)?from\b.*?</(?:xdr:)?from>")
_RE_ANCHOR_BLOCK = re.compile(r"(?s)<(?:xdr:)?(?:from|to)\b.*?</(?:xdr:)?(?:from|to)>")
_RE_ANCHOR_COL = re.compile(r"(<(?:xdr:)?col>)(\d+)(</(?:xdr:)?col>)")
_RE_ANCHOR_ROW = re.compile(r"(<(?:xdr:)?row>)(\d+)(</(?:xdr:)?row>)")


def ws_max_row(ws: str) -> int:
    nums = [int(m.group(1)) for m in _ROW_OPEN_RE.finditer(ws)]
    for m in _CELL_FULL_RE.finditer(ws):
        nums.append(int(m.group(2)))
    return max(nums, default=0)


def ws_max_col(ws: str) -> int:
    cols = []
    for m in _CELL_FULL_RE.finditer(ws):
        try:
            cols.append(col_letters_to_num0(m.group(1)) + 1)
        except SheetCoreError:
            pass
    for m in _COL_DEF_RE.finditer(ws):
        cols.append(int(m.group(4)))
    return max(cols, default=0)


def shift_ref(ref: str, pivot: int, delta: int) -> str:
    parts = ref.split(":")
    for i, p in enumerate(parts):
        try:
            r0, c0 = parse_cell_ref(p.strip().replace("$", ""))
        except SheetCoreError:
            continue
        row1 = r0 + 1
        if row1 >= pivot:
            row1 = max(row1 + delta, 1)
        parts[i] = col_num0_to_letters(c0) + str(row1)
    return ":".join(parts)


def shift_ref_cols_only(ref: str, pivot: int, delta: int) -> str:
    parts = ref.split(":")
    for i, p in enumerate(parts):
        try:
            r0, c0 = parse_cell_ref(p.strip().replace("$", ""))
        except SheetCoreError:
            continue
        col1 = c0 + 1
        if col1 >= pivot:
            col1 = max(col1 + delta, 1)
        parts[i] = col_num0_to_letters(col1 - 1) + str(r0 + 1)
    return ":".join(parts)


def shift_row_tags(ws: str, pivot: int, delta: int) -> str:
    def repl(m: re.Match[str]) -> str:
        r = int(m.group(2))
        if r >= pivot:
            r += delta
            if r < 1:
                return ""
        return m.group(1) + str(r) + m.group(3)

    return _ROW_TAG_RE.sub(repl, ws)


def shift_cell_row_refs(ws: str, pivot: int, delta: int, del_rows: Optional[tuple[int, int]]) -> str:
    def repl(m: re.Match[str]) -> str:
        letters, row_str = m.group(1), m.group(2)
        row = int(row_str)
        if row >= pivot:
            row += delta
            if row < 1:
                return ""
        new_ref = letters + str(row)
        out = _R_ATTR_RE.sub(f'r="{new_ref}"', m.group(0), count=1)
        if "<f" in out:
            out = shift_formula_in_cell(out, pivot, 0, delta, 0, del_rows, None)
        return out

    return _CELL_FULL_RE.sub(repl, ws)


def delete_row_range(ws: str, row: int, n: int) -> str:
    def repl(m: re.Match[str]) -> str:
        r = int(m.group(1))
        return "" if row <= r < row + n else m.group(0)

    return _ROW_FULL_RE.sub(repl, ws)


def insert_empty_rows(ws: str, row: int, n: int) -> str:
    sd = _SD_RE.search(ws)
    if sd is None:
        return ws
    sd_open, sd_close = sd.start(1), sd.end() - len("</sheetData>")
    inner = ws[sd_open:sd_close]
    insert_at = sd_close
    for rm in _ROW_OPEN_RE.finditer(inner):
        if int(rm.group(1)) >= row:
            insert_at = sd_open + rm.start()
            break
    block = "".join(f'<row r="{row + i}"/>' for i in range(n))
    return ws[:insert_at] + block + ws[insert_at:]


def shift_merge_refs(ws: str, pivot: int, delta: int, cols_only: bool = False) -> str:
    def repl(m: re.Match[str]) -> str:
        fn = shift_ref_cols_only if cols_only else shift_ref
        return m.group(1) + fn(m.group(2), pivot, delta) + m.group(3)

    return _MERGE_REF_RE.sub(repl, ws)


def shift_print_area(ws: str, pivot: int, delta: int, cols_only: bool = False) -> str:
    def repl(m: re.Match[str]) -> str:
        fn = shift_ref_cols_only if cols_only else shift_ref
        return m.group(1) + fn(m.group(2), pivot, delta) + m.group(3)

    return _PRINT_AREA_RE.sub(repl, ws)


def shift_row_breaks(ws: str, pivot: int, delta: int) -> str:
    def repl(m: re.Match[str]) -> str:
        if 'axis="1"' in m.group(0):
            return m.group(0)
        v = int(m.group(2))
        if v >= pivot:
            v += delta
            if v < 1:
                return ""
        return m.group(1) + str(v) + m.group(3)

    return _ROW_BRK_RE.sub(repl, ws)


def shift_cell_col_refs(ws: str, pivot: int, delta: int, del_cols: Optional[tuple[int, int]]) -> str:
    def repl(m: re.Match[str]) -> str:
        letters, row_str = m.group(1), m.group(2)
        try:
            col = col_letters_to_num0(letters) + 1
        except SheetCoreError:
            return m.group(0)
        if delta < 0 and pivot <= col <= pivot - delta - 1:
            return ""
        new_col = col + delta if col >= pivot else col
        if new_col < 1:
            return ""
        new_ref = col_num0_to_letters(new_col - 1) + row_str
        out = _R_ATTR_RE.sub(f'r="{new_ref}"', m.group(0), count=1)
        if "<f" in out:
            out = shift_formula_in_cell(out, 0, pivot, 0, delta, None, del_cols)
        return out

    return _CELL_FULL_RE.sub(repl, ws)


def shift_col_defs(ws: str, pivot: int, delta: int) -> str:
    """平移 <col min max> 列定义，正确处理跨界区间。

    delta > 0：在 pivot 前插入 delta 列。
      - hi < pivot 的定义不动；
      - lo >= pivot 的定义整体右移；
      - lo < pivot <= hi 的跨界定义需扩尾 hi += delta（早期版本漏此分支，
        导致列宽定义不能覆盖新插入的列）。
    delta < 0：删除 [pivot, pivot - delta - 1] 列。
      - 与删除带相交的定义先切分、丢弃落在带内的部分；
      - 右侧剩余段整体左移 -delta（早期版本把整个定义直接左移，
        会与低列定义重叠，产生重复/非法的 <col>）。
    """
    if delta == 0:
        return ws
    del_lo, del_hi = (pivot, pivot - delta - 1) if delta < 0 else (0, -1)

    def repl(m: re.Match[str]) -> str:
        lo, hi = int(m.group(1)), int(m.group(2))
        whole = m.group(0)

        def make(a: int, b: int) -> str:
            return set_attr(set_attr(whole, "min", str(a)), "max", str(b))

        if delta > 0:
            if hi < pivot:
                return whole
            if lo >= pivot:
                lo += delta
                hi += delta
            else:
                hi += delta
            return make(lo, hi) if lo >= 1 else ""

        # 删除：拆成「删除带左侧」与「删除带右侧（左移后）」两段
        segs: list[tuple[int, int]] = []
        if lo < del_lo:
            segs.append((lo, min(hi, del_lo - 1)))
        if hi > del_hi:
            right = max(lo, del_hi + 1)
            segs.append((right + delta, hi + delta))
        return "".join(make(a, b) for a, b in segs if 1 <= a <= b)

    return _merge_adjacent_col_defs(_COL_TAG_RE.sub(repl, ws))


def _merge_adjacent_col_defs(ws: str) -> str:
    """合并区间相邻且属性完全相同的 <col> 定义，避免切分后残留冗余碎片。"""
    def norm(tag: str) -> str:
        return remove_attr(remove_attr(tag, "min"), "max")

    def merge_block(m: re.Match[str]) -> str:
        inner = m.group(1)
        matches = list(_COL_TAG_RE.finditer(inner))
        if len(matches) < 2:
            return m.group(0)
        out: list[str] = []
        pending = matches[0].group(0)
        pend_hi = int(matches[0].group(2))
        for t in matches[1:]:
            tag, lo, hi = t.group(0), int(t.group(1)), int(t.group(2))
            if lo == pend_hi + 1 and norm(tag) == norm(pending):
                pending = set_attr(pending, "max", str(hi))
                pend_hi = hi
            else:
                out.append(pending)
                pending, pend_hi = tag, hi
        out.append(pending)
        return m.group(0)[: m.start(1) - m.start(0)] + "".join(out) + m.group(0)[m.end(1) - m.start(0):]

    return re.sub(r"(?s)<cols>(.*?)</cols>", merge_block, ws)


def shift_col_breaks(ws: str, pivot: int, delta: int) -> str:
    def repl(m: re.Match[str]) -> str:
        v = int(m.group(2))
        if v >= pivot:
            v += delta
            if v < 1:
                return ""
        return m.group(1) + str(v) + m.group(3)

    return _COL_BRK_RE.sub(repl, ws)


def shift_drawing_anchors(drawing_xml: str, pivot: int, delta: int, del_band: Optional[tuple[int, int]], is_row: bool) -> str:
    def anchor_repl(anchor: str) -> str:
        if del_band is not None:
            fm = _RE_ANCHOR_FROM.search(anchor)
            if fm:
                col, row = anchor_col_row(fm.group(0))
                v = row if is_row else col
                if del_band[0] <= v + 1 <= del_band[1]:
                    return ""

        def block_repl(block: str) -> str:
            re_ = _RE_ANCHOR_ROW if is_row else _RE_ANCHOR_COL
            return re_.sub(
                lambda m: m.group(1)
                + str(max(int(m.group(2)) + delta, 0) if int(m.group(2)) + 1 >= pivot else int(m.group(2)))
                + m.group(3),
                block,
            )

        return _RE_ANCHOR_BLOCK.sub(block_repl, anchor)

    return _RE_DRAWING_ANCHOR.sub(anchor_repl, drawing_xml)


def anchor_col_row(block: str) -> tuple[int, int]:
    cm = _RE_ANCHOR_COL.search(block)
    rm = _RE_ANCHOR_ROW.search(block)
    return (int(cm.group(2)) if cm else 0, int(rm.group(2)) if rm else 0)


def shift_drawing_anchors_for_sheet(files: dict[str, bytes], sheet_part: str, pivot: int, delta: int, del_band: Optional[tuple[int, int]], is_row: bool) -> None:
    rels_part = part_rls(sheet_part)
    rels = text_of(files, rels_part)
    if not rels:
        return
    for r in rel_infos(rels):
        if "/relationships/drawing" in r["type"]:
            dw = resolve_part(sheet_part.rsplit("/", 1)[0], r["target"])
            if dw in files:
                set_text(files, dw, shift_drawing_anchors(text_of(files, dw), pivot, delta, del_band, is_row))


def shift_rows(ws: str, pivot: int, delta: int, del_rows: Optional[tuple[int, int]] = None) -> str:
    if delta == 0:
        return ws
    ws = shift_row_tags(ws, pivot, delta)
    ws = shift_cell_row_refs(ws, pivot, delta, del_rows)
    ws = shift_merge_refs(ws, pivot, delta)
    ws = shift_print_area(ws, pivot, delta)
    ws = shift_row_breaks(ws, pivot, delta)
    return ws


def shift_cols(ws: str, pivot: int, delta: int, del_cols: Optional[tuple[int, int]] = None) -> str:
    if delta == 0:
        return ws
    ws = shift_cell_col_refs(ws, pivot, delta, del_cols)
    ws = shift_merge_refs(ws, pivot, delta, cols_only=True)
    ws = shift_col_defs(ws, pivot, delta)
    ws = shift_col_breaks(ws, pivot, delta)
    ws = shift_print_area(ws, pivot, delta, cols_only=True)
    return ws


def insert_rows(files: dict[str, bytes], part: str, row: int, n: int) -> None:
    if row < 1 or n < 1:
        raise SheetCoreError("row 须 >=1 且 n 须 >=1")
    ws = text_of(files, part)
    mr = ws_max_row(ws)
    if row > mr + 1:
        raise SheetCoreError(f"插入行 {row} 超出表尾（当前最大行 {mr}，最多可在 {mr + 1} 处插入）")
    ws = insert_empty_rows(shift_rows(ws, row, n), row, n)
    set_text(files, part, ws)
    shift_drawing_anchors_for_sheet(files, part, row, n, None, True)


def remove_rows(files: dict[str, bytes], part: str, row: int, n: int) -> None:
    if row < 1 or n < 1:
        raise SheetCoreError("row 须 >=1 且 n 须 >=1")
    ws = text_of(files, part)
    mr = ws_max_row(ws)
    if row + n - 1 > mr:
        raise SheetCoreError(f"删除第 {row}~{row + n - 1} 行超出表尾（当前最大行 {mr}）")
    ws = delete_row_range(ws, row, n)
    del_rows = (row, row + n - 1)
    set_text(files, part, shift_rows(ws, row + n, -n, del_rows))
    shift_drawing_anchors_for_sheet(files, part, row, -n, del_rows, True)


def insert_cols(files: dict[str, bytes], part: str, col: int, n: int) -> None:
    if col < 1 or n < 1:
        raise SheetCoreError("col 须 >=1 且 n 须 >=1")
    ws = text_of(files, part)
    mc = ws_max_col(ws)
    if col > mc + 1:
        raise SheetCoreError(f"插入列 {col} 超出表尾（当前最大列 {mc}，最多可在 {mc + 1} 处插入）")
    set_text(files, part, shift_cols(ws, col, n))
    shift_drawing_anchors_for_sheet(files, part, col, n, None, False)


def remove_cols(files: dict[str, bytes], part: str, col: int, n: int) -> None:
    if col < 1 or n < 1:
        raise SheetCoreError("col 须 >=1 且 n 须 >=1")
    ws = text_of(files, part)
    mc = ws_max_col(ws)
    if col + n - 1 > mc:
        raise SheetCoreError(f"删除第 {col}~{col + n - 1} 列超出表尾（当前最大列 {mc}）")
    del_cols = (col, col + n - 1)
    set_text(files, part, shift_cols(ws, col, -n, del_cols))
    shift_drawing_anchors_for_sheet(files, part, col, -n, del_cols, False)


# ---------- Row/column properties ----------

def _modify_row_tag(ws: str, row: int, transform) -> str:
    pat = re.compile(r'(?s)(<row\b[^>]*\br="' + str(row) + r'"[^>]*?)(?:/>|>)')
    m = pat.search(ws)
    if m is None:
        sd = _SD_RE.search(ws)
        if sd is None:
            return ws
        inner_start, inner_end = sd.start(2), sd.end(2)
        inner = ws[inner_start:inner_end]
        at = inner_end
        for rm in _ROW_OPEN_RE.finditer(inner):
            if int(rm.group(1)) > row:
                at = inner_start + rm.start()
                break
        tag = transform(f'<row r="{row}"') + "/>"
        return ws[:at] + tag + ws[at:]
    head = transform(m.group(1))
    tail = "/>" if m.group(0).endswith("/>") else ">"
    return ws[: m.start()] + head + tail + ws[m.end() :]


def _modify_col_tag(ws: str, col: int, transform) -> str:
    pat = re.compile(r'(<col\b[^>]*\bmin="(\d+)"[^>]*\bmax="(\d+)"[^>]*?/>)')
    m = None
    for cand in pat.finditer(ws):
        if int(cand.group(2)) <= col <= int(cand.group(3)):
            m = cand
            break
    if m is None:
        return ws
    new_tag = transform(m.group(1))
    return ws[: m.start()] + new_tag + ws[m.end() :]


def set_row_height(ws: str, row: int, height: float) -> str:
    return _modify_row_tag(ws, row, lambda tag: set_attr(remove_attr(tag, "customHeight"), "ht", str(height)))


def set_row_visible(ws: str, row: int, visible: bool) -> str:
    def tr(tag: str) -> str:
        tag = remove_attr(tag, "hidden")
        return tag if visible else set_attr(tag, "hidden", "1")

    return _modify_row_tag(ws, row, tr)


def is_row_hidden(ws: str, row: int) -> bool:
    m = re.search(r'(?s)<row\b[^>]*?\br="' + str(row) + r'"[^>]*?(?:/>|>)', ws)
    return m is not None and attr_of(m.group(0), "hidden") in ("1", "true")


def collapse_rows(ws: str, r1: int, r2: int) -> str:
    if r1 < 1 or r2 < r1:
        raise SheetCoreError(f"折叠行区间非法: {r1}-{r2}")
    for r in range(r1, r2 + 1):
        ws = _modify_row_tag(ws, r, lambda tag: set_attr(remove_attr(tag, "hidden"), "hidden", "1"))
    if r1 > 1:
        ws = _modify_row_tag(ws, r1 - 1, lambda tag: set_attr(remove_attr(tag, "collapsed"), "collapsed", "1"))
    return ws


def expand_rows(ws: str, r1: int, r2: int) -> str:
    if r1 < 1 or r2 < r1:
        raise SheetCoreError(f"展开行区间非法: {r1}-{r2}")
    for r in range(r1, r2 + 1):
        ws = _modify_row_tag(ws, r, lambda tag: remove_attr(tag, "hidden"))
    if r1 > 1:
        ws = _modify_row_tag(ws, r1 - 1, lambda tag: remove_attr(tag, "collapsed"))
    return ws


def _insert_col_def(ws: str, min_col: int, max_col: int, attrs: dict[str, str]) -> str:
    tag = "<col min=\"" + str(min_col) + "\" max=\"" + str(max_col) + "\""
    for k, v in attrs.items():
        tag += f' {k}="{v}"'
    tag += "/>"
    # 先切分与 [min_col, max_col] 重叠的已有定义，避免出现重叠/非法的
    # <col> 区间（group_cols、set_col_visible 都经由此处）。
    ws = _strip_col_def_range(ws, min_col, max_col)
    if "<cols>" in ws:
        inner_start = ws.find("<cols>") + len("<cols>")
        end = ws.find("</cols>")
        inner = ws[inner_start:end]
        defs = [(int(m.group(1)), int(m.group(2)), m.group(0)) for m in _COL_TAG_RE.finditer(inner)]
        defs.append((min_col, max_col, tag))
        defs.sort(key=lambda x: x[0])
        return ws[:inner_start] + "".join(d[2] for d in defs) + ws[end:]
    sd = _SD_RE.search(ws)
    at = sd.start(1) if sd else ws.find("<sheetData")
    if at == -1:
        at = ws.rfind("</worksheet>")
    return ws[:at] + "<cols>" + tag + "</cols>" + ws[at:]


_COL_TAG_RE = re.compile(r'(?s)<col\b[^>]*\bmin="(\d+)"[^>]*\bmax="(\d+)"[^>]*?(?:/>|>.*?</col>)')


def _strip_col_def(ws: str, col: int) -> str:
    """Split/remove any <col> definition overlapping column ``col``."""
    return _strip_col_def_range(ws, col, col)


def _strip_col_def_range(ws: str, c1: int, c2: int) -> str:
    """Split/remove any <col> definition overlapping columns [c1, c2]."""
    def repl(m: re.Match[str]) -> str:
        lo, hi = int(m.group(1)), int(m.group(2))
        whole = m.group(0)
        gt = whole.find(">")
        open_tag = whole[: gt + 1]
        close = whole[gt + 1 :]
        if hi < c1 or lo > c2:
            return whole
        out = []
        if lo < c1:
            out.append(set_attr(set_attr(open_tag, "min", str(lo)), "max", str(c1 - 1)) + close)
        if hi > c2:
            out.append(set_attr(set_attr(open_tag, "min", str(c2 + 1)), "max", str(hi)) + close)
        return "".join(out)

    return _COL_TAG_RE.sub(repl, ws)


def set_col_width(ws: str, col: int, width: float) -> str:
    return _insert_col_def(_strip_col_def(ws, col), col, col, {"width": str(width), "customWidth": "1"})


def set_col_visible(ws: str, col: int, visible: bool) -> str:
    """只增删 hidden 属性，保留原有列宽/大纲级别等属性。

    早期版本先 _strip_col_def 删掉整段定义、隐藏时写入固定 width=9.140625，
    再次显示时定义已被删光，导致原列宽彻底丢失。
    """
    target = ""
    for m in _COL_TAG_RE.finditer(ws):
        if int(m.group(1)) <= col <= int(m.group(2)):
            target = m.group(0)
            break
    if not target:
        if visible:
            return ws
        return _insert_col_def(ws, col, col, {"hidden": "1"})

    tag = set_attr(set_attr(target, "min", str(col)), "max", str(col))
    tag = remove_attr(tag, "hidden") if visible else set_attr(tag, "hidden", "1")
    ws = _strip_col_def_range(ws, col, col)
    if "<cols>" not in ws:
        return _insert_col_def(ws, col, col, {}).replace(
            f'<col min="{col}" max="{col}"/>', tag)
    inner_start = ws.find("<cols>") + len("<cols>")
    end = ws.find("</cols>")
    inner = ws[inner_start:end]
    defs = [(int(m.group(1)), int(m.group(2)), m.group(0)) for m in _COL_TAG_RE.finditer(inner)]
    defs.append((col, col, tag))
    defs.sort(key=lambda x: x[0])
    return ws[:inner_start] + "".join(d[2] for d in defs) + ws[end:]


def get_col_width(ws: str, col: int) -> float:
    for cand in _COL_TAG_RE.finditer(ws):
        if int(cand.group(1)) <= col <= int(cand.group(2)):
            w = attr_of(cand.group(0), "width")
            try:
                return float(w)
            except ValueError:
                return 0.0
    return 0.0


def set_col_width_range(ws: str, c1: int, c2: int, width: float) -> str:
    if c1 > c2:
        c1, c2 = c2, c1
    ws = _strip_col_def_range(ws, c1, c2)
    return _insert_col_def(ws, c1, c2, {"width": str(width), "customWidth": "1"})


def merge_cells(ws: str, ref: str) -> str:
    rc = new_range_rect(ref)
    if rc.h * rc.w <= 1:
        raise SheetCoreError(f"合并区域须至少包含 2 个单元格: {ref!r}")
    norm = f"{ref_of(rc.top, rc.col)}:{ref_of(rc.top + rc.h - 1, rc.col + rc.w - 1)}"
    m = re.search(r"(?s)<mergeCells\b[^>]*>(.*?)</mergeCells>", ws)
    if m:
        entries = re.findall(r'<mergeCell\b[^>]*\bref="[^"]*"[^>]*/>', m.group(1))
        if norm in [attr_of(e, "ref") for e in entries]:
            return ws
        block = "<mergeCells count=\"" + str(len(entries) + 1) + "\">" + m.group(1) + f'<mergeCell ref="{norm}"/></mergeCells>'
        return ws[: m.start()] + block + ws[m.end() :]
    block = f'<mergeCells count="1"><mergeCell ref="{norm}"/></mergeCells>'
    anchors = ["<pageMargins", "<pageSetup", "<headerFooter", "<drawing", "</worksheet>"]
    for a in anchors:
        i = ws.find(a)
        if i != -1:
            return ws[:i] + block + ws[i:]
    return ws + block


def unmerge_cells(ws: str, ref: str) -> str:
    m = re.search(r"(?s)<mergeCells\b[^>]*>(.*?)</mergeCells>", ws)
    if m is None:
        return ws
    entries = re.findall(r'<mergeCell\b[^>]*\bref="([^"]*)"[^>]*/>', m.group(1))
    norm = new_range_rect(ref)
    keep = []
    for e in entries:
        try:
            r = new_range_rect(e)
        except SheetCoreError:
            keep.append(e)
            continue
        if (r.top, r.col, r.h, r.w) == (norm.top, norm.col, norm.h, norm.w):
            continue
        keep.append(e)
    if not keep:
        return ws[: m.start()] + ws[m.end() :]
    body = "".join(f'<mergeCell ref="{x}"/>' for x in keep)
    block = f'<mergeCells count="{len(keep)}">' + body + "</mergeCells>"
    return ws[: m.start()] + block + ws[m.end() :]


def get_merge_cells(ws: str) -> list[str]:
    return re.findall(r'<mergeCell\b[^>]*\bref="([^"]*)"', ws)


def freeze_panes(ws: str, ref: str) -> str:
    r, c = parse_cell_ref(ref)
    x_split, y_split = c, r
    top_left = ref
    pane = f'<pane xSplit="{x_split}" ySplit="{y_split}" topLeftCell="{top_left}" activePane="bottomRight" state="frozen"/>'
    selection = '<selection pane="bottomRight" activeCell="' + top_left + '" sqref="' + top_left + '"/>'
    view = "<sheetViews><sheetView workbookViewId=\"0\">" + pane + selection + "</sheetView></sheetViews>"
    if "<sheetViews>" in ws:
        ws = re.sub(r"(?s)<sheetViews>.*?</sheetViews>", view, ws, count=1)
    else:
        m = re.search(r"<sheetPr\b[^>]*?/>|<sheetPr\b[^>]*>.*?</sheetPr>|<worksheet\b[^>]*>", ws, re.S)
        if m:
            ws = ws[: m.end()] + view + ws[m.end() :]
    return ws


def auto_filter(ws: str, ref: str) -> str:
    block = f'<autoFilter ref="{ref}"/>'
    if "<autoFilter" in ws:
        return re.sub(r"<autoFilter\b[^>]*/?>", block, ws, count=1)
    anchors = ["<mergeCells", "<conditionalFormatting", "<dataValidations", "<hyperlinks", "<pageMargins", "</worksheet>"]
    for a in anchors:
        i = ws.find(a)
        if i != -1:
            return ws[:i] + block + ws[i:]
    return ws + block


def group_rows(ws: str, r1: int, r2: int, level: int) -> str:
    for r in range(r1, r2 + 1):
        ws = _modify_row_tag(ws, r, lambda tag: set_attr(tag, "outlineLevel", str(level)))
    return ws


def group_cols(ws: str, c1: int, c2: int, level: int) -> str:
    return _insert_col_def(_strip_col_def(ws, c1), c1, c2, {"outlineLevel": str(level)})


def _remap_formula_for_move(formula: str, src, dr: int, dc: int) -> str:
    """Shift references inside ``src`` by (dr, dc), leaving other references intact."""
    from ._formula import is_cell_ref
    from ._xml import xml_unescape, safe_text

    out = []
    i = 0
    n = len(formula)
    while i < n:
        c = formula[i]
        if c in ('"', "'"):
            j = i + 1
            while j < n:
                if formula[j] == c:
                    if j + 1 < n and formula[j + 1] == c:
                        j += 2
                        continue
                    j += 1
                    break
                j += 1
            out.append(formula[i:j])
            i = j
            continue
        if c.isalnum() or c in "_$.":
            j = i
            while j < n and (formula[j].isalnum() or formula[j] in "_$."):
                j += 1
            ident = formula[i:j]
            if j < n and formula[j] == "(":
                out.append(ident)
                i = j
                continue
            if is_cell_ref(ident):
                try:
                    r0, c0 = parse_cell_ref(ident.replace("$", ""))
                except SheetCoreError:
                    out.append(ident)
                    i = j
                    continue
                if src.top <= r0 < src.top + src.h and src.col <= c0 < src.col + src.w:
                    nr, nc = r0 + dr + 1, c0 + dc + 1
                    ident = ("$" if ident.startswith("$") else "") + col_num0_to_letters(nc - 1) + ("$" if "$" in ident[1:] else "") + str(nr)
            out.append(ident)
            i = j
            continue
        out.append(c)
        i += 1
    return "".join(out)


def move_range(ws: str, from_ref: str, to_ref: str) -> str:
    src = new_range_rect(from_ref)
    dst = new_range_rect(to_ref)
    if dst.h != 1 or dst.w != 1:
        if src.h != dst.h or src.w != dst.w:
            raise SheetCoreError("源区域与目标形状不一致")
    dr, dc = dst.top - src.top, dst.col - src.col
    if dr == 0 and dc == 0:
        return ws
    cells = {}
    for m in _CELL_FULL_RE.finditer(ws):
        try:
            r0, c0 = parse_cell_ref(m.group(1) + m.group(2))
        except SheetCoreError:
            continue
        cells[(r0, c0)] = m.group(0)
    ops = []
    for r in range(src.top, src.top + src.h):
        for c in range(src.col, src.col + src.w):
            ops.append((r, c, ""))
    for (r0, c0), xml in cells.items():
        if src.top <= r0 < src.top + src.h and src.col <= c0 < src.col + src.w:
            new_r, new_c = r0 + dr, c0 + dc
            new_ref = ref_of(new_r, new_c)
            xml = _R_ATTR_RE.sub(f'r="{new_ref}"', xml, count=1)
            if "<f" in xml:
                from ._xml import safe_text, xml_unescape
                f_re = re.compile(r"(?s)(<f\b[^>]*>)(.*?)(</f>)")
                def f_repl(m: re.Match[str]) -> str:
                    return m.group(1) + safe_text(_remap_formula_for_move(xml_unescape(m.group(2)), src, dr, dc)) + m.group(3)
                xml = f_re.sub(f_repl, xml)
            ops.append((new_r, new_c, xml))
    return set_cell_contents(ws, ops)


def replace_text_in_xml(xml: str, old: str, new: str) -> tuple[str, int]:
    """Replace literal text inside <t>...</t> nodes, preserving attributes."""
    if not old:
        return xml, 0
    from ._xml import safe_text, xml_unescape
    count = 0

    def repl(m: re.Match[str]) -> str:
        nonlocal count
        raw, attrs = m.group(2), m.group(1)
        txt = xml_unescape(raw)
        n = txt.count(old)
        if n == 0:
            return m.group(0)
        count += n
        return "<t" + attrs + ">" + safe_text(txt.replace(old, new)) + "</t>"

    return re.sub(r"(?s)<t\b([^>]*)>(.*?)</t>", repl, xml), count
