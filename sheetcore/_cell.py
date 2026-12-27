"""Cell content editing, shared strings and cell value reading."""

from __future__ import annotations

import re
from enum import Enum
from typing import Optional

from ._coords import SheetCoreError, parse_cell_ref, ref_of
from ._pkg import (
    NS_MAIN,
    NS_REL_DOC,
    insert_override_in_content_types,
    next_rid,
    set_text,
    text_of,
)
from ._xml import attr_of, safe_attr, safe_text, xml_unescape

CT_SHARED_STRINGS = "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"
SS_PATH = "xl/sharedStrings.xml"


class CellType(str, Enum):
    STRING = "s"
    INLINE = "inlineStr"
    BOOL = "b"
    NUMERIC = "n"
    DEFAULT = "default"
    FORMULA = "f"


_SI_RE = re.compile(r"(?s)<si\b[^>]*>(.*?)</si>")
_T_RE = re.compile(r"(?s)<t\b[^>]*>(.*?)</t>")
_ROW_RE = re.compile(r'(?s)<row r="(\d+)"([^>]*)>(.*?)</row>')
_CELL_RE = re.compile(r'(?s)<c r="([A-Za-z]+)(\d+)"(?:\s[^>]*)?(?:/>|>.*?</c>)')
_SD_RE = re.compile(r"(?s)(<sheetData\b[^>]*>)(.*?)(</sheetData>)")
_SST_COUNT_RE = re.compile(r'(<sst\b[^>]*?\bcount=")(\d+)("\s+uniqueCount=")(\d+)(")')
_CELL_BY_REF_RE = re.compile(r'(?s)<c\b[^>]*\br="([^"]*)"[^>]*?(?:/>|>(?:(?!<c\b).)*?</c>)')


def extract_shared_strings(ss_xml: str) -> list[str]:
    out = []
    for m in _SI_RE.finditer(ss_xml):
        tm = _T_RE.search(m.group(1))
        out.append(xml_unescape(tm.group(1)) if tm else "")
    return out


def build_shared_strings(items: list[str]) -> str:
    body = "".join(
        f'<si><t xml:space="preserve">{safe_text(x)}</t></si>' for x in items
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<sst xmlns="{NS_MAIN}" count="{len(items)}" uniqueCount="{len(items)}">'
        + body + "</sst>"
    )


def bump_sst_counts(s: str) -> str:
    def repl(m: re.Match[str]) -> str:
        return m.group(1) + str(int(m.group(2)) + 1) + m.group(3) + str(int(m.group(4)) + 1) + m.group(5)

    return _SST_COUNT_RE.sub(repl, s, count=1)


def append_shared_string_item(s: str, value: str) -> str:
    end = s.rfind("</sst>")
    if end < 0:
        return build_shared_strings([value])
    item = f'<si><t xml:space="preserve">{safe_text(value)}</t></si>'
    return bump_sst_counts(s[:end] + item + s[end:])


def ensure_shared_strings_rel(files: dict[str, bytes]) -> None:
    if SS_PATH not in files:
        return
    rels_path = "xl/_rels/workbook.xml.rels"
    rels = text_of(files, rels_path)
    if not rels or "relationships/sharedStrings" in rels:
        return
    rid = next_rid(rels)
    entry = f'<Relationship Id="{rid}" Type="{NS_REL_DOC}/sharedStrings" Target="sharedStrings.xml"/>'
    set_text(files, rels_path, rels.replace("</Relationships>", entry + "</Relationships>", 1))


class SharedStrings:
    """Fingerprint-cached shared string table tied to a package's file map."""

    def __init__(self, files: dict[str, bytes]):
        self.files = files
        self.src: Optional[bytes] = None
        self.items: list[str] = []
        self.index: dict[str, int] = {}

    def _sync(self) -> None:
        data = self.files.get(SS_PATH)
        if data is None:
            self.src = None
            self.items = []
            self.index = {}
            return
        if self.src == data and self.index:
            return
        self.src = data
        self.items = extract_shared_strings(data.decode("utf-8"))
        self.index = {}
        for i, s in enumerate(self.items):
            if s not in self.index:
                self.index[s] = i

    def ensure(self, value: str) -> int:
        self._sync()
        if value in self.index:
            return self.index[value]
        data = self.files.get(SS_PATH)
        if data is not None:
            xml = append_shared_string_item(data.decode("utf-8"), value)
            idx = len(self.items)
            self.items.append(value)
        else:
            xml = build_shared_strings([value])
            idx = 0
            self.items = [value]
            set_text(
                self.files,
                "[Content_Types].xml",
                insert_override_in_content_types(text_of(self.files, "[Content_Types].xml"), "/" + SS_PATH, CT_SHARED_STRINGS),
            )
        set_text(self.files, SS_PATH, xml)
        ensure_shared_strings_rel(self.files)
        self.index[value] = idx
        self.src = self.files[SS_PATH]
        return idx


def set_cell_contents(ws: str, ops: list[tuple[int, int, str]]) -> str:
    """Rebuild only affected <row> elements. ops are (row0, col0, cell_xml)."""
    if not ops:
        return ws
    by_row: dict[int, list[tuple[int, int, str]]] = {}
    for op in ops:
        by_row.setdefault(op[0], []).append(op)
    rows: dict[int, str] = {}
    order: list[int] = []
    for m in _ROW_RE.finditer(ws):
        rn = int(m.group(1)) - 1
        attrs, inner = m.group(2), m.group(3)
        cells: dict[int, str] = {}
        cols: list[int] = []
        for cm in _CELL_RE.finditer(inner):
            try:
                _, c = parse_cell_ref(cm.group(1) + cm.group(2))
            except SheetCoreError:
                continue
            if c not in cells:
                cols.append(c)
            cells[c] = cm.group(0)
        cols.sort()
        for _, col, xml in by_row.get(rn, []):
            if xml == "":
                cells.pop(col, None)
                if col in cols:
                    cols.remove(col)
            else:
                if col not in cells:
                    cols.append(col)
                    cols.sort()
                cells[col] = xml
        by_row.pop(rn, None)
        rows[rn] = f'<row r="{rn + 1}"{attrs}>' + "".join(cells[c] for c in cols if c in cells) + "</row>"
        order.append(rn)
    for rn, lst in by_row.items():
        cols_map = {col: xml for _, col, xml in lst if xml}
        if not cols_map:
            continue
        cols = sorted(cols_map)
        rows[rn] = f'<row r="{rn + 1}">' + "".join(cols_map[c] for c in cols) + "</row>"
        order.append(rn)
    order.sort()
    sd = _SD_RE.search(ws)
    if sd is None:
        return ws
    return ws[: sd.start()] + sd.group(1) + "".join(rows[r] for r in order) + sd.group(3) + ws[sd.end() :]


def build_cell_xml(cell: str, t_attr: str, ct: CellType, value: str,
                   result: str = "", array_ref: str = "") -> str:
    prefix = f'<c r="{cell}"{t_attr}'
    if ct in (CellType.STRING, CellType.BOOL, CellType.NUMERIC, CellType.DEFAULT):
        if value == "":
            return prefix + "/>"
        return prefix + f"><v>{safe_text(value)}</v></c>"
    if ct == CellType.INLINE:
        return prefix + f'><is><t xml:space="preserve">{safe_text(value)}</t></is></c>'
    if ct == CellType.FORMULA:
        # 数组公式需 <f t="array" ref="区域">；普通公式为 <f>。
        f_attr = f' t="array" ref="{safe_attr(array_ref)}"' if array_ref else ""
        inner = f"<f{f_attr}>{safe_text(value)}</f>"
        if result:
            inner += f"<v>{safe_text(result)}</v>"
        return prefix + ">" + inner + "</c>"
    return prefix + "/>"


def extract_s_attr(c: str) -> str:
    m = re.search(r'\s+s="\d+"', c)
    return m.group(0) if m else ' s="0"'


def inject_s_attr(new_xml: str, s_attr: str) -> str:
    if ' s="' in new_xml:
        return re.sub(r'\s+s="\d+"', s_attr, new_xml, count=1)
    return re.sub(r'(<c\b[^>]*\br="[^"]*")', r"\1" + s_attr, new_xml, count=1)


def insert_cell_into_row(ws: str, row_num: int, new_cell: str) -> str:
    row_re = re.compile(r'(?s)<row\b[^>]*\br="' + str(row_num) + r'"[^>]*>(.*?)</row>')
    m = row_re.search(ws)
    if m:
        at = m.end() - len("</row>")
        return ws[:at] + new_cell + ws[at:]
    sd = _SD_RE.search(ws)
    if sd is None:
        wi = ws.rfind("</worksheet>")
        block = f'<sheetData><row r="{row_num}">{new_cell}</row></sheetData>'
        return ws[:wi] + block + ws[wi:] if wi != -1 else ws + block
    sd_open, sd_close = sd.start(1), sd.end() - len("</sheetData>")
    inner = ws[sd_open:sd_close]
    insert_at = sd_close
    row_open_re = re.compile(r'<row\b[^>]*\br="(\d+)"')
    for rm in row_open_re.finditer(inner):
        if int(rm.group(1)) > row_num:
            insert_at = sd_open + rm.start()
            break
    else:
        last_end = inner.rfind("</row>")
        if last_end != -1:
            insert_at = sd_open + last_end + len("</row>")
    return ws[:insert_at] + f'<row r="{row_num}">{new_cell}</row>' + ws[insert_at:]


def replace_or_insert_cell(ws: str, cell: str, new_xml: str) -> str:
    pat = re.compile(r'(?s)<c\b[^>]*\br="' + re.escape(cell) + r'"[^>]*?(?:/>|>(?:(?!<c\b).)*?</c>)')
    m = pat.search(ws)
    if m:
        new_xml = inject_s_attr(new_xml, extract_s_attr(m.group(0)))
        return ws[: m.start()] + new_xml + ws[m.end() :]
    new_xml = inject_s_attr(new_xml, ' s="0"')
    row0, _ = parse_cell_ref(cell)
    return insert_cell_into_row(ws, row0 + 1, new_xml)


def formula_t_attr(result: str) -> str:
    """公式结果缓存的类型：数值/布尔/空不加 t，文本结果才需要 t="str"。

    早期版本无条件写 t="str"，导致 <v>3</v> 被 Excel 当字符串缓存。
    与 Go 版 array_move.go:isTextFormulaResult 保持一致。
    """
    if result == "":
        return ""
    try:
        float(result)
        return ""
    except ValueError:
        pass
    if result.upper() in ("TRUE", "FALSE"):
        return ""
    return ' t="str"'


def set_cell_in_map(
    files: dict[str, bytes],
    part: str,
    cell: str,
    ct: CellType,
    value: str,
    result: str = "",
    sst: Optional[SharedStrings] = None,
    array_ref: str = "",
) -> None:
    ws = text_of(files, part)
    final_value = value
    t_attr = ""
    if ct == CellType.STRING:
        cache = sst or SharedStrings(files)
        final_value = str(cache.ensure(value))
        t_attr = ' t="s"'
    elif ct == CellType.INLINE:
        t_attr = ' t="inlineStr"'
    elif ct == CellType.BOOL:
        t_attr = ' t="b"'
    elif ct == CellType.FORMULA:
        t_attr = formula_t_attr(result)
        final_value = value.lstrip("=")
    new_xml = build_cell_xml(cell, t_attr, ct, final_value, result, array_ref)
    set_text(files, part, replace_or_insert_cell(ws, cell, new_xml))


def extract_cell_tag(ws: str, ref: str) -> Optional[str]:
    m = re.search(r'<c\b[^>]*\br="' + re.escape(ref) + r'"[^>]*', ws)
    return m.group(0) if m else None


def read_cell_xml(ws: str, ref: str) -> Optional[tuple[str, str]]:
    """Return (opening_tag, inner_xml) for an existing cell, or None."""
    m = re.search(r'(?s)<c\b[^>]*\br="' + re.escape(ref) + r'"[^>]*?(?:/>|>(.*?)</c>)', ws)
    if m is None:
        return None
    tag = m.group(0)
    tag = tag[: tag.find(">") + 1] if ">" in tag else tag
    return tag, (m.group(1) or "")


def typed_value(raw: str, t: str) -> object:
    raw = xml_unescape(raw)
    if t == "b":
        return raw in ("1", "true", "TRUE")
    if t == "s" or t == "str" or t == "inlineStr" or t == "e":
        return raw
    if raw == "":
        return None
    try:
        return int(raw)
    except ValueError:
        try:
            return float(raw)
        except ValueError:
            return raw


def cell_value(files: dict[str, bytes], ws: str, ref: str) -> object:
    found = read_cell_xml(ws, ref)
    if found is None:
        return None
    tag, inner = found
    t = attr_of(tag, "t")
    v = re.search(r"(?s)<v>(.*?)</v>", inner)
    f = re.search(r"(?s)<f\b[^>]*>(.*?)</f>", inner)
    if f:
        if v:
            return typed_value(v.group(1), t)
        return "=" + xml_unescape(f.group(1))
    if t == "s":
        if v and v.group(1).isdigit():
            items = extract_shared_strings(text_of(files, SS_PATH)) if SS_PATH in files else []
            idx = int(v.group(1))
            return items[idx] if 0 <= idx < len(items) else None
        return None
    if t == "inlineStr":
        parts = [xml_unescape(m.group(1)) for m in _T_RE.finditer(inner)]
        return "".join(parts) if parts else None
    if v:
        return typed_value(v.group(1), t)
    return None


def cell_formula(ws: str, ref: str) -> str:
    found = read_cell_xml(ws, ref)
    if found is None:
        return ""
    _, inner = found
    f = re.search(r"(?s)<f\b[^>]*>(.*?)</f>", inner)
    return xml_unescape(f.group(1)).lstrip("=") if f else ""


def cell_style_index(ws: str, ref: str) -> int:
    tag = extract_cell_tag(ws, ref)
    if tag is None:
        return 0
    m = re.search(r'\bs="(\d+)"', tag)
    return int(m.group(1)) if m else 0


def cell_type(ws: str, ref: str) -> str:
    found = read_cell_xml(ws, ref)
    if found is None:
        return "empty"
    tag, inner = found
    if "<f" in inner:
        return "formula"
    if 't="s"' in tag or 't="inlineStr"' in tag:
        return "string"
    if 't="b"' in tag:
        return "bool"
    if 't="e"' in tag:
        return "error"
    if "<v" in tag or "<is" in tag:
        return "number"
    return "empty"


def iter_cells(ws: str) -> dict[str, tuple[str, str]]:
    """Return {ref: (tag, inner)} for every cell in sheetData."""
    out = {}
    for m in _CELL_BY_REF_RE.finditer(ws):
        raw = m.group(0)
        if raw.endswith("/>"):
            tag, inner = raw, ""
        else:
            gt = raw.find(">")
            tag, inner = raw[: gt + 1], raw[gt + 1 : -len("</c>")]
        out[m.group(1)] = (tag, inner)
    return out
