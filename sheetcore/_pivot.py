"""数据透视表：保真搬运重映射、定义读取与基础创建。

部件链（工作簿级 cacheId 唯一约束）::

    worksheet --r:id--> xl/pivotTables/pivotTableN.xml
    pivotTable --r:id--> xl/pivotCache/pivotCacheDefinitionN.xml
    cacheDefinition --r:id--> xl/pivotCache/pivotCacheRecordsN.xml
    workbook.xml <pivotCaches> --r:id--> cacheDefinition

创建侧生成完整定义 + 缓存部件链；透视**结果单元格**由 Excel/WPS 打开时刷新，
纯离线不合成透视结果。
"""

from __future__ import annotations

import os
import re
from dataclasses import dataclass, field
from typing import Any, Optional

from ._book import Book
from ._media import _add_override, _add_rel, _rel_path, _unique_part
from ._pkg import (
    next_rid, part_rls, rel_infos, rel_map, resolve_part, resolve_sheet,
    set_text, sheet_infos, text_of,
)
from ._xml import safe_attr, safe_text

CT_PIVOT_TABLE = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"
CT_PIVOT_CACHE_DEF = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"
CT_PIVOT_CACHE_RECORDS = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml"
NS_PIVOT_TABLE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable"
NS_PIVOT_CACHE_DEF = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition"
NS_PIVOT_CACHE_RECORDS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords"
XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


@dataclass
class PivotDataField:
    name: str = ""
    field: str = ""
    subtotal: str = "sum"


@dataclass
class PivotTableInfo:
    name: str = ""
    part: str = ""
    sheet: str = ""
    location: str = ""
    cache_id: int = 0
    row_fields: list[str] = field(default_factory=list)
    col_fields: list[str] = field(default_factory=list)
    data_fields: list[PivotDataField] = field(default_factory=list)
    page_fields: list[str] = field(default_factory=list)


@dataclass
class PivotOptions:
    name: str = ""
    source_sheet: str = ""
    source_ref: str = ""
    dest_sheet: str = ""
    dest_ref: str = ""
    row_fields: list[str] = field(default_factory=list)
    col_fields: list[str] = field(default_factory=list)
    data_fields: list[str] = field(default_factory=list)
    page_fields: list[str] = field(default_factory=list)
    subtotal: str = "sum"


def _attr(tag: str, name: str) -> str:
    m = re.search(r'\b' + re.escape(name) + r'="([^"]*)"', tag)
    return m.group(1) if m else ""


def _unescape(s: str) -> str:
    return (s.replace("&lt;", "<").replace("&gt;", ">")
             .replace("&quot;", '"').replace("&apos;", "'").replace("&amp;", "&"))


# ---------- 1) 搬运重映射 ----------

def _max_cache_id(files: dict[str, bytes]) -> int:
    return max([int(x) for x in re.findall(r'<pivotCache\b[^>]*cacheId="(\d+)"',
                                          text_of(files, "xl/workbook.xml"))] or [0])


def _ensure_pivot_content_types(files: dict[str, bytes], pt: str, cd: str) -> None:
    _add_override(files, pt, CT_PIVOT_TABLE)
    _add_override(files, cd, CT_PIVOT_CACHE_DEF)
    for r in rel_infos(text_of(files, part_rls(cd))):
        if r["type"] == NS_PIVOT_CACHE_RECORDS:
            rp = resolve_part(os.path.dirname(cd), r["target"])
            if rp in files:
                _add_override(files, rp, CT_PIVOT_CACHE_RECORDS)


def register_pivot_cache(files: dict[str, bytes], pt_part: str) -> None:
    """为 pivotTable 部件分配唯一 cacheId 并注册到 workbook.xml（幂等）。"""
    cd_part = ""
    for r in rel_infos(text_of(files, part_rls(pt_part))):
        if r["type"] == NS_PIVOT_CACHE_DEF:
            cd_part = resolve_part(os.path.dirname(pt_part), r["target"])
    if not cd_part or cd_part not in files:
        return
    wb_xml = text_of(files, "xl/workbook.xml")
    rels = rel_infos(text_of(files, "xl/_rels/workbook.xml.rels"))
    rel_target = cd_part[len("xl/"):] if cd_part.startswith("xl/") else cd_part
    for r in rels:
        if resolve_part("xl", r["target"]) == cd_part:
            if f'r:id="{r["id"]}"' in wb_xml and "<pivotCaches" in wb_xml:
                _ensure_pivot_content_types(files, pt_part, cd_part)
                return
    new_id = _max_cache_id(files) + 1
    pt = text_of(files, pt_part)
    pt = re.sub(r'\s+cacheId="\d+"', "", pt, count=1)
    pt = re.sub(r"(<pivotTableDefinition\b)", rf'\1 cacheId="{new_id}"', pt, count=1)
    if "name=" not in pt[:300]:
        pt = re.sub(r"(<pivotTableDefinition\b)",
                    r'\1 name="' + safe_attr(os.path.basename(pt_part)) + '"', pt, count=1)
    set_text(files, pt_part, pt)

    rels_xml = text_of(files, "xl/_rels/workbook.xml.rels")
    rid = next_rid(rels_xml)
    entry = f'<Relationship Id="{rid}" Type="{NS_PIVOT_CACHE_DEF}" Target="{rel_target}"/>'
    set_text(files, "xl/_rels/workbook.xml.rels",
             rels_xml.replace("</Relationships>", entry + "</Relationships>", 1))
    wb_xml = text_of(files, "xl/workbook.xml")
    pe = f'<pivotCache cacheId="{new_id}" r:id="{rid}"/>'
    if "<pivotCaches>" in wb_xml:
        wb_xml = wb_xml.replace("</pivotCaches>", pe + "</pivotCaches>", 1)
    else:
        wb_xml = re.sub(r"(</workbook>)", "<pivotCaches>" + pe + "</pivotCaches>\\1", wb_xml, count=1)
    set_text(files, "xl/workbook.xml", wb_xml)
    _ensure_pivot_content_types(files, pt_part, cd_part)


def remap_pivot_tables_for_sheet(files: dict[str, bytes], sheet_part: str) -> None:
    """复制/合并完成后调用：重映射该表挂着的透视表 cacheId 并补齐注册。"""
    for r in rel_infos(text_of(files, part_rls(sheet_part))):
        if r["type"] == NS_PIVOT_TABLE:
            part = resolve_part(os.path.dirname(sheet_part), r["target"])
            if part in files:
                register_pivot_cache(files, part)


# ---------- 2) 定义读取 ----------

def get_pivot_tables(path: str) -> list[PivotTableInfo]:
    return _get_pivot_tables(Book.open(path).files)


def _get_pivot_tables(files: dict[str, bytes]) -> list[PivotTableInfo]:
    field_names: dict[str, list[str]] = {}
    for part in files:
        if part.startswith("xl/pivotCache/pivotCacheDefinition") and part.endswith(".xml"):
            field_names[part] = [_unescape(x) for x in re.findall(
                r'<cacheField\b[^>]*name="([^"]*)"', text_of(files, part))]
    wb_xml = text_of(files, "xl/workbook.xml")
    rels = rel_map(text_of(files, "xl/_rels/workbook.xml.rels"))
    sheet_of = {}
    for info in sheet_infos(wb_xml):
        r = rels.get(info["rid"])
        if r:
            sheet_of[resolve_part("xl", r["target"])] = info["name"]
    out: list[PivotTableInfo] = []
    for part in files:
        if not part.startswith("xl/pivotTables/") or not part.endswith(".xml"):
            continue
        xml = text_of(files, part)
        m = re.search(r"<pivotTableDefinition\b([^>]*)>", xml)
        if not m:
            continue
        info = PivotTableInfo(part=part, name=_unescape(_attr(m.group(0), "name")))
        try:
            info.cache_id = int(_attr(m.group(0), "cacheId") or 0)
        except ValueError:
            pass
        loc = re.search(r'<location\b[^>]*ref="([^"]*)"', xml)
        if loc:
            info.location = loc.group(1)
        names: list[str] = []
        for r in rel_infos(text_of(files, part_rls(part))):
            if r["type"] == NS_PIVOT_CACHE_DEF:
                names = field_names.get(resolve_part(os.path.dirname(part), r["target"]), [])
        def name_of(i: int) -> str:
            return names[i] if 0 <= i < len(names) else f"field{i}"
        for tag, key in (("rowFields", "row_fields"), ("colFields", "col_fields"),
                         ("pageFields", "page_fields")):
            block = re.search(rf"<{tag}\b[^>]*>(.*?)</{tag}>", xml, re.S)
            if block:
                setattr(info, key, [name_of(int(x)) for x in
                                    re.findall(r'<field\s+x="(\d+)"', block.group(1))])
        for df in re.findall(r"<dataField\b[^>]*/>", xml):
            fld = _attr(df, "fld")
            info.data_fields.append(PivotDataField(
                name=_unescape(_attr(df, "name")),
                field=name_of(int(fld) if fld.isdigit() else 0),
                subtotal=_unescape(_attr(df, "subtotal")) or "sum"))
        for sheet_part, sheet_name in sheet_of.items():
            for r in rel_infos(text_of(files, part_rls(sheet_part))):
                if r["type"] == NS_PIVOT_TABLE and \
                        resolve_part(os.path.dirname(sheet_part), r["target"]) == part:
                    info.sheet = sheet_name
        out.append(info)
    return out


# ---------- 3) 基础创建 ----------

def _source_rows(files: dict[str, bytes], sheet: str, area: str) -> list[list[Any]]:
    """读取矩形区域缓存值；复用 _calc 的类型化单元格解析。"""
    from ._calc import RecalcReport, _Context, _Parser, _Range, _Ref, _lex
    ctx = _Context(files, RecalcReport())
    e = _Parser(_lex(area)).parse()
    if isinstance(e, _Ref):
        e = _Range(e, e)
    if not isinstance(e, _Range):
        raise ValueError(f"无效的源数据区域 {area!r}")
    part = ctx.part_of(sheet)
    if not part:
        raise ValueError(f"找不到工作表 {sheet!r}")
    c1, c2 = sorted((_col(e.a.col), _col(e.b.col)))
    r1, r2 = sorted((e.a.row, e.b.row))
    out = []
    for row in range(r1, r2 + 1):
        line = []
        for col in range(c1, c2 + 1):
            v = ctx.literal(ctx.cells[part].get(_letters(col) + str(row)))
            line.append(v.num if v.kind in ("n", "b") else
                        None if v.kind == "z" else
                        v.text if v.kind == "s" else as_text_safe(v))
        out.append(line)
    return out


def _col(s: str) -> int:
    n = 0
    for ch in s:
        n = n * 26 + ord(ch) - 64
    return n


def _letters(n: int) -> str:
    out = ""
    while n > 0:
        n -= 1
        out = chr(65 + n % 26) + out
        n //= 26
    return out


def as_text_safe(v) -> str:
    return v.text if v.kind in ("s", "e") else f"{v.num:g}" if v.kind == "n" else ""


def _cache_def_xml(o: PivotOptions, headers: list[str], rows: list[list[Any]]) -> str:
    out = [XML_DECL,
           f'<pivotCacheDefinition xmlns="{NS_MAIN}" xmlns:r="{NS_REL}" r:id="rId1" '
           f'refreshOnLoad="1" refreshedBy="sheetcore" refreshedVersion="6" '
           f'createdVersion="6" minRefreshableVersion="3" recordCount="{len(rows) - 1}">',
           f'<cacheSource type="worksheet"><worksheetSource ref="{safe_attr(o.source_ref)}" '
           f'sheet="{safe_attr(o.source_sheet)}"/></cacheSource>',
           f'<cacheFields count="{len(headers)}">']
    for i, h in enumerate(headers):
        items: list[str] = []
        seen = set()
        for r in rows[1:]:
            v = r[i] if i < len(r) else None
            if v is not None and not isinstance(v, (int, float)):
                s = str(v)
                if s not in seen:
                    seen.add(s)
                    items.append(s)
        out.append(f'<cacheField name="{safe_attr(h)}" numFmtId="0">')
        if items:
            out.append(f'<sharedItems containsSemiMixedTypes="0" containsString="1" '
                       f'containsNumber="0" containsInteger="0" count="{len(items)}">')
            out.extend(f'<s v="{safe_text(s)}"/>' for s in items)
            out.append("</sharedItems>")
        out.append("</cacheField>")
    out.append("</cacheFields></pivotCacheDefinition>")
    return "".join(out)


def _cache_records_xml(rows: list[list[Any]], headers: list[str]) -> str:
    shared: list[dict[str, int]] = [{} for _ in headers]
    for i in range(len(headers)):
        for r in rows[1:]:
            v = r[i] if i < len(r) else None
            if v is not None and not isinstance(v, (int, float)):
                shared[i].setdefault(str(v), len(shared[i]))
    out = [XML_DECL,
           f'<pivotCacheRecords xmlns="{NS_MAIN}" xmlns:r="{NS_REL}" count="{len(rows) - 1}">']
    for r in rows[1:]:
        out.append("<r>")
        for i in range(len(headers)):
            v = r[i] if i < len(r) else None
            if v is None:
                out.append("<m/>")
            elif isinstance(v, (int, float)):
                out.append(f'<n v="{v:g}"/>')
            else:
                out.append(f'<x v="{shared[i][str(v)]}"/>')
        out.append("</r>")
    out.append("</pivotCacheRecords>")
    return "".join(out)


def _pivot_table_xml(o: PivotOptions, headers: list[str], row_i, col_i, data_i, page_i,
                     cache_id: int) -> str:
    out = [XML_DECL,
           f'<pivotTableDefinition xmlns="{NS_MAIN}" name="{safe_attr(o.name)}" '
           f'cacheId="{cache_id}" applyNumberFormats="0" applyBorderFormats="0" '
           'applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" '
           'applyWidthHeightFormats="1" dataCaption="值" updatedVersion="6" '
           'minRefreshableVersion="3" createdVersion="6" indent="0" outline="1" '
           'outlineData="1" multipleFieldFilters="0">',
           f'<location ref="{safe_attr(o.dest_ref)}" firstHeaderRow="1" firstDataRow="1" '
           'firstDataCol="1"/>']
    axis = [""] * len(headers)
    for i in row_i:
        axis[i] = "axisRow"
    for i in col_i:
        axis[i] = "axisCol"
    for i in page_i:
        axis[i] = "axisPage"
    out.append(f'<pivotFields count="{len(headers)}">')
    for a in axis:
        out.append(f'<pivotField {"axis=" + chr(34) + a + chr(34) + " " if a else ""}showAll="0"/>')
    out.append("</pivotFields>")
    for tag, idx in (("rowFields", row_i), ("colFields", col_i), ("pageFields", page_i)):
        if idx:
            out.append(f'<{tag} count="{len(idx)}">')
            out.extend(f'<field x="{i}"/>' for i in idx)
            out.append(f'</{tag}>')
    if row_i:
        out.append('<rowItems count="1"><i><x/></i></rowItems>')
    if col_i:
        out.append('<colItems count="1"><i/></colItems>')
    out.append(f'<dataFields count="{len(data_i)}">')
    for i in data_i:
        out.append(f'<dataField name="{safe_attr(o.subtotal + "项:" + headers[i])}" '
                   f'fld="{i}" subtotal="{safe_attr(o.subtotal)}" baseField="0" baseItem="0"/>')
    out.append('</dataFields><pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" '
               'showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/>'
               '</pivotTableDefinition>')
    return "".join(out)


def add_pivot_table(path: str, opts: PivotOptions) -> None:
    b = Book.open(path)
    b.add_pivot_table(opts)
    b.save()


def book_add_pivot_table(book: Book, opts: PivotOptions) -> None:
    files = book.files
    if not opts.source_sheet or not opts.source_ref:
        raise ValueError("需要指定 source_sheet 与 source_ref（含表头的源数据区域）")
    if not opts.dest_sheet:
        opts.dest_sheet = opts.source_sheet
    if not opts.dest_ref:
        opts.dest_ref = "E1"
    if opts.subtotal not in ("sum", "count", "average", "max", "min"):
        raise ValueError(f"不支持的聚合方式 {opts.subtotal!r}")
    dest_part, _, _, _ = resolve_sheet(files, opts.dest_sheet)
    rows = _source_rows(files, opts.source_sheet, opts.source_ref)
    if len(rows) < 2:
        raise ValueError("源数据至少需要表头行与一行数据")
    headers = [str(v) if v is not None else f"col_{i + 1}" for i, v in enumerate(rows[0])]
    def idx_of(names):
        out = []
        for n in names:
            if n not in headers:
                raise ValueError(f"源数据首行找不到字段 {n!r}")
            out.append(headers.index(n))
        return out
    row_i, col_i = idx_of(opts.row_fields), idx_of(opts.col_fields)
    data_i, page_i = idx_of(opts.data_fields), idx_of(opts.page_fields)
    if not data_i:
        raise ValueError("至少需要指定一个 data_fields 值字段")
    n = 1
    while f"xl/pivotTables/pivotTable{n}.xml" in files:
        n += 1
    if not opts.name:
        opts.name = f"PivotTable{n}"
    pt = f"xl/pivotTables/pivotTable{n}.xml"
    cd = f"xl/pivotCache/pivotCacheDefinition{n}.xml"
    cr = f"xl/pivotCache/pivotCacheRecords{n}.xml"
    set_text(files, cd, _cache_def_xml(opts, headers, rows))
    set_text(files, cr, _cache_records_xml(rows, headers))
    set_text(files, pt, _pivot_table_xml(opts, headers, row_i, col_i, data_i, page_i,
                                        _max_cache_id(files) + 1))
    _add_rel(files, pt, NS_PIVOT_CACHE_DEF, _rel_path(os.path.dirname(pt), cd))
    _add_rel(files, cd, NS_PIVOT_CACHE_RECORDS, _rel_path(os.path.dirname(cd), cr))
    _add_rel(files, dest_part, NS_PIVOT_TABLE, _rel_path(os.path.dirname(dest_part), pt))
    register_pivot_cache(files, pt)


Book.add_pivot_table = book_add_pivot_table
Book.get_pivot_tables = lambda self: _get_pivot_tables(self.files)
