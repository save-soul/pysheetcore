"""OOXML package (zip) I/O and workbook/sheet structure primitives."""

from __future__ import annotations

import copy
import os
import re
import zipfile
from typing import Optional

from ._coords import SheetCoreError
from ._xml import attr_of, insert_before_element, replace_attr, safe_attr, set_attr, set_xmlns

_SHEET_TAG_RE = re.compile(r"<sheet\b[^>]*/>")
_REL_TAG_RE = re.compile(r"(?s)<Relationship\b[^>]*?(?:/>|>.*?</Relationship>)")
_MAX_SHEET_NAME = 31
_ILLEGAL_SHEET_CHARS = set("\\/?*[]:")

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL_DOC = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_REL_PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"

CT_WORKSHEET = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
CT_STYLES = "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"


def validate_sheet_name(name: str) -> None:
    if not name:
        raise SheetCoreError("工作表名不能为空")
    if len(name) > _MAX_SHEET_NAME:
        raise SheetCoreError(f"工作表名 {name!r} 长度 {len(name)} 超过 Excel 上限 {_MAX_SHEET_NAME} 个字符")
    bad = _ILLEGAL_SHEET_CHARS.intersection(name)
    if bad:
        raise SheetCoreError(f"工作表名 {name!r} 含 Excel 不允许的字符: {''.join(sorted(bad))}")


def read_zip(path: str) -> tuple[dict[str, bytes], dict[str, zipfile.ZipInfo]]:
    """Read all non-directory entries, preserving order and zip metadata."""
    with zipfile.ZipFile(path, "r") as zf:
        files: dict[str, bytes] = {}
        infos: dict[str, zipfile.ZipInfo] = {}
        for info in zf.infolist():
            if info.is_dir():
                continue
            files[info.filename] = zf.read(info)
            infos[info.filename] = copy.copy(info)
    return files, infos


def write_zip(path: str, files: dict[str, bytes], infos: Optional[dict[str, zipfile.ZipInfo]] = None) -> None:
    """Write package preserving entry order, compression and timestamps where available."""
    tmp = path + ".sheetcore.tmp"
    try:
        with zipfile.ZipFile(tmp, "w") as zf:
            for name, data in files.items():
                info = copy.copy(infos[name]) if infos and name in infos else None
                if info is not None:
                    info.filename = name
                    # Let zipfile recompute size/CRC/header_offset
                    zf.writestr(info, data)
                else:
                    zi = zipfile.ZipInfo(name)
                    zi.compress_type = zipfile.ZIP_DEFLATED
                    zf.writestr(zi, data)
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass


DEFAULT_FONT = '<font><sz val="11"/><name val="Calibri"/><family val="2"/></font>'
DEFAULT_BORDER = "<border><left/><right/><top/><bottom/><diagonal/></border>"
DEFAULT_XF = '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'


def default_styles_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<styleSheet xmlns="{NS_MAIN}">'
        f'<fonts count="1">{DEFAULT_FONT}</fonts>'
        '<fills count="2"><fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill></fills>'
        f'<borders count="1">{DEFAULT_BORDER}</borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        f'<cellXfs count="1">{DEFAULT_XF}</cellXfs>'
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
        "</styleSheet>"
    )


def blank_worksheet() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<worksheet xmlns="{NS_MAIN}" xmlns:r="{NS_REL_DOC}">'
        "<sheetData></sheetData></worksheet>"
    )


def blank_workbook_map() -> dict[str, bytes]:
    ct = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Types xmlns="{NS_CT}">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="' + CT_WORKSHEET + '"/>'
        '<Override PartName="/xl/styles.xml" ContentType="' + CT_STYLES + '"/>'
        '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
        "</Types>"
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{NS_REL_PKG}">'
        f'<Relationship Id="rId1" Type="{NS_REL_DOC}/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>"
    )
    wb = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<workbook xmlns="{NS_MAIN}" xmlns:r="{NS_REL_DOC}">'
        '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>'
    )
    xl_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{NS_REL_PKG}">'
        f'<Relationship Id="rId1" Type="{NS_REL_DOC}/worksheet" Target="worksheets/sheet1.xml"/>'
        f'<Relationship Id="rId2" Type="{NS_REL_DOC}/styles" Target="styles.xml"/>'
        f'<Relationship Id="rId3" Type="{NS_REL_DOC}/sharedStrings" Target="sharedStrings.xml"/>'
        "</Relationships>"
    )
    ss = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<sst xmlns="{NS_MAIN}" count="0" uniqueCount="0"/>'
    )
    return {
        "[Content_Types].xml": ct.encode("utf-8"),
        "_rels/.rels": root_rels.encode("utf-8"),
        "xl/workbook.xml": wb.encode("utf-8"),
        "xl/_rels/workbook.xml.rels": xl_rels.encode("utf-8"),
        "xl/worksheets/sheet1.xml": blank_worksheet().encode("utf-8"),
        "xl/styles.xml": default_styles_xml().encode("utf-8"),
        "xl/sharedStrings.xml": ss.encode("utf-8"),
    }


def text_of(files: dict[str, bytes], part: str) -> str:
    data = files.get(part)
    return data.decode("utf-8") if data is not None else ""


def set_text(files: dict[str, bytes], part: str, content: str) -> None:
    files[part] = content.encode("utf-8")


def sheet_tags(wb_xml: str) -> list[str]:
    return _SHEET_TAG_RE.findall(wb_xml)


def sheet_infos(wb_xml: str) -> list[dict[str, str]]:
    out = []
    for tag in sheet_tags(wb_xml):
        out.append(
            {
                "name": attr_of(tag, "name"),
                "sheetId": attr_of(tag, "sheetId"),
                "rid": attr_of(tag, "r:id") or attr_of(tag, "id"),
                "tag": tag,
            }
        )
    return out


def rel_infos(rels_xml: str) -> list[dict[str, str]]:
    out = []
    for tag in _REL_TAG_RE.findall(rels_xml):
        out.append(
            {
                "id": attr_of(tag, "Id"),
                "type": attr_of(tag, "Type"),
                "target": attr_of(tag, "Target"),
                "target_mode": attr_of(tag, "TargetMode"),
                "tag": tag,
            }
        )
    return out


def rel_map(rels_xml: str) -> dict[str, dict[str, str]]:
    return {r["id"]: r for r in rel_infos(rels_xml)}


def resolve_part(base_dir: str, target: str) -> str:
    """Resolve a relationship Target relative to package directory ``base_dir``."""
    target = target.replace("\\", "/")
    if target.startswith("/"):
        return target.lstrip("/")
    parts = (base_dir.split("/") if base_dir else []) + target.split("/")
    out: list[str] = []
    for p in parts:
        if p in ("", "."):
            continue
        if p == "..":
            if out:
                out.pop()
        else:
            out.append(p)
    return "/".join(out)


def next_rid(rels_xml: str) -> str:
    mx = 0
    for r in rel_infos(rels_xml):
        m = re.fullmatch(r"rId(\d+)", r["id"])
        if m:
            mx = max(mx, int(m.group(1)))
    return f"rId{mx + 1}"


def next_sheet_id(wb_xml: str) -> int:
    ids = [int(s["sheetId"]) for s in sheet_infos(wb_xml) if s["sheetId"].isdigit()]
    return max(ids, default=0) + 1


def insert_override_in_content_types(ct_xml: str, part_name: str, content_type: str) -> str:
    if f'PartName="{part_name}"' in ct_xml:
        return ct_xml
    entry = f'<Override PartName="{part_name}" ContentType="{content_type}"/>'
    if "</Types>" in ct_xml:
        return ct_xml.replace("</Types>", entry + "</Types>", 1)
    return ct_xml + entry


def remove_override_in_content_types(ct_xml: str, part_name: str) -> str:
    return re.sub(r'<Override\b[^>]*PartName="' + re.escape(part_name) + r'"[^>]*/>', "", ct_xml)


def resolve_sheet(files: dict[str, bytes], ref: object) -> tuple[str, str, int, str]:
    """Return (worksheet_part, sheet_name, 1-based index, rid) for name or 1-based index."""
    wb_xml = text_of(files, "xl/workbook.xml")
    if not wb_xml:
        raise SheetCoreError("工作簿缺少 xl/workbook.xml")
    infos = sheet_infos(wb_xml)
    rels = rel_map(text_of(files, "xl/_rels/workbook.xml.rels"))
    target_ref = str(ref).strip()
    idx: Optional[int] = None
    if target_ref.isdigit():
        n = int(target_ref)
        if 1 <= n <= len(infos):
            idx = n - 1
    if idx is None:
        for i, info in enumerate(infos):
            if info["name"] == target_ref:
                idx = i
                break
    if idx is None:
        raise SheetCoreError(f"找不到工作表: {ref!r}")
    info = infos[idx]
    rid = info["rid"]
    r = rels.get(rid)
    part = resolve_part("xl", r["target"]) if r else ""
    return part, info["name"], idx + 1, rid


def unique_sheet_name(wb_xml: str, name: str, suffix: str = "_") -> str:
    """Resolve a sheet-name collision by appending ``suffix`` + an increasing number."""
    existing = {s["name"] for s in sheet_infos(wb_xml)}
    if name not in existing:
        return name
    base = name
    n = 1
    while True:
        cand = f"{base}{suffix}{n}"
        if cand not in existing:
            return cand
        n += 1


def ensure_styles_part(files: dict[str, bytes]) -> str:
    if "xl/styles.xml" not in files:
        set_text(files, "xl/styles.xml", default_styles_xml())
        ct = text_of(files, "[Content_Types].xml")
        set_text(files, "[Content_Types].xml", insert_override_in_content_types(ct, "/xl/styles.xml", CT_STYLES))
        rels = text_of(files, "xl/_rels/workbook.xml.rels")
        rid = next_rid(rels)
        rels = rels.replace(
            "</Relationships>",
            f'<Relationship Id="{rid}" Type="{NS_REL_DOC}/styles" Target="styles.xml"/></Relationships>',
            1,
        )
        set_text(files, "xl/_rels/workbook.xml.rels", rels)
    return text_of(files, "xl/styles.xml")


def add_sheet_in_map(files: dict[str, bytes], name: str) -> tuple[str, int]:
    validate_sheet_name(name)
    wb_xml = text_of(files, "xl/workbook.xml")
    if not wb_xml:
        raise SheetCoreError("工作簿缺少 xl/workbook.xml")
    wb_xml = ensure_r_xmlns(wb_xml)
    infos = sheet_infos(wb_xml)
    name = unique_sheet_name(wb_xml, name)
    sheet_id = next_sheet_id(wb_xml)
    rels = text_of(files, "xl/_rels/workbook.xml.rels")
    rid = next_rid(rels)
    # pick unused sheetN.xml
    used = {r["target"].replace("worksheets/", "") for r in rel_infos(rels)}
    n = 1
    while f"sheet{n}.xml" in used:
        n += 1
    part = f"xl/worksheets/sheet{n}.xml"
    tag = f'<sheet name="{safe_attr(name)}" sheetId="{sheet_id}" r:id="{rid}"/>'
    if "</sheets>" in wb_xml:
        wb_xml = wb_xml.replace("</sheets>", tag + "</sheets>", 1)
    else:
        wb_xml = wb_xml.replace("</workbook>", f"<sheets>{tag}</sheets></workbook>", 1)
    set_text(files, "xl/workbook.xml", wb_xml)
    rel_entry = f'<Relationship Id="{rid}" Type="{NS_REL_DOC}/worksheet" Target="worksheets/sheet{n}.xml"/>'
    set_text(files, "xl/_rels/workbook.xml.rels", rels.replace("</Relationships>", rel_entry + "</Relationships>", 1))
    set_text(files, part, blank_worksheet())
    ct = text_of(files, "[Content_Types].xml")
    set_text(files, "[Content_Types].xml", insert_override_in_content_types(ct, "/" + part, CT_WORKSHEET))
    return part, len(infos) + 1


def ensure_r_xmlns(wb_xml: str) -> str:
    return set_xmlns(wb_xml, "r", NS_REL_DOC)


def delete_sheet_in_map(files: dict[str, bytes], ref: object) -> None:
    wb_xml = text_of(files, "xl/workbook.xml")
    part, name, _, rid = resolve_sheet(files, ref)
    infos = sheet_infos(wb_xml)
    if len(infos) <= 1:
        raise SheetCoreError("工作簿至少须保留一个工作表")
    tag = next(s["tag"] for s in infos if s["name"] == name)
    set_text(files, "xl/workbook.xml", wb_xml.replace(tag, "", 1))
    rels = text_of(files, "xl/_rels/workbook.xml.rels")
    for r in rel_infos(rels):
        if r["id"] == rid:
            set_text(files, "xl/_rels/workbook.xml.rels", rels.replace(r["tag"], "", 1))
            break
    files.pop(part, None)
    files.pop(part_rls(part), None)
    ct = text_of(files, "[Content_Types].xml")
    set_text(files, "[Content_Types].xml", remove_override_in_content_types(ct, "/" + part))
    # Remove defined names bound to the deleted sheet, and reindex the rest.
    # localSheetId 是工作表在 workbook.xml 中的 0 基位置；删表后其后的
    # 定义名必须整体左移一位，否则 Print_Area 等会挂到错误的表上
    # （Go 版 TestDeleteSheetReindexesAllDefinedNames 覆盖此场景）。
    deleted_idx = next((i for i, s in enumerate(infos) if s["name"] == name), -1)
    wb_xml = text_of(files, "xl/workbook.xml")
    if "<definedNames" in wb_xml:
        def rewrite_defined_name(dn: re.Match[str]) -> str:
            block = dn.group(0)
            local_match = re.search(r'\blocalSheetId="(\d+)"', block)
            if local_match:
                idx = int(local_match.group(1))
                if idx == deleted_idx:
                    return ""
                if idx > deleted_idx:
                    return block.replace(local_match.group(0), f'localSheetId="{idx - 1}"', 1)
            if f"'{name}'!" in block or f"{name}!" in block:
                return ""
            return block

        wb_xml = re.sub(r"(?s)<definedName\b[^>]*>.*?</definedName>", rewrite_defined_name, wb_xml)
        set_text(files, "xl/workbook.xml", wb_xml)


def part_rls(part: str) -> str:
    d, _, f = part.rpartition("/")
    return f"{d}/_rels/{f}.rels" if d else f"_rels/{f}.rels"


def rename_sheet_in_map(files: dict[str, bytes], old_ref: object, new_name: str) -> None:
    validate_sheet_name(new_name)
    wb_xml = text_of(files, "xl/workbook.xml")
    _, old_name, _, _ = resolve_sheet(files, old_ref)
    if old_name == new_name:
        return
    infos = sheet_infos(wb_xml)
    if any(s["name"] == new_name for s in infos):
        new_name = unique_sheet_name(wb_xml, new_name)
    old_tag = next(s["tag"] for s in infos if s["name"] == old_name)
    new_tag = replace_attr(old_tag, "name", lambda _: safe_attr(new_name))
    set_text(files, "xl/workbook.xml", wb_xml.replace(old_tag, new_tag, 1))
    # Update sheet-name prefixes in defined names / print areas
    wb_xml = text_of(files, "xl/workbook.xml")
    quoted_old = "'" + old_name.replace("'", "''") + "'!"
    quoted_new = "'" + new_name.replace("'", "''") + "'!"
    unquoted_old = re.escape(old_name) + "!"
    unquoted_new = new_name + "!"
    if "<definedNames" in wb_xml:
        wb_xml = re.sub(
            r"(?s)(<definedName\b[^>]*>)(.*?)(</definedName>)",
            lambda m: m.group(1)
            + m.group(2).replace(quoted_old, quoted_new).replace(unquoted_old, unquoted_new)
            + m.group(3),
            wb_xml,
        )
        set_text(files, "xl/workbook.xml", wb_xml)


def move_sheet_in_map(files: dict[str, bytes], ref: object, to_index: int) -> None:
    wb_xml = text_of(files, "xl/workbook.xml")
    _, name, _, _ = resolve_sheet(files, ref)
    infos = sheet_infos(wb_xml)
    if to_index < 1 or to_index > len(infos):
        raise SheetCoreError(f"目标位置超出范围 (1-{len(infos)}): {to_index}")
    tag = next(s["tag"] for s in infos if s["name"] == name)
    remaining = [s["tag"] for s in infos if s["name"] != name]
    remaining.insert(to_index - 1, tag)
    start = wb_xml.find("<sheets>")
    end = wb_xml.find("</sheets>")
    if start == -1 or end == -1:
        raise SheetCoreError("workbook.xml 缺少 <sheets>")
    start += len("<sheets>")
    set_text(files, "xl/workbook.xml", wb_xml[:start] + "".join(remaining) + wb_xml[end:])
