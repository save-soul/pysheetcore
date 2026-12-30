"""Same-book sheet copy, cross-book copy/merge and semantic style merging."""

from __future__ import annotations

import os
import re
from dataclasses import dataclass
from typing import Optional

from ._book import Book
from ._cell import extract_shared_strings
from ._pkg import (
    CT_WORKSHEET,
    NS_MAIN,
    NS_REL_DOC,
    NS_REL_PKG,
    ensure_r_xmlns,
    ensure_styles_part,
    insert_override_in_content_types,
    next_rid,
    next_sheet_id,
    part_rls,
    rel_infos,
    resolve_part,
    resolve_sheet,
    set_text,
    sheet_infos,
    text_of,
    unique_sheet_name,
    validate_sheet_name,
)
from ._styles import (
    default_border,
    default_font,
    default_xf,
    ensure_item,
    extract_block,
    extract_items,
    normalize_ws,
    upsert_block,
)
from ._xml import attr_of, safe_attr, safe_text, set_attr

MEDIA_SHARED = "shared"
MEDIA_INDEPENDENT = "independent"


@dataclass
class CopyOptions:
    media: str = MEDIA_SHARED
    suffix: str = "_copy"
    rename_suffix: str = ""


def _ensure_items(items: list[str], elem: str) -> int:
    return ensure_item(items, elem)


def merge_styles(dst_xml: str, src_xml: str) -> tuple[str, dict[int, int], dict[int, int], dict[int, int]]:
    """Semantically merge src styles into dst styles.

    Returns (merged_xml, cell_xf_map, cell_style_xf_map, dxf_map).
    """
    tag_item = {
        "numFmts": "numFmt", "fonts": "font", "fills": "fill", "borders": "border",
        "cellXfs": "xf", "cellStyleXfs": "xf", "cellStyles": "cellStyle", "dxfs": "dxf",
    }
    dst: dict[str, list[str]] = {}
    src: dict[str, list[str]] = {}
    for tag, item in tag_item.items():
        dst[tag] = extract_items(extract_block(dst_xml, tag), item)
        src[tag] = extract_items(extract_block(src_xml, tag), item)
    if not dst["fonts"]:
        dst["fonts"] = [default_font()]
    if not dst["fills"]:
        dst["fills"] = [
            '<fill><patternFill patternType="none"/></fill>',
            '<fill><patternFill patternType="gray125"/></fill>',
        ]
    if not dst["borders"]:
        dst["borders"] = [default_border()]
    if not dst["cellXfs"]:
        dst["cellXfs"] = [default_xf()]

    # Component maps
    comp_map: dict[str, dict[int, int]] = {}
    for tag in ("numFmts", "fonts", "fills", "borders", "cellStyleXfs", "dxfs"):
        m = {}
        for i, elem in enumerate(src[tag]):
            m[i] = _ensure_items(dst[tag], elem)
        comp_map[tag] = m

    def remap_xf_attrs(xf: str, is_cell_style_xf: bool) -> str:
        for attr, tag in (("numFmtId", "numFmts"), ("fontId", "fonts"),
                          ("fillId", "fills"), ("borderId", "borders")):
            v = attr_of(xf, attr)
            if v.isdigit() and tag in comp_map:
                xf = set_attr(xf, attr, str(comp_map[tag].get(int(v), int(v))))
        if is_cell_style_xf:
            v = attr_of(xf, "xfId")
            if v.isdigit():
                xf = set_attr(xf, "xfId", str(comp_map["cellStyleXfs"].get(int(v), int(v))))
        return xf

    cell_xf_map: dict[int, int] = {}
    for i, xf in enumerate(src["cellXfs"]):
        norm_xf = remap_xf_attrs(xf, True)
        # xfId in cellXfs links to cellStyleXfs
        v = attr_of(norm_xf, "xfId")
        if v.isdigit():
            norm_xf = set_attr(norm_xf, "xfId", str(comp_map["cellStyleXfs"].get(int(v), int(v))))
        cell_xf_map[i] = _ensure_items(dst["cellXfs"], norm_xf)

    # cellStyles: remap xfId to merged cellStyleXfs index, dedupe by name
    existing_names = {attr_of(e, "name") for e in dst["cellStyles"]}
    for e in src["cellStyles"]:
        name = attr_of(e, "name")
        if name in existing_names:
            continue
        v = attr_of(e, "xfId")
        if v.isdigit():
            e = set_attr(e, "xfId", str(comp_map["cellStyleXfs"].get(int(v), int(v))))
        dst["cellStyles"].append(e)
        existing_names.add(name)

    out = dst_xml
    for tag, item in tag_item.items():
        if dst[tag]:
            out = upsert_block(out, tag, dst[tag], item)
    return out, cell_xf_map, comp_map["cellStyleXfs"], comp_map["dxfs"]


def inline_shared_strings(ws_xml: str, sst_items: list[str]) -> str:
    """Convert t="s" cells to inline strings so the sheet is independent of SST indices."""
    pat = re.compile(r'(?s)<c\b([^>]*\bt="s"[^>]*?)>(.*?)</c>')
    def repl(m: re.Match[str]) -> str:
        attrs = re.sub(r'\s+t="s"', ' t="inlineStr"', " " + m.group(1), count=1)
        vm = re.search(r"(?s)<v>(\d+)</v>", m.group(2))
        if vm is None:
            return "<c" + attrs + ">" + m.group(2) + "</c>"
        idx = int(vm.group(1))
        text = sst_items[idx] if 0 <= idx < len(sst_items) else ""
        return "<c" + attrs + "><is><t xml:space=\"preserve\">" + safe_text(text) + "</t></is></c>"

    return pat.sub(repl, ws_xml)


def remap_style_indices(ws_xml: str, xf_map: dict[int, int]) -> str:
    def repl(m: re.Match[str]) -> str:
        v = attr_of(m.group(0), "s")
        if v.isdigit() and int(v) in xf_map:
            return set_attr(m.group(0), "s", str(xf_map[int(v)]))
        return m.group(0)

    return re.sub(r'<c\b[^>]*>', repl, ws_xml)


def remap_dxf_ids(ws_xml: str, dxf_map: dict[int, int]) -> str:
    def repl(m: re.Match[str]) -> str:
        v = attr_of(m.group(0), "dxfId")
        if v.isdigit() and int(v) in dxf_map:
            return set_attr(m.group(0), "dxfId", str(dxf_map[int(v)]))
        return m.group(0)

    return re.sub(r'<cfRule\b[^>]*>', repl, ws_xml)


def _unique_part(files: dict[str, bytes], prefix: str, ext: str) -> str:
    n = 1
    while True:
        cand = f"{prefix}{n}{ext}"
        if cand not in files:
            return cand
        n += 1


_CT_BY_PREFIX = (
    ("xl/drawings/vmlDrawing", "application/vnd.openxmlformats-officedocument.vmlDrawing"),
    ("xl/drawings/drawing", "application/vnd.openxmlformats-officedocument.drawing+xml"),
    ("xl/comments", "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"),
    ("xl/tables/table", "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"),
    ("xl/charts/chart", "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"),
    ("xl/pivotTables/pivotTable", "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"),
    ("xl/pivotCache/pivotCacheDefinition", "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"),
    ("xl/pivotCache/pivotCacheRecords", "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml"),
)


def _next_table_id(files: dict[str, bytes]) -> int:
    ids = []
    for part in files:
        if part.startswith("xl/tables/") and part.endswith(".xml"):
            m = re.search(r'<table\b[^>]*\bid="(\d+)"', text_of(files, part))
            if m:
                ids.append(int(m.group(1)))
    return max(ids, default=0) + 1


def _table_name_taken(files: dict[str, bytes], name: str, this_part: str) -> bool:
    for part in files:
        if part.startswith("xl/tables/") and part.endswith(".xml") and part != this_part:
            m = re.search(r'<table\b[^>]*\bname="([^"]*)"', text_of(files, part))
            if m and m.group(1) == name:
                return True
    return False


def _reidentify_table(files: dict[str, bytes], part: str) -> None:
    """Assign workbook-unique table id and name/displayName."""
    s = text_of(files, part)
    new_id = _next_table_id(files)
    s = re.sub(r'(<table\b[^>]*\bid=")\d+(")', lambda m: m.group(1) + str(new_id) + m.group(2), s, count=1)
    m = re.search(r'<table\b[^>]*\bname="([^"]*)"', s)
    if m and _table_name_taken(files, m.group(1), part):
        base = m.group(1)
        i = 1
        while _table_name_taken(files, f"{base}_{i}", part):
            i += 1
        unique = safe_attr(f"{base}_{i}")
        s = re.sub(r'(<table\b[^>]*\bname=")[^"]*(")', lambda x: x.group(1) + unique + x.group(2), s, count=1)
        s = re.sub(r'(<table\b[^>]*\bdisplayName=")[^"]*(")', lambda x: x.group(1) + unique + x.group(2), s, count=1)
    set_text(files, part, s)


def _classify_part(target: str) -> tuple[str, str]:
    """Return (new_part_prefix, content_type) for a related part."""
    for prefix, ctype in _CT_BY_PREFIX:
        if target.startswith(prefix):
            return prefix, ctype
    if target.startswith("xl/media/"):
        return "xl/media/image", ""
    return "xl/other/part", "application/xml"


def _media_content_type(files: dict[str, bytes], part: str) -> str:
    """Find the content type of a binary part from source [Content_Types].xml."""
    ct = text_of(files, "[Content_Types].xml")
    m = re.search(r'<Override\b[^>]*\bPartName="/' + re.escape(part) + r'"[^>]*\bContentType="([^"]*)"', ct)
    if m:
        return m.group(1)
    ext = os.path.splitext(part)[1].lstrip(".").lower()
    m = re.search(r'<Default\b[^>]*\bExtension="' + re.escape(ext) + r'"[^>]*\bContentType="([^"]*)"', ct, re.I)
    return m.group(1) if m else ""


def _copy_related_parts(
    src_files: dict[str, bytes],
    dst_files: dict[str, bytes],
    src_part: str,
    new_sheet_part: str,
    opts: CopyOptions,
) -> None:
    """Copy worksheet relationships and dependent parts recursively, rewriting rIds."""
    src_rels_part = part_rls(src_part)
    src_rels = text_of(src_files, src_rels_part)
    if not src_rels:
        return
    dst_rels_part = part_rls(new_sheet_part)
    dst_rels: list[str] = []
    dir_of = src_part.rsplit("/", 1)[0]
    new_dir = new_sheet_part.rsplit("/", 1)[0]

    def copy_part(old_part: str) -> str:
        """Clone a part (and its rels) into dst_files; return its new path."""
        prefix, ctype = _classify_part(old_part)
        if old_part in dst_files and opts.media == MEDIA_SHARED and old_part.startswith("xl/media/"):
            return old_part
        ext = os.path.splitext(old_part)[1]
        new_part = _unique_part(dst_files, prefix, ext)
        dst_files[new_part] = src_files[old_part]
        if new_part.startswith("xl/tables/") and new_part.endswith(".xml"):
            _reidentify_table(dst_files, new_part)
        if not ctype and old_part.startswith("xl/media/"):
            ctype = _media_content_type(src_files, old_part) or "image/png"
        if ctype:
            set_text(dst_files, "[Content_Types].xml", insert_override_in_content_types(
                text_of(dst_files, "[Content_Types].xml"), "/" + new_part, ctype
            ))
        old_rels = part_rls(old_part)
        if old_rels in src_files:
            new_rels_lines = []
            for r in rel_infos(text_of(src_files, old_rels)):
                if r["target_mode"] == "External":
                    new_rels_lines.append(r["tag"])
                    continue
                target = resolve_part(old_part.rsplit("/", 1)[0], r["target"])
                if target.startswith("xl/media/"):
                    new_target = target if opts.media == MEDIA_SHARED and target in dst_files else copy_part(target)
                else:
                    new_target = copy_part(target)
                rel = set_attr(r["tag"], "Target", _rel_path(new_part.rsplit("/", 1)[0], new_target))
                new_rels_lines.append(set_attr(rel, "Id", r["id"]))
            set_text(dst_files, part_rls(new_part),
                     '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                     f'<Relationships xmlns="{NS_REL_PKG}">' + "".join(new_rels_lines) + "</Relationships>")
        return new_part

    for r in rel_infos(src_rels):
        if r["target_mode"] == "External":
            dst_rels.append(r["tag"])
            continue
        target = resolve_part(dir_of, r["target"])
        if target.startswith("xl/worksheets/"):
            continue
        if target.startswith("xl/media/"):
            new_target = target if opts.media == MEDIA_SHARED and target in dst_files else copy_part(target)
        else:
            new_target = copy_part(target)
        dst_rels.append(set_attr(r["tag"], "Target", _rel_path(new_dir, new_target)))

    if dst_rels:
        set_text(dst_files, dst_rels_part,
                 '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                 f'<Relationships xmlns="{NS_REL_PKG}">' + "".join(dst_rels) + "</Relationships>")


def _rel_path(base_dir: str, target: str) -> str:
    """Relative path from package directory ``base_dir`` to absolute part ``target``."""
    bd = base_dir.split("/") if base_dir else []
    tg = target.split("/")
    common = 0
    while common < len(bd) and common < len(tg) and bd[common] == tg[common]:
        common += 1
    ups = [".."] * (len(bd) - common)
    return "/".join(ups + tg[common:])


def _clone_print_areas(src_files: dict[str, bytes], dst_files: dict[str, bytes],
                       src_name: str, src_index: int, new_name: str, new_index: int) -> None:
    src_wb = text_of(src_files, "xl/workbook.xml")
    dst_wb = text_of(dst_files, "xl/workbook.xml")
    for m in re.finditer(r'(?s)<definedName\b([^>]*)>(.*?)</definedName>', src_wb):
        attrs = m.group(1)
        if 'name="_xlnm.Print_Area"' not in attrs and 'name="_xlnm.Print_Titles"' not in attrs:
            continue
        ls = re.search(r'\blocalSheetId="(\d+)"', attrs)
        if ls and int(ls.group(1)) != src_index - 1:
            continue
        val = m.group(2)
        if f"'{src_name}'!" in val or f"{src_name}!" in val:
            val = val.replace(f"'{src_name}'!", f"'{new_name}'!").replace(f"{src_name}!", f"{new_name}!")
        nattrs = attrs.replace(f'localSheetId="{src_index - 1}"', f'localSheetId="{new_index - 1}"') if ls else attrs
        if ls is None:
            nattrs = set_attr(nattrs, "localSheetId", str(new_index - 1))
        entry = f"<definedName{nattrs}>{val}</definedName>"
        if "<definedNames>" in dst_wb:
            dst_wb = dst_wb.replace("<definedNames>", "<definedNames>" + entry, 1)
        elif "<definedNames" in dst_wb:
            mm = re.search(r"(<definedNames\b[^>]*>)", dst_wb)
            dst_wb = dst_wb[: mm.end()] + entry + dst_wb[mm.end() :]
        else:
            dst_wb = dst_wb.replace("</workbook>", "<definedNames>" + entry + "</definedNames></workbook>", 1)
    set_text(dst_files, "xl/workbook.xml", dst_wb)


def copy_sheet_in_book(book: Book, sheet_ref: object, new_name: str = "", opts: Optional[CopyOptions] = None) -> str:
    opts = opts or CopyOptions()
    src_part, src_name, src_index, _ = resolve_sheet(book.files, sheet_ref)
    wb_xml = ensure_r_xmlns(text_of(book.files, "xl/workbook.xml"))
    if not new_name:
        new_name = src_name + opts.suffix
    validate_sheet_name(new_name)
    new_name = unique_sheet_name(wb_xml, new_name, opts.rename_suffix or "_")
    rels = text_of(book.files, "xl/_rels/workbook.xml.rels")
    rid = next_rid(rels)
    sheet_id = next_sheet_id(wb_xml)
    used = {os.path.basename(r["target"]) for r in rel_infos(rels) if r["target"].startswith("worksheets/")}
    n = 1
    while f"sheet{n}.xml" in used:
        n += 1
    new_part = f"xl/worksheets/sheet{n}.xml"
    set_text(book.files, new_part, text_of(book.files, src_part))
    _copy_related_parts(book.files, book.files, src_part, new_part, opts)
    tag = f'<sheet name="{safe_attr(new_name)}" sheetId="{sheet_id}" r:id="{rid}"/>'
    wb_xml = wb_xml.replace("</sheets>", tag + "</sheets>", 1)
    set_text(book.files, "xl/workbook.xml", wb_xml)
    rel_entry = f'<Relationship Id="{rid}" Type="{NS_REL_DOC}/worksheet" Target="worksheets/sheet{n}.xml"/>'
    set_text(book.files, "xl/_rels/workbook.xml.rels", rels.replace("</Relationships>", rel_entry + "</Relationships>", 1))
    set_text(book.files, "[Content_Types].xml", insert_override_in_content_types(
        text_of(book.files, "[Content_Types].xml"), "/" + new_part, CT_WORKSHEET
    ))
    _clone_print_areas(book.files, book.files, src_name, src_index, new_name, len(sheet_infos(wb_xml)))
    # 透视表 cacheId 是工作簿级唯一约束，字节级搬运后必须重映射
    from ._pivot import remap_pivot_tables_for_sheet
    remap_pivot_tables_for_sheet(book.files, new_part)
    book.sst._sync()
    return new_name


def _copy_cellimages_for_sheet(src_files: dict[str, bytes], dst_files: dict[str, bytes],
                               ws_xml: str, opts: CopyOptions) -> None:
    """Migrate WPS DISPIMG cell-image entries referenced by a copied worksheet."""
    from ._media import (
        CT_IMAGE_JPEG, CT_IMAGE_PNG, NS_IMAGE,
        _add_override, _unique_part, cellimage_entries, dispimg_ids_in_sheet,
        ensure_cellimage_parts,
    )

    ids = dispimg_ids_in_sheet(ws_xml)
    if not ids or "xl/cellimages.xml" not in src_files:
        return
    src_ci = text_of(src_files, "xl/cellimages.xml")
    src_rels = {r["id"]: resolve_part("xl", r["target"])
                for r in rel_infos(text_of(src_files, "xl/_rels/cellimages.xml.rels"))}
    entries = {e["id"]: e for e in cellimage_entries(src_ci)}
    ci, rls = ensure_cellimage_parts(dst_files)
    dst_ci = text_of(dst_files, ci)
    dst_rls = text_of(dst_files, rls)
    have_ids = {e["id"] for e in cellimage_entries(dst_ci)}
    for img_id in ids:
        if img_id in have_ids or img_id not in entries:
            continue
        e = entries[img_id]
        media_src = src_rels.get(e["rid"])
        if not media_src or media_src not in src_files:
            continue
        media_dst = None
        if opts.media == MEDIA_SHARED:
            media_dst = next((p for p, b in dst_files.items()
                              if p.startswith("xl/media/") and b == src_files[media_src]), None)
        if media_dst is None:
            ext = os.path.splitext(media_src)[1]
            media_dst = _unique_part(dst_files, "xl/media/image", ext)
            dst_files[media_dst] = src_files[media_src]
            ctype = CT_IMAGE_JPEG if ext == ".jpg" else "image/webp" if ext == ".webp" else CT_IMAGE_PNG
            _add_override(dst_files, media_dst, ctype)
        new_rid = next_rid(dst_rls)
        rel = f'<Relationship Id="{new_rid}" Type="{NS_IMAGE}" Target="media/{media_dst.rsplit("/", 1)[-1]}"/>'
        dst_rls = dst_rls.replace("</Relationships>", rel + "</Relationships>", 1)
        pic_id = max([int(x) for x in re.findall(r'<xdr:cNvPr\b[^>]*\bid="(\d+)"', dst_ci)] or [0]) + 1
        block = re.sub(r'<xdr:cNvPr\b[^>]*\bid="\d+"', f'<xdr:cNvPr id="{pic_id}"', e["xml"], count=1)
        block = block.replace(f'r:embed="{e["rid"]}"', f'r:embed="{new_rid}"', 1)
        pos = dst_ci.rfind("</etc:cellImages>")
        dst_ci = dst_ci[:pos] + block + dst_ci[pos:] if pos != -1 else dst_ci + block
        have_ids.add(img_id)
    set_text(dst_files, ci, dst_ci)
    set_text(dst_files, rls, dst_rls)


def copy_sheet_across_books(
    src: Book, dst: Book, sheet_ref: object, new_name: str = "", opts: Optional[CopyOptions] = None
) -> str:
    opts = opts or CopyOptions()
    src_part, src_name, src_index, _ = resolve_sheet(src.files, sheet_ref)
    dst_wb = ensure_r_xmlns(text_of(dst.files, "xl/workbook.xml"))
    if not new_name:
        new_name = src_name + opts.suffix
    validate_sheet_name(new_name)
    new_name = unique_sheet_name(dst_wb, new_name, opts.rename_suffix or "_")
    dst_styles = ensure_styles_part(dst.files)
    merged_styles, xf_map, _, dxf_map = merge_styles(dst_styles, text_of(src.files, "xl/styles.xml"))
    set_text(dst.files, "xl/styles.xml", merged_styles)
    sst_items = extract_shared_strings(text_of(src.files, "xl/sharedStrings.xml")) if "xl/sharedStrings.xml" in src.files else []
    ws_xml = text_of(src.files, src_part)
    ws_xml = inline_shared_strings(ws_xml, sst_items)
    ws_xml = remap_style_indices(ws_xml, xf_map)
    if dxf_map:
        ws_xml = remap_dxf_ids(ws_xml, dxf_map)

    rels = text_of(dst.files, "xl/_rels/workbook.xml.rels")
    rid = next_rid(rels)
    sheet_id = next_sheet_id(dst_wb)
    used = {os.path.basename(r["target"]) for r in rel_infos(rels) if r["target"].startswith("worksheets/")}
    n = 1
    while f"sheet{n}.xml" in used:
        n += 1
    new_part = f"xl/worksheets/sheet{n}.xml"
    set_text(dst.files, new_part, ws_xml)
    _copy_related_parts(src.files, dst.files, src_part, new_part, opts)
    _copy_cellimages_for_sheet(src.files, dst.files, ws_xml, opts)
    tag = f'<sheet name="{safe_attr(new_name)}" sheetId="{sheet_id}" r:id="{rid}"/>'
    dst_wb = dst_wb.replace("</sheets>", tag + "</sheets>", 1)
    set_text(dst.files, "xl/workbook.xml", dst_wb)
    rel_entry = f'<Relationship Id="{rid}" Type="{NS_REL_DOC}/worksheet" Target="worksheets/sheet{n}.xml"/>'
    set_text(dst.files, "xl/_rels/workbook.xml.rels", rels.replace("</Relationships>", rel_entry + "</Relationships>", 1))
    set_text(dst.files, "[Content_Types].xml", insert_override_in_content_types(
        text_of(dst.files, "[Content_Types].xml"), "/" + new_part, CT_WORKSHEET
    ))
    _clone_print_areas(src.files, dst.files, src_name, src_index, new_name, len(sheet_infos(dst_wb)))
    from ._pivot import remap_pivot_tables_for_sheet
    remap_pivot_tables_for_sheet(dst.files, new_part)
    dst.sst._sync()
    return new_name


def book_copy_sheet(book: Book, sheet_ref: object, new_name: str = "",
                    media: str = MEDIA_SHARED, suffix: str = "_copy") -> str:
    return copy_sheet_in_book(book, sheet_ref, new_name, CopyOptions(media, suffix))


def book_copy_sheet_to(book: Book, dst_file: str, sheet_ref: object, new_name: str = "",
                       media: str = MEDIA_SHARED, suffix: str = "_copy") -> None:
    if dst_file and book.filename and os.path.abspath(dst_file) == os.path.abspath(book.filename):
        book.copy_sheet(sheet_ref, new_name, media=media, suffix=suffix)
        book.save()
        return
    if os.path.exists(dst_file) and os.path.getsize(dst_file) > 0:
        dst = Book.open(dst_file)
    else:
        dst = Book.create()
    copy_sheet_across_books(book, dst, sheet_ref, new_name, CopyOptions(media, suffix))
    dst.save_as(dst_file)


def copy_sheet(src: str, dst: str, sheet_ref: object, new_name: str = "",
               media: str = MEDIA_SHARED, suffix: str = "_copy") -> None:
    Book.open(src).copy_sheet_to(dst, sheet_ref, new_name, media=media, suffix=suffix)


def book_merge(book: Book, sources, rename: Optional[str] = None,
               rename_suffix: str = "_merge", media: str = MEDIA_SHARED) -> None:
    for item in sources:
        if isinstance(item, dict):
            src_file, sheet_ref = item.get("workbook"), item.get("sheet")
        else:
            src_file, sheet_ref = item
        if not src_file or sheet_ref is None:
            raise ValueError("合并源须包含 workbook 与 sheet")
        src = Book.open(src_file)
        _, src_name, _, _ = resolve_sheet(src.files, sheet_ref)
        name = rename if rename else src_name
        copy_sheet_across_books(src, book, sheet_ref, name,
                                CopyOptions(media, "_copy", rename_suffix or "_merge"))


def merge_workbook(dst: str, sources, rename: Optional[str] = None,
                   rename_suffix: str = "_merge", media: str = MEDIA_SHARED) -> None:
    b = Book.open(dst)
    b.merge(sources, rename=rename, rename_suffix=rename_suffix, media=media)
    b.save()
