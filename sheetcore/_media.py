"""Pictures (including WPS cell-embedded pictures), comments, hyperlinks,
data validations, conditional formatting, tables, protection and print settings.
"""

from __future__ import annotations

import os
import re
import struct
import uuid
from dataclasses import dataclass
from typing import Any, Optional

from ._book import Book, Sheet
from ._coords import SheetCoreError, parse_cell_ref
from ._pkg import (
    NS_MAIN,
    NS_REL_DOC,
    NS_REL_PKG,
    insert_override_in_content_types,
    next_rid,
    part_rls,
    rel_infos,
    resolve_part,
    set_text,
    text_of,
)
from ._styles import (
    apply_style_to_styles_xml, build_border, build_fill, build_font,
    extract_items, extract_block, upsert_block, validate_style_enums,
)
from ._xml import attr_of, safe_attr, safe_text, set_attr, set_xmlns

EMUPerPixel = 9525
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NS_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
NS_XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_HTML = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
NS_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
NS_COMMENTS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
NS_VML = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing"
NS_DRAWING = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"
NS_TABLE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table"

CT_DRAWING = "application/vnd.openxmlformats-officedocument.drawing+xml"
CT_VML = "application/vnd.openxmlformats-officedocument.vmlDrawing"
CT_COMMENTS = "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"
CT_TABLE = "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"
CT_IMAGE_PNG = "image/png"
CT_IMAGE_JPEG = "image/jpeg"
NS_ETC = "http://www.wps.cn/officeDocument/2017/etCustomData"
NS_CELLIMAGE_REL = "http://www.wps.cn/officeDocument/2020/cellImage"
CT_CELLIMAGES = "application/vnd.wps-officedocument.cellimage+xml"


@dataclass
class PictureInfo:
    cell: str
    rid: str
    target: str
    media_path: str
    ext: str


@dataclass
class PictureOptions:
    scale_x: float = 1.0
    scale_y: float = 1.0
    col_offset: int = 0
    row_offset: int = 0
    cell: str = "A1"


@dataclass
class Comment:
    cell: str
    text: str
    author: str = ""


@dataclass
class SheetProps:
    tab_color: str = ""
    show_grid_lines: Optional[bool] = None
    zoom_scale: Optional[int] = None
    right_to_left: Optional[bool] = None


@dataclass
class HeaderFooter:
    odd_header: str = ""
    odd_footer: str = ""


@dataclass
class PageMargins:
    left: float = 0.7
    right: float = 0.7
    top: float = 0.75
    bottom: float = 0.75
    header: float = 0.3
    footer: float = 0.3


@dataclass
class PageSetup:
    orientation: str = "portrait"
    paper_size: int = 9
    fit_to_width: int = 1
    fit_to_height: int = 1
    scale: Optional[int] = None


@dataclass
class PrinterSettings:
    page_setup: PageSetup = None
    page_margins: PageMargins = None
    header_footer: HeaderFooter = None


@dataclass
class ConditionalFormatRule:
    sqref: str
    cf_type: str
    formula: str = ""
    priority: int = 1
    dxf_id: Optional[int] = None
    style: Any = None


@dataclass
class DataValidation:
    sqref: str
    typ: str
    operator: str = ""
    formula1: str = ""
    formula2: str = ""
    allow_blank: bool = True


# ---------- Shared helpers ----------

def _ensure_rels(files: dict[str, bytes], base_part: str) -> tuple[str, str]:
    rp = part_rls(base_part)
    xml = text_of(files, rp)
    if not xml:
        xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' f'<Relationships xmlns="{NS_REL_PKG}"></Relationships>'
    return rp, xml


def _add_rel(files: dict[str, bytes], base_part: str, rel_type: str, target: str,
             external: bool = False) -> str:
    rp, xml = _ensure_rels(files, base_part)
    rid = next_rid(xml)
    mode = ' TargetMode="External"' if external else ""
    entry = f'<Relationship Id="{rid}" Type="{rel_type}" Target="{safe_attr(target)}"{mode}/>'
    set_text(files, rp, xml.replace("</Relationships>", entry + "</Relationships>", 1))
    return rid


def _unique_part(files: dict[str, bytes], prefix: str, ext: str) -> str:
    n = 1
    while True:
        cand = f"{prefix}{n}{ext}"
        if cand not in files:
            return cand
        n += 1


def _add_override(files: dict[str, bytes], part: str, ctype: str) -> None:
    set_text(files, "[Content_Types].xml", insert_override_in_content_types(
        text_of(files, "[Content_Types].xml"), "/" + part, ctype
    ))


def _insert_after_sheet_data(ws: str, block: str) -> str:
    i = ws.rfind("</sheetData>")
    if i != -1:
        at = i + len("</sheetData>")
        return ws[:at] + block + ws[at:]
    i = ws.rfind("</worksheet>")
    return ws[:i] + block + ws[i:] if i != -1 else ws + block


def _insert_before_worksheet_end(ws: str, block: str, order: list[str]) -> str:
    for anchor in order:
        i = ws.find(anchor)
        if i != -1:
            return ws[:i] + block + ws[i:]
    i = ws.rfind("</worksheet>")
    return ws[:i] + block + ws[i:] if i != -1 else ws + block


def _ensure_ns(ws: str, prefix: str, uri: str) -> str:
    if f'xmlns:{prefix}="' in ws:
        return ws
    m = re.search(r"<worksheet\b[^>]*>", ws)
    if m is None:
        return ws
    tag = m.group(0)
    new_tag = tag[:-2].rstrip() + f' xmlns:{prefix}="{uri}"/>' if tag.endswith("/>") else tag[:-1].rstrip() + f' xmlns:{prefix}="{uri}">'
    return ws[: m.start()] + new_tag + ws[m.end() :]


def _image_ext(data: bytes) -> str:
    if len(data) >= 3 and data[:3] == b"\xff\xd8\xff":
        return ".jpg"
    if len(data) >= 8 and data[1:4] == b"PNG":
        return ".png"
    if len(data) >= 12 and data[:4] == b"RIFF" and data[8:12] == b"WEBP":
        return ".webp"
    raise SheetCoreError("仅支持 PNG / JPEG / WEBP 图片格式")


def _image_size(data: bytes, ext: str) -> tuple[int, int]:
    if ext == ".png":
        if len(data) < 24 or data[:8] != b"\x89PNG\r\n\x1a\n":
            raise SheetCoreError("PNG 数据损坏")
        return struct.unpack(">II", data[16:24])
    if ext == ".jpg":
        i = 2
        while i < len(data) - 9:
            if data[i] != 0xFF:
                i += 1
                continue
            marker = data[i + 1]
            if marker in (0xD8, 0xD9, 0x01) or 0xD0 <= marker <= 0xD7:
                i += 2
                continue
            length = struct.unpack(">H", data[i + 2 : i + 4])[0]
            if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                h, w = struct.unpack(">HH", data[i + 5 : i + 9])
                return w, h
            i += 2 + length
    raise SheetCoreError("无法解析图片尺寸（需 PNG / JPEG）")


def excel_password_hash(password: str) -> str:
    def rotl15(h: int) -> int:
        return ((h << 1) | (h >> 14)) & 0x7FFF

    h = 0
    for ch in reversed(password):
        h = rotl15(h)
        h ^= ord(ch)
    h = rotl15(h)
    h ^= len(password)
    h ^= 0xCE4B
    return f"{h & 0xFFFF:04X}"


# ---------- Pictures ----------

def sheet_add_picture(
    sheet: Sheet, path: Optional[str] = None, cell: Optional[str] = None,
    scale_x: float = 1.0, scale_y: float = 1.0, col_offset: int = 0,
    row_offset: int = 0, data: Optional[bytes] = None,
) -> None:
    if path is not None:
        with open(path, "rb") as f:
            data = f.read()
    if not data:
        raise SheetCoreError("图片数据为空")
    ext = _image_ext(data)
    w_px, h_px = _image_size(data, ext)
    sx = scale_x if scale_x and scale_x > 0 else 1.0
    sy = scale_y if scale_y and scale_y > 0 else 1.0
    cx, cy = int(w_px * sx * EMUPerPixel), int(h_px * sy * EMUPerPixel)
    row0, col0 = parse_cell_ref(cell or "A1")
    files = sheet.book.files
    media = _unique_part(files, "xl/media/image", ext)
    set_text(files, media, "")  # placeholder to reserve name
    files[media] = data
    ctype = CT_IMAGE_JPEG if ext == ".jpg" else "image/webp" if ext == ".webp" else CT_IMAGE_PNG
    _add_override(files, media, ctype)

    ws = sheet.xml
    # 复用该工作表已有的 drawing 部件：早期版本每次都 _unique_part 新建
    # drawingN.xml 并追加一条 drawing 关系，但 <drawing r:id> 只写入一次，
    # 导致第二张图成为孤儿部件（Go 版 picture.go 已有正确的复用分支）。
    rel_dir = sheet.part.rsplit("/", 1)[0]
    rels_xml = text_of(files, part_rls(sheet.part))
    rid = ""
    dw = ""
    m = re.search(r'<drawing\b[^>]*\br:id="([^"]+)"', ws)
    if m:
        rid = m.group(1)
    for r in rel_infos(rels_xml):
        if r["type"] != NS_DRAWING:
            continue
        if rid and r["id"] != rid:
            continue
        cand = resolve_part(rel_dir, r["target"])
        if cand in files:
            dw, rid = cand, r["id"]
            break
    if not dw:
        dw = _unique_part(files, "xl/drawings/drawing", ".xml")
        rid = _add_rel(files, sheet.part, NS_DRAWING, _rel_path(rel_dir, dw))
        _add_override(files, dw, CT_DRAWING)
        set_text(files, dw,
                 '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                 f'<wsDr xmlns="{NS_XDR}" xmlns:a="{NS_A}" xmlns:r="{NS_REL_DOC}"></wsDr>')
    img_rid = _add_rel(files, dw, NS_IMAGE, _rel_path(dw.rsplit("/", 1)[0], media))

    dw_xml = text_of(files, dw)
    pic_id = len(re.findall(r"<cNvPr\b", dw_xml)) + 1
    anchor = (
        "<oneCellAnchor>"
        f"<from><col>{col0}</col><colOff>{col_offset * EMUPerPixel}</colOff>"
        f"<row>{row0}</row><rowOff>{row_offset * EMUPerPixel}</rowOff></from>"
        f'<ext cx="{cx}" cy="{cy}"/>'
        f'<pic><nvPicPr><cNvPr id="{pic_id}" name="Picture {pic_id}"/><cNvPicPr/></nvPicPr>'
        f'<blipFill><a:blip r:embed="{img_rid}"/><a:stretch><a:fillRect/></a:stretch></blipFill>'
        f'<spPr><a:prstGeom prst="rect"/><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm></spPr>'
        "</pic><clientData/></oneCellAnchor>"
    )
    i = dw_xml.rfind("</wsDr>")
    set_text(files, dw, dw_xml[:i] + anchor + dw_xml[i:] if i != -1 else dw_xml + anchor)
    if "<drawing" not in ws:
        ws = _insert_after_sheet_data(ws, f'<drawing r:id="{rid}"/>')
        ws = _ensure_ns(ws, "r", NS_REL_DOC)
        sheet.xml = ws


def _rel_path(base_dir: str, target: str) -> str:
    bd = base_dir.split("/") if base_dir else []
    tg = target.split("/")
    common = 0
    while common < len(bd) and common < len(tg) and bd[common] == tg[common]:
        common += 1
    return "/".join([".."] * (len(bd) - common) + tg[common:])


def ensure_cellimage_parts(files: dict[str, bytes]) -> tuple[str, str]:
    """Ensure workbook-level WPS cell-image parts and relationships exist."""
    ci, rls = "xl/cellimages.xml", "xl/_rels/cellimages.xml.rels"
    if ci not in files:
        set_text(files, ci,
                 '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                 f'<etc:cellImages xmlns:xdr="{NS_XDR}" xmlns:r="{NS_REL_DOC}" '
                 f'xmlns:a="{NS_A}" xmlns:etc="{NS_ETC}"></etc:cellImages>')
        _add_override(files, ci, CT_CELLIMAGES)
    if rls not in files:
        set_text(files, rls,
                 '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                 f'<Relationships xmlns="{NS_REL_PKG}"></Relationships>')
    wb_rls = "xl/_rels/workbook.xml.rels"
    wb_rel_xml = text_of(files, wb_rls)
    if NS_CELLIMAGE_REL not in wb_rel_xml:
        rid = next_rid(wb_rel_xml)
        entry = f'<Relationship Id="{rid}" Type="{NS_CELLIMAGE_REL}" Target="cellimages.xml"/>'
        set_text(files, wb_rls,
                 wb_rel_xml.replace("</Relationships>", entry + "</Relationships>", 1))
    return ci, rls


def cellimage_entries(cellimages_xml: str) -> list[dict[str, str]]:
    """Parse <etc:cellImage> blocks into {id, rid, xml} dictionaries."""
    out = []
    for m in re.finditer(r"(?s)<etc:cellImage\b[^>]*>.*?</etc:cellImage>", cellimages_xml):
        block = m.group(0)
        cnv = re.search(r'<xdr:cNvPr\b[^>]*\bname="([^"]+)"', block)
        blip = re.search(r'<a:blip\b[^>]*\br:embed="([^"]+)"', block)
        if cnv and blip:
            out.append({"id": cnv.group(1), "rid": blip.group(1), "xml": block})
    return out


def dispimg_ids_in_sheet(ws_xml: str) -> list[str]:
    """Extract DISPIMG image IDs referenced by cells in a worksheet."""
    return re.findall(r'DISPIMG\s*\(\s*&quot;([^&]+)&quot;', ws_xml, re.I) + \
        re.findall(r'DISPIMG\s*\(\s*"([^"]+)"', ws_xml, re.I)


def sheet_add_cell_picture(sheet: Sheet, cell: str, data: Optional[bytes] = None,
                           path: Optional[str] = None) -> None:
    """Insert a WPS cell-embedded picture via _xlfn.DISPIMG + cellimages.xml."""
    parse_cell_ref(cell)
    if path is not None:
        with open(path, "rb") as f:
            data = f.read()
    if not data:
        raise SheetCoreError("图片数据为空")
    ext = _image_ext(data)
    w_px, h_px = _image_size(data, ext)
    cx, cy = max(1, int(w_px * EMUPerPixel)), max(1, int(h_px * EMUPerPixel))
    files = sheet.book.files

    media = _unique_part(files, "xl/media/image", ext)
    files[media] = data
    _add_override(files, media, CT_IMAGE_JPEG if ext == ".jpg" else "image/webp" if ext == ".webp" else CT_IMAGE_PNG)

    ci, rls = ensure_cellimage_parts(files)
    ci_xml = text_of(files, ci)
    rls_xml = text_of(files, rls)
    entries = cellimage_entries(ci_xml)
    img_id = "ID_" + uuid.uuid4().hex.upper()
    while any(e["id"] == img_id for e in entries):
        img_id = "ID_" + uuid.uuid4().hex.upper()
    rid = next_rid(rls_xml)
    rel = (f'<Relationship Id="{rid}" Type="{NS_IMAGE}" '
           f'Target="media/{media.rsplit("/", 1)[-1]}"/>')
    set_text(files, rls, rls_xml.replace("</Relationships>", rel + "</Relationships>", 1))
    pic_id = max([int(e["id"]) for e in re.findall(r'<xdr:cNvPr\b[^>]*\bid="(\d+)"', ci_xml)] or [0]) + 1
    image_block = (
        "<etc:cellImage><xdr:pic><xdr:nvPicPr>"
        f'<xdr:cNvPr id="{pic_id}" name="{img_id}" descr="{img_id}"/><xdr:cNvPicPr/>'
        "</xdr:nvPicPr>"
        f'<xdr:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>'
        "<xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/>"
        f'<a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>'
        "</xdr:pic></etc:cellImage>"
    )
    i = ci_xml.rfind("</etc:cellImages>")
    set_text(files, ci, ci_xml[:i] + image_block + ci_xml[i:] if i != -1 else ci_xml + image_block)

    from ._cell import replace_or_insert_cell
    cell_xml = (
        f'<c r="{safe_attr(cell)}" t="str">'
        f'<f>_xlfn.DISPIMG(&quot;{img_id}&quot;,1)</f>'
        f'<v>=DISPIMG(&quot;{img_id}&quot;,1)</v>'
        "</c>"
    )
    sheet.xml = replace_or_insert_cell(sheet.xml, cell, cell_xml)


def sheet_get_pictures(sheet: Sheet) -> list[PictureInfo]:
    files = sheet.book.files
    rels = text_of(files, part_rls(sheet.part))
    rmap = {r["id"]: r for r in rel_infos(rels)}
    ws = sheet.xml
    out: list[PictureInfo] = []
    base_dir = sheet.part.rsplit("/", 1)[0]
    for rid, r in rmap.items():
        if r["type"] != NS_IMAGE:
            continue
        media = resolve_part(base_dir, r["target"])
        ext = os.path.splitext(media)[1]
        # For cell pictures, locate nearest cell anchor by row order (fallback A1)
        out.append(PictureInfo("", rid, r["target"], media, ext))
    # Try to read anchor positions from drawings
    for r in rmap.values():
        if r["type"] == NS_DRAWING:
            dw = resolve_part(base_dir, r["target"])
            dw_xml = text_of(files, dw)
            dw_rels = {x["id"]: resolve_part(dw.rsplit("/", 1)[0], x["target"])
                       for x in rel_infos(text_of(files, part_rls(dw)))}
            for m in re.finditer(r"(?s)<(?:xdr:)?oneCellAnchor\b.*?</(?:xdr:)?oneCellAnchor>", dw_xml):
                block = m.group(0)
                cm = re.search(r"<(?:xdr:)?col>(\d+)</(?:xdr:)?col>", block)
                rm = re.search(r"<(?:xdr:)?row>(\d+)</(?:xdr:)?row>", block)
                em = re.search(r'r:embed="([^"]*)"', block)
                if em and em.group(1) in dw_rels:
                    media = dw_rels[em.group(1)]
                    from ._coords import col_num0_to_letters
                    cell = col_num0_to_letters(int(cm.group(1))) + str(int(rm.group(1)) + 1) if cm and rm else ""
                    out.append(PictureInfo(cell, em.group(1), "", media, os.path.splitext(media)[1]))
    # WPS cell-embedded pictures: cell formula -> cellimages.xml -> cellimages.xml.rels -> media
    ci_xml = text_of(files, "xl/cellimages.xml")
    if ci_xml:
        id_to_rid = {e["id"]: e["rid"] for e in cellimage_entries(ci_xml)}
        ci_rels = {r["id"]: resolve_part("xl", r["target"])
                   for r in rel_infos(text_of(files, "xl/_rels/cellimages.xml.rels"))}
        seen = {(p.cell, p.media_path) for p in out}
        for m in re.finditer(
            r'(?s)<c\b[^>]*\br="([^"]+)"[^>]*>\s*<f[^>]*>\s*_xlfn\.DISPIMG\s*\(\s*&quot;([^&]+)&quot;',
            ws, re.I,
        ):
            cell, img_id = m.group(1), m.group(2)
            rid = id_to_rid.get(img_id)
            media = ci_rels.get(rid) if rid else None
            if media and (cell, media) not in seen:
                out.append(PictureInfo(cell, rid or "", "", media, os.path.splitext(media)[1]))
                seen.add((cell, media))
    return out


def sheet_extract_picture(sheet: Sheet, target: str, output_path: str) -> None:
    for info in sheet_get_pictures(sheet):
        if target in (info.cell, info.rid, info.media_path, info.target):
            with open(output_path, "wb") as f:
                f.write(sheet.book.files[info.media_path])
            return
    raise SheetCoreError(f"找不到图片: {target!r}")


# ---------- Hyperlinks ----------

def sheet_add_hyperlink(sheet: Sheet, cell: str, url: str, display_text: str = "") -> None:
    if display_text:
        sheet.set_cell_str(cell, display_text)
    files = sheet.book.files
    rid = _add_rel(files, sheet.part, NS_HTML, url, external=True)
    ws = _ensure_ns(sheet.xml, "r", NS_REL_DOC)
    tag = f'<hyperlink ref="{cell}" r:id="{rid}" display="{safe_attr(display_text or url)}"/>'
    if "<hyperlinks>" in ws:
        ws = ws.replace("<hyperlinks>", "<hyperlinks>" + tag, 1)
    else:
        ws = _insert_before_worksheet_end(
            ws, "<hyperlinks>" + tag + "</hyperlinks>",
            ["<pageMargins", "<pageSetup", "<headerFooter", "<drawing", "</worksheet>"],
        )
    sheet.xml = ws


def sheet_get_hyperlinks(sheet: Sheet) -> list[dict[str, str]]:
    rels = {r["id"]: r["target"] for r in rel_infos(text_of(sheet.book.files, part_rls(sheet.part)))}
    out = []
    for m in re.finditer(r'<hyperlink\b([^>]*)/>', sheet.xml):
        attrs = m.group(1)
        rid = attr_of("<x " + attrs + "/>", "r:id")
        out.append({
            "ref": attr_of("<x " + attrs + "/>", "ref"),
            "target": rels.get(rid, attr_of("<x " + attrs + "/>", "location")),
            "display": attr_of("<x " + attrs + "/>", "display"),
        })
    return out


# ---------- Comments ----------

def sheet_add_comment(sheet: Sheet, cell: str, text: str, author: str = "") -> None:
    files = sheet.book.files
    ws = sheet.xml
    existing = sheet_get_comments(sheet)
    existing = [c for c in existing if c.cell != cell]
    existing.append(Comment(cell, text, author))
    sheet_dir = sheet.part.rsplit("/", 1)[0]
    srels = part_rls(sheet.part)
    old_rels = text_of(files, srels)
    old_cpath = ""
    old_vml = ""
    for r in rel_infos(old_rels):
        if r["type"] == NS_COMMENTS:
            old_cpath = resolve_part(sheet_dir, r["target"])
        elif r["type"] == NS_VML:
            old_vml = resolve_part(sheet_dir, r["target"])
    cpath = old_cpath or _unique_part(files, "xl/comments", ".xml")
    items = "".join(
        f'<comment ref="{safe_attr(c.cell)}" authorId="{i}" shapeId="{i}">'
        f'<text><t>{safe_text(c.text)}</t></text></comment>'
        for i, c in enumerate(existing)
    )
    authors = "".join(f"<author>{safe_text(c.author)}</author>" for c in existing)
    set_text(files, cpath,
             '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
             f'<comments xmlns="{NS_MAIN}"><authors>{authors}</authors><commentList>{items}</commentList></comments>')
    _add_override(files, cpath, CT_COMMENTS)
    # Remove old comment rel if any, then re-add pointing to the same part
    old = old_rels
    for r in rel_infos(old):
        if r["type"] in (NS_COMMENTS, NS_VML):
            old = old.replace(r["tag"], "", 1)
    set_text(files, srels, old)
    rid = _add_rel(files, sheet.part, NS_COMMENTS, _rel_path(sheet_dir, cpath))
    vml = old_vml or _unique_part(files, "xl/drawings/vmlDrawing", ".vml")
    shapes = []
    for i, c in enumerate(existing):
        col0, row0 = parse_cell_ref(c.cell)
        shapes.append(
            f'<v:shape id="_x0000_s{i + 1026}" type="#_x0000_t202" '
            'style="position:absolute; margin-left:59.25pt;margin-top:1.5pt;width:144px;height:79px;'
            'z-index:1;visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto">'
            '<v:fill color2="#ffffe1"/><v:shadow color="black" obscured="t"/>'
            '<v:path o:connecttype="none"/>'
            '<v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>'
            '<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/>'
            f"<x:AutoFill>False</x:AutoFill><x:Row>{row0}</x:Row><x:Column>{col0}</x:Column>"
            "</x:ClientData></v:shape>"
        )
    set_text(files, vml,
             '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
             'xmlns:x="urn:schemas-microsoft-com:office:excel">'
             f'<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>'
             '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe">'
             '<v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>'
             + "".join(shapes) + "</xml>")
    _add_override(files, vml, CT_VML)
    vml_rid = _add_rel(files, sheet.part, NS_VML, _rel_path(sheet_dir, vml))
    ws = re.sub(r"<legacyDrawing\b[^>]*/>", "", ws)
    ws = _insert_before_worksheet_end(ws, f'<legacyDrawing r:id="{vml_rid}"/>', ["<drawing", "</worksheet>"])
    ws = _ensure_ns(ws, "r", NS_REL_DOC)
    sheet.xml = ws
    _ = rid


def sheet_get_comments(sheet: Sheet) -> list[Comment]:
    files = sheet.book.files
    out = []
    for r in rel_infos(text_of(files, part_rls(sheet.part))):
        if r["type"] != NS_COMMENTS:
            continue
        cpath = resolve_part(sheet.part.rsplit("/", 1)[0], r["target"])
        xml = text_of(files, cpath)
        authors = [xml_unescape(m.group(1)) for m in re.finditer(r"<author>(.*?)</author>", xml, re.S)]
        for m in re.finditer(r'(?s)<comment\b([^>]*)>(.*?)</comment>', xml):
            ref = attr_of("<x " + m.group(1) + "/>", "ref")
            aid = attr_of("<x " + m.group(1) + "/>", "authorId")
            txt = "".join(xml_unescape(t.group(1)) for t in re.finditer(r"(?s)<t\b[^>]*>(.*?)</t>", m.group(2)))
            author = authors[int(aid)] if aid.isdigit() and int(aid) < len(authors) else ""
            out.append(Comment(ref, txt, author))
    return out


def sheet_get_comment(sheet: Sheet, cell: str) -> str:
    for c in sheet_get_comments(sheet):
        if c.cell == cell:
            return c.text
    return ""


def xml_unescape(s: str) -> str:
    import html
    return html.unescape(s)


# ---------- Data validation ----------

def sheet_add_data_validation(sheet: Sheet, ref: str, typ: str, op: str,
                              formula1: str, formula2: str = "", allow_blank: bool = True) -> None:
    attrs = f'type="{safe_attr(typ)}" sqref="{safe_attr(ref)}"'
    if op:
        attrs += f' operator="{safe_attr(op)}"'
    if allow_blank:
        attrs += ' allowBlank="1"'
    inner = ""
    if formula1:
        inner += f"<formula1>{safe_text(formula1)}</formula1>"
    if formula2:
        inner += f"<formula2>{safe_text(formula2)}</formula2>"
    entry = f"<dataValidation {attrs}>{inner}</dataValidation>" if inner else f"<dataValidation {attrs}/>"
    ws = sheet.xml
    m = re.search(r"(?s)<dataValidations\b([^>]*)>(.*?)</dataValidations>", ws)
    if m:
        cnt = m.group(2).count("<dataValidation ") + 1
        block = set_attr(f"<dataValidations{m.group(1)}>", "count", str(cnt)) + m.group(2) + entry + "</dataValidations>"
        ws = ws[: m.start()] + block + ws[m.end() :]
    else:
        block = f'<dataValidations count="1">{entry}</dataValidations>'
        ws = _insert_before_worksheet_end(ws, block, ["<hyperlinks", "<printOptions", "<pageMargins", "</worksheet>"])
    sheet.xml = ws


def sheet_add_data_validation_list(sheet: Sheet, ref: str, values: list[str], allow_blank: bool = True) -> None:
    formula = '"' + ",".join(str(v).replace('"', '""') for v in values) + '"'
    sheet_add_data_validation(sheet, ref, "list", "", formula, "", allow_blank)


def sheet_get_data_validations(sheet: Sheet) -> list[DataValidation]:
    out = []
    for m in re.finditer(r'(?s)<dataValidation\b([^>]*?)(?:/>|>(.*?)</dataValidation>)', sheet.xml):
        attrs = m.group(1)
        inner = m.group(2) or ""
        f1 = re.search(r"(?s)<formula1>(.*?)</formula1>", inner)
        f2 = re.search(r"(?s)<formula2>(.*?)</formula2>", inner)
        out.append(DataValidation(
            attr_of("<x " + attrs + "/>", "sqref"),
            attr_of("<x " + attrs + "/>", "type"),
            attr_of("<x " + attrs + "/>", "operator"),
            xml_unescape(f1.group(1)) if f1 else "",
            xml_unescape(f2.group(1)) if f2 else "",
            attr_of("<x " + attrs + "/>", "allowBlank") in ("1", "true"),
        ))
    return out


# ---------- Conditional formatting ----------

def _build_dxf(style: Any) -> str:
    """由 Style 构造 <dxf>（与 Go 版 sheet_extra.go:buildDXF 一致）。"""
    out = "<dxf>"
    if style.font is not None and not style.font.is_empty():
        out += build_font(style.font)
    if style.fill is not None and style.fill.color:
        out += build_fill(style.fill)
    if style.border is not None and not style.border.is_empty():
        out += build_border(style.border)
    return out + "</dxf>"


def _ensure_dxf(files: dict[str, bytes], style: Any) -> int:
    """把条件格式命中样式写入 dxfs，返回 dxfId。

    早期版本通过「apply_style_to_styles_xml 是否新增 cellXfs」推断 dxf，
    样式已存在时直接返回 0（指向错误/不存在的 dxf），且把 xf 的子元素
    直接塞进 <dxf>。改为直接由 Style 构造 dxf 并复用已有条目。
    """
    styles = text_of(files, "xl/styles.xml")
    if not styles:
        from ._pkg import default_styles_xml
        styles = default_styles_xml()
    validate_style_enums(style)
    dxf = _build_dxf(style)
    dxfs = extract_items(extract_block(styles, "dxfs"), "dxf")
    idx = next((i for i, d in enumerate(dxfs) if d == dxf), -1)
    if idx == -1:
        dxfs.append(dxf)
        idx = len(dxfs) - 1
    styles2 = upsert_block(styles, "dxfs", dxfs, "dxf")
    set_text(files, "xl/styles.xml", styles2)
    return idx


def sheet_set_conditional_format(sheet: Sheet, ref: str, cf_type: str, formula: str,
                                 priority: int, style: Any) -> None:
    dxf_id = _ensure_dxf(sheet.book.files, style)
    rule = f'<cfRule type="{safe_attr(cf_type)}" dxfId="{dxf_id}" priority="{priority}"'
    if formula:
        rule += f'><formula>{safe_text(formula)}</formula></cfRule>'
    else:
        rule += "/>"
    ws = sheet.xml
    block = f'<conditionalFormatting sqref="{safe_attr(ref)}">{rule}</conditionalFormatting>'
    ws = _insert_before_worksheet_end(ws, block, ["<dataValidations", "<hyperlinks", "<printOptions", "<pageMargins", "</worksheet>"])
    sheet.xml = ws


def sheet_set_conditional_format_rules(sheet: Sheet, ref: str, rules: list[ConditionalFormatRule]) -> None:
    """Set multiple conditional-formatting rules on ``ref`` (auto-assigns priorities)."""
    if not rules:
        return
    ws = sheet.xml
    # Remove existing conditionalFormatting blocks that overlap the same sqref
    ws = re.sub(
        r'(?s)<conditionalFormatting\b[^>]*\bsqref="' + re.escape(ref) + r'"[^>]*>.*?</conditionalFormatting>',
        "", ws,
    )
    parts = []
    for i, r in enumerate(rules):
        if r.style is not None:
            dxf_id = _ensure_dxf(sheet.book.files, r.style)
        elif r.dxf_id is not None:
            dxf_id = r.dxf_id
        else:
            dxf_id = _ensure_dxf(sheet.book.files, Style())
        priority = r.priority if r.priority > 0 else i + 1
        tag = f'<cfRule type="{safe_attr(r.cf_type)}" dxfId="{dxf_id}" priority="{priority}"'
        tag += f'><formula>{safe_text(r.formula)}</formula></cfRule>' if r.formula else "/>"
        parts.append(tag)
    block = f'<conditionalFormatting sqref="{safe_attr(ref)}">' + "".join(parts) + "</conditionalFormatting>"
    ws = _insert_before_worksheet_end(ws, block, ["<dataValidations", "<hyperlinks", "<printOptions", "<pageMargins", "</worksheet>"])
    sheet.xml = ws


def sheet_get_conditional_formats(sheet: Sheet) -> list[ConditionalFormatRule]:
    out = []
    for m in re.finditer(r'(?s)<conditionalFormatting\b([^>]*)>(.*?)</conditionalFormatting>', sheet.xml):
        sqref = attr_of("<x " + m.group(1) + "/>", "sqref")
        for r in re.finditer(r'(?s)<cfRule\b([^>]*?)(?:/>|>(.*?)</cfRule>)', m.group(2)):
            attrs = r.group(1)
            fm = re.search(r"(?s)<formula>(.*?)</formula>", r.group(2) or "")
            did = attr_of("<x " + attrs + "/>", "dxfId")
            out.append(ConditionalFormatRule(
                sqref, attr_of("<x " + attrs + "/>", "type"),
                xml_unescape(fm.group(1)) if fm else "",
                int(attr_of("<x " + attrs + "/>", "priority") or "1"),
                int(did) if did.isdigit() else None,
            ))
    return out


# ---------- Tables ----------

def sheet_add_table(sheet: Sheet, ref: str, name: str) -> None:
    files = sheet.book.files
    tpath = _unique_part(files, "xl/tables/table", ".xml")
    tid = _add_rel(files, sheet.part, NS_TABLE, _rel_path(sheet.part.rsplit("/", 1)[0], tpath))
    from ._coords import new_range_rect
    rect = new_range_rect(ref)
    columns = "".join(
        f'<tableColumn id="{c + 1}" name="Column{c + 1}"/>' for c in range(rect.w)
    )
    table_id = int(tid[3:]) if tid.startswith("rId") and tid[3:].isdigit() else 1
    set_text(files, tpath,
             '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
             f'<table xmlns="{NS_MAIN}" id="{table_id}" name="{safe_attr(name)}" displayName="{safe_attr(name)}" '
             f'ref="{safe_attr(ref)}" totalsRowShown="0">'
             f'<autoFilter ref="{safe_attr(ref)}"/>'
             f'<tableColumns count="{rect.w}">{columns}</tableColumns>'
             '<tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" '
             'showRowStripes="1" showColumnStripes="0"/></table>')
    _add_override(files, tpath, CT_TABLE)
    ws = sheet.xml
    part = f'<tablePart r:id="{tid}"/>'
    tp = re.search(r'(?s)<tableParts\b[^>]*?(?:/>|>(.*?)</tableParts>)', ws)
    if tp:
        # 复用已有 <tableParts>：追加一个 tablePart 并同步 count，
        # 否则会产生多个 <tableParts> 块（Go 版 sheet_extra.go 已正确处理）。
        inner = tp.group(1) or ""
        count = len(re.findall(r"<tablePart\b", inner)) + 1
        block = set_attr(tp.group(0), "count", str(count))
        if block.endswith("/>"):
            block = block[:-2] + ">" + part + "</tableParts>"
        else:
            block = block.replace("</tableParts>", part + "</tableParts>")
        ws = ws[: tp.start()] + block + ws[tp.end() :]
    else:
        ws = _insert_before_worksheet_end(ws, f'<tableParts count="1">{part}</tableParts>',
                                          ["<drawing", "<legacyDrawing", "</worksheet>"])
    ws = _ensure_ns(ws, "r", NS_REL_DOC)
    sheet.xml = ws


# ---------- Protection / properties / print ----------

def sheet_protect(sheet: Sheet, password_hash: str = "") -> None:
    ws = sheet.xml
    tag = '<sheetProtection sheet="1" selectLockedCells="1" selectUnlockedCells="1"'
    if password_hash:
        tag += f' password="{safe_attr(password_hash)}"'
    tag += "/>"
    ws = re.sub(r"<sheetProtection\b[^>]*/>", tag, ws, count=1) if "<sheetProtection" in ws else _insert_after_sheet_data(ws, tag)
    sheet.xml = ws


def sheet_protect_with_password(sheet: Sheet, plaintext: str) -> None:
    sheet_protect(sheet, excel_password_hash(plaintext) if plaintext else "")


def sheet_unprotect(sheet: Sheet) -> None:
    sheet.xml = re.sub(r"<sheetProtection\b[^>]*/>", "", sheet.xml, count=1)


def book_protect_workbook(book: Book, password: str = "") -> None:
    wb = text_of(book.files, "xl/workbook.xml")
    tag = f'<workbookProtection workbookPassword="{safe_attr(excel_password_hash(password))}" lockStructure="1"/>' if password else '<workbookProtection lockStructure="1"/>'
    wb = re.sub(r"<workbookProtection\b[^>]*/>", tag, wb, count=1) if "<workbookProtection" in wb else wb.replace("</workbook>", tag + "</workbook>", 1)
    set_text(book.files, "xl/workbook.xml", wb)


def book_unprotect_workbook(book: Book) -> None:
    set_text(book.files, "xl/workbook.xml", re.sub(r"<workbookProtection\b[^>]*/>", "", text_of(book.files, "xl/workbook.xml"), count=1))


def sheet_set_props(sheet: Sheet, props: SheetProps) -> None:
    ws = sheet.xml
    ws = re.sub(r"<tabColor\b[^>]*/?>", "", ws)
    if props.tab_color:
        tag = f'<tabColor rgb="{safe_attr(props.tab_color)}"/>'
        if re.search(r"<sheetPr\b[^>]*>", ws):
            ws = re.sub(r"(<sheetPr\b[^>]*>)", r"\1" + tag, ws, count=1)
        else:
            ws = re.sub(r"(<worksheet\b[^>]*>)", r"\1<sheetPr>" + tag + "</sheetPr>", ws, count=1)
    views = ""
    if props.show_grid_lines is not None:
        views += f' showGridLines="{1 if props.show_grid_lines else 0}"'
    if props.zoom_scale is not None:
        views += f' zoomScale="{int(props.zoom_scale)}"'
    if props.right_to_left is not None:
        views += f' rightToLeft="{1 if props.right_to_left else 0}"'
    if views:
        if "<sheetView" in ws:
            ws = re.sub(r"(<sheetView\b[^>]*?)(/?>)", lambda m: m.group(1) + views + m.group(2), ws, count=1)
        else:
            block = '<sheetViews><sheetView workbookViewId="0"' + views + '/></sheetViews>'
            sd = re.search(r"<sheetData\b", ws)
            if sd:
                ws = ws[: sd.start()] + block + ws[sd.start() :]
            else:
                ws = re.sub(r"(<worksheet\b[^>]*>)", lambda m: m.group(1) + block, ws, count=1)
    sheet.xml = ws


def sheet_set_printer_settings(sheet: Sheet, settings: PrinterSettings) -> None:
    ws = sheet.xml
    ps = settings.page_setup or PageSetup()
    pm = settings.page_margins or PageMargins()
    hf = settings.header_footer or HeaderFooter()
    setup = (f'<pageSetup paperSize="{ps.paper_size}" orientation="{safe_attr(ps.orientation)}" '
             f'fitToWidth="{ps.fit_to_width}" fitToHeight="{ps.fit_to_height}"')
    if ps.scale is not None:
        setup += f' scale="{ps.scale}"'
    setup += "/>"
    margins = (
        f'<pageMargins left="{pm.left}" right="{pm.right}" top="{pm.top}" '
        f'bottom="{pm.bottom}" header="{pm.header}" footer="{pm.footer}"/>'
    )
    hf_xml = ""
    if hf.odd_header or hf.odd_footer:
        hf_xml = "<headerFooter>"
        if hf.odd_header:
            hf_xml += f"<oddHeader>{safe_text(hf.odd_header)}</oddHeader>"
        if hf.odd_footer:
            hf_xml += f"<oddFooter>{safe_text(hf.odd_footer)}</oddFooter>"
        hf_xml += "</headerFooter>"
    # 必须先整块删除已有 <headerFooter>...</headerFooter>（含子节点），
    # 否则只删开标签会留下孤儿 </headerFooter>，生成非法 XML。
    ws = re.sub(r"(?s)<headerFooter\b[^>]*>.*?</headerFooter>|<headerFooter\b[^>]*/>", "", ws)
    for tag in ("<pageSetup", "<pageMargins"):
        ws = re.sub(r"<" + tag[1:] + r"\b[^>]*/?>", "", ws)
    ws = _insert_before_worksheet_end(ws, margins + setup + hf_xml,
                                      ["<drawing", "<legacyDrawing", "<tableParts", "</worksheet>"])
    sheet.xml = ws


def sheet_get_printer_settings(sheet: Sheet) -> PrinterSettings:
    ws = sheet.xml
    m = re.search(r"<pageSetup\b([^>]*)/>", ws)
    ps = PageSetup()
    if m:
        a = m.group(1)
        if attr_of("<x " + a + "/>", "orientation"):
            ps.orientation = attr_of("<x " + a + "/>", "orientation")
        for k in ("paperSize", "fitToWidth", "fitToHeight", "scale"):
            v = attr_of("<x " + a + "/>", k)
            if v.isdigit():
                setattr(ps, {"paperSize": "paper_size", "fitToWidth": "fit_to_width", "fitToHeight": "fit_to_height", "scale": "scale"}[k], int(v))
    mm = re.search(r"<pageMargins\b([^>]*)/>", ws)
    pm = PageMargins()
    if mm:
        for k in ("left", "right", "top", "bottom", "header", "footer"):
            v = attr_of("<x " + mm.group(1) + "/>", k)
            try:
                setattr(pm, k, float(v))
            except ValueError:
                pass
    hf = HeaderFooter()
    hm = re.search(r"(?s)<oddHeader>(.*?)</oddHeader>", ws)
    fm = re.search(r"(?s)<oddFooter>(.*?)</oddFooter>", ws)
    if hm:
        hf.odd_header = xml_unescape(hm.group(1))
    if fm:
        hf.odd_footer = xml_unescape(fm.group(1))
    return PrinterSettings(ps, pm, hf)


# ---------- Install methods onto Sheet / Book ----------

Sheet.add_picture = sheet_add_picture
Sheet.add_picture_from_bytes = lambda self, data, **kw: sheet_add_picture(self, data=data, **kw)
Sheet.add_cell_picture = sheet_add_cell_picture
Sheet.add_cell_picture_from_bytes = lambda self, cell, data: sheet_add_cell_picture(self, cell, data=data)
Sheet.get_pictures = sheet_get_pictures
Sheet.extract_picture = sheet_extract_picture
Sheet.add_hyperlink = sheet_add_hyperlink
Sheet.get_hyperlinks = sheet_get_hyperlinks
Sheet.add_comment = sheet_add_comment
Sheet.get_comment = sheet_get_comment
Sheet.get_comments = sheet_get_comments
Sheet.add_data_validation = sheet_add_data_validation
Sheet.add_data_validation_list = sheet_add_data_validation_list
Sheet.get_data_validations = sheet_get_data_validations
Sheet.set_conditional_format = sheet_set_conditional_format
Sheet.set_conditional_format_rules = sheet_set_conditional_format_rules
Sheet.get_conditional_formats = sheet_get_conditional_formats
Sheet.add_table = sheet_add_table
Sheet.protect = sheet_protect
Sheet.protect_with_password = sheet_protect_with_password
Sheet.unprotect = sheet_unprotect
Sheet.set_props = sheet_set_props
Sheet.set_printer_settings = sheet_set_printer_settings
Sheet.get_printer_settings = sheet_get_printer_settings
Book.protect_workbook = book_protect_workbook
Book.unprotect_workbook = book_unprotect_workbook
