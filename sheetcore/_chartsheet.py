"""图表工作表（Chartsheet）创建。

OOXML 中 chartsheet 不是 worksheet：由 workbook.xml.rels 的关系 Type 区分，
``<sheet>`` 元素本身没有 type 属性（CT_Sheet 只有 name/sheetId/state/r:id）。

部件链::

    workbook.xml --r:id--> xl/chartsheets/sheetN.xml (CT_Chartsheet)
    chartsheet   --r:id--> xl/drawings/drawingN.xml
    drawing      --r:id--> xl/charts/chartN.xml

图表 XML 复用 _extra._build_chart_xml，故高级特性在 chartsheet 上同样可用。
"""

from __future__ import annotations

from typing import TYPE_CHECKING

from ._book import Book
from ._extra import ChartOptions, NS_CHART, _build_chart_xml, _validate_chart_options
from ._media import (
    CT_DRAWING,
    NS_A,
    NS_DRAWING,
    NS_REL_DOC,
    NS_XDR,
    _add_override,
    _add_rel,
    _rel_path,
    _unique_part,
)
from ._pkg import (
    ensure_r_xmlns,
    next_rid,
    next_sheet_id,
    part_rls,
    rel_infos,
    set_text,
    sheet_infos,
    text_of,
    unique_sheet_name,
    validate_sheet_name,
)

if TYPE_CHECKING:
    pass

CT_CHARTSHEET = "application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml"
NS_CHART_REL = f"{NS_REL_DOC}/chartsheet"
NS_CHART_PART_REL = f"{NS_REL_DOC}/chart"
CT_CHART = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"
XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'


def _chartsheet_xml(drawing_rid: str) -> str:
    return (XML_DECL
            + '<chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
            + f' xmlns:r="{NS_REL_DOC}">'
            + '<sheetViews><sheetView workbookViewId="0" zoomToFit="1"/></sheetViews>'
            + f'<drawing r:id="{drawing_rid}"/></chartsheet>')


def _chartsheet_drawing_xml(chart_rid: str, width: int, height: int) -> str:
    cx, cy = width * 9525, height * 9525  # 1 px = 9525 EMU
    return (XML_DECL
            + f'<xdr:wsDr xmlns:xdr="{NS_XDR}" xmlns:a="{NS_A}" xmlns:r="{NS_REL_DOC}">'
            + '<xdr:absoluteAnchor>'
            + f'<xdr:pos x="0" y="0"/><xdr:ext cx="{cx}" cy="{cy}"/>'
            + '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>'
            + '<xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/>'
            + '</xdr:nvGraphicFramePr>'
            + f'<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></xdr:xfrm>'
            + f'<a:graphic><a:graphicData uri="{NS_CHART}">'
            + f'<c:chart xmlns:c="{NS_CHART}" xmlns:r="{NS_REL_DOC}" r:id="{chart_rid}"/>'
            + '</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/>'
            + '</xdr:absoluteAnchor></xdr:wsDr>')


def book_add_chartsheet(book: Book, name: str, opts: ChartOptions) -> str:
    """新建图表工作表，返回最终名称（同名自动避让）。"""
    validate_sheet_name(name)
    _validate_chart_options(opts)
    files = book.files

    chart_part = _unique_part(files, "xl/charts/chart", ".xml")
    set_text(files, chart_part, _build_chart_xml(opts))
    _add_override(files, chart_part, CT_CHART)

    drawing_part = _unique_part(files, "xl/drawings/drawing", ".xml")
    chart_rid = _add_rel(files, drawing_part, NS_CHART_PART_REL,
                         _rel_path(drawing_part.rsplit("/", 1)[0], chart_part))
    set_text(files, drawing_part, _chartsheet_drawing_xml(chart_rid, opts.width, opts.height))
    _add_override(files, drawing_part, CT_DRAWING)

    cs_part = _unique_part(files, "xl/chartsheets/sheet", ".xml")
    drawing_rid = _add_rel(files, cs_part, NS_DRAWING,
                           _rel_path(cs_part.rsplit("/", 1)[0], drawing_part))
    set_text(files, cs_part, _chartsheet_xml(drawing_rid))
    _add_override(files, cs_part, CT_CHARTSHEET)

    wb_xml = ensure_r_xmlns(text_of(files, "xl/workbook.xml"))
    infos = sheet_infos(wb_xml)
    final_name = unique_sheet_name(wb_xml, name)
    rels = text_of(files, "xl/_rels/workbook.xml.rels")
    rid = next_rid(rels)
    tag = (f'<sheet name="{final_name}" sheetId="{next_sheet_id(wb_xml)}" r:id="{rid}"/>')
    if "</sheets>" in wb_xml:
        wb_xml = wb_xml.replace("</sheets>", tag + "</sheets>", 1)
    else:
        wb_xml = wb_xml.replace("</workbook>", f"<sheets>{tag}</sheets></workbook>", 1)
    set_text(files, "xl/workbook.xml", wb_xml)
    rel_entry = (f'<Relationship Id="{rid}" Type="{NS_CHART_REL}" '
                 f'Target="{cs_part[len("xl/"):]}"/>')
    set_text(files, "xl/_rels/workbook.xml.rels",
             rels.replace("</Relationships>", rel_entry + "</Relationships>", 1))
    _ = infos
    return final_name


def add_chartsheet(path: str, name: str, opts: ChartOptions) -> str:
    """文件级便捷 API：新建图表工作表并保存，返回最终名称。"""
    b = Book.open(path)
    final = b.add_chartsheet(name, opts)
    b.save()
    return final


def is_chartsheet(path: str, ref: object) -> bool:
    """判断名称或 1 基序号对应的表是否为图表工作表。"""
    b = Book.open(path)
    files = b.files
    infos = sheet_infos(text_of(files, "xl/workbook.xml"))
    target = str(ref).strip()
    idx: int | None = None
    if target.isdigit() and 1 <= int(target) <= len(infos):
        idx = int(target) - 1
    if idx is None:
        for i, info in enumerate(infos):
            if info["name"] == target:
                idx = i
                break
    if idx is None:
        return False
    rid = infos[idx]["rid"]
    for r in rel_infos(text_of(files, "xl/_rels/workbook.xml.rels")):
        if r["id"] == rid:
            return r["type"] == NS_CHART_REL
    return False


Book.add_chartsheet = book_add_chartsheet
