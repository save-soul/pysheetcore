"""Chart creation and streaming write/read helpers."""

from __future__ import annotations

import datetime as _dt
import os
import re
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass, field
from typing import Any, Iterable, Optional

from ._book import Book, Sheet
from ._cell import CellType, build_cell_xml, iter_cells
from ._coords import SheetCoreError, new_cell_ref, parse_cell_ref
from ._media import (
    NS_A,
    NS_DRAWING,
    NS_REL_DOC,
    NS_XDR,
    CT_DRAWING,
    _add_override,
    _add_rel,
    _ensure_ns,
    _insert_after_sheet_data,
    _rel_path,
    _unique_part,
    _add_override as _add_ct,
)
from ._pkg import blank_workbook_map, part_rls, read_zip, rel_infos, resolve_part, set_text, text_of, write_zip
from ._xml import safe_attr, safe_text

CHART_BAR = "barChart"
CHART_LINE = "lineChart"
CHART_PIE = "pieChart"
CHART_SCATTER = "scatterChart"
CHART_AREA = "areaChart"
CHART_DOUGHNUT = "doughnutChart"
CHART_RADAR = "radarChart"
CHART_BUBBLE = "bubbleChart"
CHART_SURFACE = "surfaceChart"
CHART_BAR_3D = "bar3DChart"
CHART_LINE_3D = "line3DChart"
CHART_PIE_3D = "pie3DChart"

VALID_CHART_TYPES = {
    CHART_BAR, CHART_LINE, CHART_PIE, CHART_SCATTER, CHART_AREA,
    CHART_DOUGHNUT, CHART_RADAR, CHART_BUBBLE, CHART_SURFACE,
    CHART_BAR_3D, CHART_LINE_3D, CHART_PIE_3D,
}
CHART_TYPES_NEED_GROUPING = {CHART_BAR, CHART_LINE, CHART_AREA, CHART_BAR_3D, CHART_LINE_3D}
CT_CHART = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"
NS_CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart"
NS_CHART_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"


@dataclass
class ChartSeries:
    name: str = ""
    name_ref: str = ""
    categories: str = ""
    values: str = ""
    bubble_size: str = ""  # 仅气泡图：<c:bubbleSize> 引用
    secondary: bool = False  # 绘制在次坐标轴上（双轴/组合图）
    trendline: Optional["TrendlineOptions"] = None


@dataclass
class TrendlineOptions:
    """趋势线定义；由 Excel 打开时拟合，本库只写 OOXML 定义、不做计算。"""

    type: str = "linear"
    order: int = 2       # polynomial 阶数 (2-6)
    period: int = 2      # movingAverage 周期
    disp_equation: bool = False
    disp_rsqr: bool = False


@dataclass
class ChartPlot:
    """plotArea 内的一个图表组；多个组即组合图，secondary=True 使用次坐标轴。"""

    type: str = ""
    bar_dir: str = ""
    grouping: str = ""
    series: list[ChartSeries] = field(default_factory=list)
    secondary: bool = False


@dataclass
class ChartOptions:
    type: str = CHART_BAR
    title: str = ""
    bar_dir: str = "col"
    grouping: str = ""
    series: list[ChartSeries] = field(default_factory=list)
    anchor: str = "E2"
    width: int = 480
    height: int = 290
    show_legend: Optional[bool] = None
    legend_pos: str = "r"
    plots: list[ChartPlot] = field(default_factory=list)
    data_table: bool = False


TRENDLINE_TYPES = {
    "linear": "linear", "exponential": "exp", "logarithmic": "log",
    "polynomial": "poly", "power": "power", "movingAverage": "movingAvg",
    "exp": "exp", "log": "log", "poly": "poly", "movingAvg": "movingAvg",
}


def _validate_trendline(t: TrendlineOptions) -> None:
    if not t.type:
        t.type = "linear"
    if t.type not in TRENDLINE_TYPES:
        raise SheetCoreError(
            f"不支持的趋势线类型 {t.type!r}（linear / exponential / logarithmic / "
            "polynomial / power / movingAverage）")
    if t.type in ("polynomial", "poly"):
        if t.order < 2:
            t.order = 2
        if t.order > 6:
            raise SheetCoreError(f"多项式趋势线阶数须在 2-6 之间，得到 {t.order}")
    if t.type in ("movingAverage", "movingAvg") and t.period < 2:
        t.period = 2


def _default_grouping(chart_type: str) -> str:
    if chart_type in (CHART_BAR, CHART_BAR_3D):
        return "clustered"
    if chart_type in CHART_TYPES_NEED_GROUPING:
        return "standard"
    return ""


def _normalize_chart_plots(opts: ChartOptions) -> list[ChartPlot]:
    """统一「显式 plots 组合图」与「传统 series + secondary 双轴」两条路径。"""
    if opts.plots:
        out: list[ChartPlot] = []
        for p in opts.plots:
            typ = p.type or opts.type
            grouping = p.grouping or opts.grouping
            if typ in CHART_TYPES_NEED_GROUPING and not grouping:
                grouping = _default_grouping(typ)
            out.append(ChartPlot(
                type=typ, bar_dir=p.bar_dir or opts.bar_dir,
                grouping=grouping, series=p.series, secondary=p.secondary))
        return out
    primary = [se for se in opts.series if not se.secondary]
    secondary = [se for se in opts.series if se.secondary]
    out = []
    if primary:
        out.append(ChartPlot(type=opts.type, bar_dir=opts.bar_dir,
                             grouping=opts.grouping, series=primary))
    if secondary:
        out.append(ChartPlot(type=opts.type, bar_dir=opts.bar_dir,
                             grouping=opts.grouping, series=secondary,
                             secondary=True))
    return out


def _validate_chart_options(opts: ChartOptions) -> None:
    if opts.type not in VALID_CHART_TYPES:
        raise SheetCoreError(f"不支持的图表类型 {opts.type!r}")
    if opts.bar_dir not in ("col", "bar"):
        raise SheetCoreError(f"无效的条形方向 {opts.bar_dir!r}，应为 col 或 bar")
    if opts.type in CHART_TYPES_NEED_GROUPING:
        valid = {"standard", "stacked", "percentStacked"}
        if opts.type in (CHART_BAR, CHART_BAR_3D):
            valid.add("clustered")
            if not opts.grouping:
                opts.grouping = "clustered"
        elif not opts.grouping:
            opts.grouping = "standard"
        if opts.grouping not in valid:
            raise SheetCoreError(f"无效的分组方式 {opts.grouping!r}")
    if opts.width <= 0:
        opts.width = 480
    if opts.height <= 0:
        opts.height = 290
    if opts.anchor == "":
        opts.anchor = "E2"
    if not new_cell_ref(opts.anchor):
        raise SheetCoreError(f"无效的锚点单元格: {opts.anchor!r}")
    total = 0
    for plot in _normalize_chart_plots(opts):
        if plot.type not in VALID_CHART_TYPES:
            raise SheetCoreError(f"不支持的图表类型 {plot.type!r}")
        for se in plot.series:
            total += 1
            if not se.values:
                raise SheetCoreError(f"第 {total} 个系列缺少 Values")
            if not se.name and not se.name_ref:
                raise SheetCoreError(f"第 {total} 个系列缺少名称")
            if se.trendline is not None:
                _validate_trendline(se.trendline)
    if total == 0:
        raise SheetCoreError("至少需要一个数据系列")
    if opts.legend_pos not in ("r", "l", "t", "b", "tr"):
        raise SheetCoreError(f"无效的图例位置 {opts.legend_pos!r}")


def _build_trendline(t: Optional[TrendlineOptions]) -> str:
    if t is None:
        return ""
    typ = TRENDLINE_TYPES.get(t.type, "linear")
    out = ['<c:trendline><c:name/>',
           '<c:spPr><a:ln w="19050"><a:solidFill><a:srgbClr val="000000"/>'
           '</a:solidFill></a:ln></c:spPr>',
           f'<c:trendlineType val="{typ}"/>']
    if typ == "poly":
        out.append(f'<c:order val="{t.order}"/>')
    if typ == "movingAvg":
        out.append(f'<c:period val="{t.period}"/>')
    if t.disp_equation:
        out.append('<c:dispEq val="1"/>')
    if t.disp_rsqr:
        out.append('<c:dispRSqr val="1"/>')
    out.append("</c:trendline>")
    return "".join(out)


def _build_chart_group(plot: ChartPlot, ax_ids: bool, index: list[int]) -> str:
    out = [f"<c:{plot.type}>"]
    if plot.type in (CHART_BAR, CHART_BAR_3D):
        out.append(f'<c:barDir val="{safe_attr(plot.bar_dir)}"/>')
    if plot.type in CHART_TYPES_NEED_GROUPING and plot.grouping:
        out.append(f'<c:grouping val="{safe_attr(plot.grouping)}"/>')
    if plot.type in (CHART_SCATTER, CHART_BUBBLE):
        out.append('<c:varyColors val="0"/>')
    if plot.type == CHART_SCATTER:
        out.append('<c:scatterStyle val="lineMarker"/>')
    if plot.type == CHART_BUBBLE:
        out.append('<c:bubbleScale val="100"/>')
    for se in plot.series:
        i = index[0]
        index[0] = i + 1
        out.append("<c:ser>")
        out.append(f'<c:idx val="{i}"/><c:order val="{i}"/>')
        if se.name_ref:
            out.append(f"<c:tx><c:strRef><c:f>{safe_text(se.name_ref)}</c:f></c:strRef></c:tx>")
        elif se.name:
            out.append(f"<c:tx><c:v>{safe_text(se.name)}</c:v></c:tx>")
        # trendline 在 CT_*Ser 中位于 cat/val 之前，顺序写错会让 Excel 判图表无效
        out.append(_build_trendline(se.trendline))
        if plot.type in (CHART_SCATTER, CHART_BUBBLE):
            # 散点/气泡图必须用 xVal/yVal（CT_NumDataSource），
            # 用分类图的 cat/val 会导致 Excel 判定图表无效。
            if se.categories:
                out.append(f"<c:xVal><c:numRef><c:f>{safe_text(se.categories)}</c:f></c:numRef></c:xVal>")
            out.append(f"<c:yVal><c:numRef><c:f>{safe_text(se.values)}</c:f></c:numRef></c:yVal>")
            if plot.type == CHART_BUBBLE and se.bubble_size:
                out.append(f"<c:bubbleSize><c:numRef><c:f>{safe_text(se.bubble_size)}</c:f></c:numRef></c:bubbleSize>")
        else:
            if se.categories:
                out.append(f"<c:cat><c:strRef><c:f>{safe_text(se.categories)}</c:f></c:strRef></c:cat>")
            out.append(f"<c:val><c:numRef><c:f>{safe_text(se.values)}</c:f></c:numRef></c:val>")
        out.append("</c:ser>")
    if ax_ids:
        cat_id, val_id = (3, 4) if plot.secondary else (1, 2)
        out.append(f'<c:axId val="{cat_id}"/><c:axId val="{val_id}"/>')
    out.append(f"</c:{plot.type}>")
    return "".join(out)


def _build_chart_axes(secondary: bool) -> str:
    def axis(aid: int, cross: int, tag: str, pos: str, crosses: str, deleted: str) -> str:
        return (f"<c:{tag}><c:axId val=\"{aid}\"/>"
                '<c:scaling><c:orientation val="minMax"/></c:scaling>'
                f'<c:delete val="{deleted}"/><c:axPos val="{pos}"/>'
                f'<c:crossAx val="{cross}"/><c:crosses val="{crosses}"/></c:{tag}>')
    out = [axis(1, 2, "catAx", "b", "autoZero", "0"),
           axis(2, 1, "valAx", "l", "autoZero", "0")]
    if secondary:
        out.append(axis(3, 4, "catAx", "b", "autoZero", "1"))
        out.append(axis(4, 3, "valAx", "r", "max", "0"))
    return "".join(out)


def _build_chart_xml(opts: ChartOptions) -> str:
    """单组且无次轴/数据表时输出与旧版字节一致，只有高级特性才追加 axId 与坐标轴。"""
    out = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        f'<c:chartSpace xmlns:c="{NS_CHART}" xmlns:a="{NS_A}" xmlns:r="{NS_REL_DOC}">',
        "<c:chart>",
    ]
    if opts.title:
        out.append(
            "<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>"
            + safe_text(opts.title)
            + "</a:t></a:r></a:p></c:rich></c:tx><c:overlay val=\"0\"/></c:title>"
            '<c:autoTitleDeleted val="0"/>'
        )
    else:
        out.append('<c:autoTitleDeleted val="1"/>')
    show = True if opts.show_legend is None else opts.show_legend
    if show:
        out.append(f'<c:legend><c:legendPos val="{safe_attr(opts.legend_pos)}"/><c:overlay val="0"/></c:legend>')
    plots = _normalize_chart_plots(opts)
    secondary = any(p.secondary for p in plots)
    advanced = secondary or len(plots) > 1 or opts.data_table
    out.append("<c:plotArea><c:layout/>")
    index = [0]
    for plot in plots:
        out.append(_build_chart_group(plot, advanced, index))
    if advanced:
        out.append(_build_chart_axes(secondary))
    if opts.data_table:
        out.append('<c:dTable><c:showHorzBorder val="1"/><c:showVertBorder val="1"/>'
                   '<c:showOutline val="1"/><c:showKeys val="1"/></c:dTable>')
    out.append('</c:plotArea><c:plotVisOnly val="1"/></c:chart></c:chartSpace>')
    return "".join(out)


def sheet_add_chart(sheet: Sheet, opts: ChartOptions) -> None:
    _validate_chart_options(opts)
    files = sheet.book.files
    chart_path = _unique_part(files, "xl/charts/chart", ".xml")
    set_text(files, chart_path, _build_chart_xml(opts))
    _add_override(files, chart_path, CT_CHART)

    # Find existing drawing relationship
    srels = text_of(files, part_rls(sheet.part))
    drawing_rid = ""
    drawing_path = ""
    for r in rel_infos(srels):
        if r["type"] == NS_DRAWING:
            cand = resolve_part(sheet.part.rsplit("/", 1)[0], r["target"])
            if cand in files:
                drawing_rid, drawing_path = r["id"], cand
                break
    if not drawing_path:
        drawing_path = _unique_part(files, "xl/drawings/drawing", ".xml")
        set_text(files, drawing_path,
                 '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                 f'<xdr:wsDr xmlns:xdr="{NS_XDR}" xmlns:a="{NS_A}" xmlns:r="{NS_REL_DOC}"></xdr:wsDr>')
        drawing_rid = _add_rel(files, sheet.part, NS_DRAWING, _rel_path(sheet.part.rsplit("/", 1)[0], drawing_path))
        _add_override(files, drawing_path, CT_DRAWING)
        ws = _ensure_ns(sheet.xml, "r", NS_REL_DOC)
        ws = _insert_after_sheet_data(ws, f'<drawing r:id="{drawing_rid}"/>')
        sheet.xml = ws

    chart_rid = _add_rel(files, drawing_path, NS_CHART_REL, _rel_path(drawing_path.rsplit("/", 1)[0], chart_path))
    dw = text_of(files, drawing_path)
    idx = len(re.findall(r"<xdr:twoCellAnchor\b", dw))
    row0, col0 = parse_cell_ref(opts.anchor)
    col_span = max(opts.width // 64, 1)
    row_span = max(opts.height // 20, 1)
    anchor = (
        '<xdr:twoCellAnchor editAs="oneCell">'
        f"<xdr:from><xdr:col>{col0}</xdr:col><xdr:colOff>0</xdr:colOff>"
        f"<xdr:row>{row0}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
        f"<xdr:to><xdr:col>{col0 + col_span}</xdr:col><xdr:colOff>0</xdr:colOff>"
        f"<xdr:row>{row0 + row_span}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"
        '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>'
        f'<xdr:cNvPr id="{idx + 2}" name="Chart {idx + 1}"/><xdr:cNvGraphicFramePr/>'
        "</xdr:nvGraphicFramePr><xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm>"
        f'<a:graphic><a:graphicData uri="{NS_CHART}">'
        f'<c:chart xmlns:c="{NS_CHART}" xmlns:r="{NS_REL_DOC}" r:id="{chart_rid}"/>'
        "</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>"
    )
    i = dw.rfind("</xdr:wsDr>")
    set_text(files, drawing_path, dw[:i] + anchor + dw[i:] if i != -1 else dw + anchor)


def add_chart(path: str, sheet_ref: object, opts: ChartOptions) -> None:
    b = Book.open(path)
    b.sheet(sheet_ref).add_chart(opts)
    b.save()


# ---------- Streaming ----------

class StreamWriter:
    """Append-only streaming writer for large sheets; writes on finish()."""

    def __init__(self, path: str, sheet: str = "Sheet1"):
        self.path = path
        self.book = Book.create()
        self.sheet = self.book.sheet(sheet)
        self._max_row = 0
        self._closed = False

    def append_row(self, values: Iterable[Any]) -> None:
        if self._closed:
            raise SheetCoreError("StreamWriter 已关闭")
        row = self._max_row + 1
        cells = []
        for c, v in enumerate(values):
            style_idx = 0
            if isinstance(v, StreamCell):
                style_idx, v = v.style, v.value
            if v is None:
                continue
            from ._coords import col_num0_to_letters
            ref = col_num0_to_letters(c) + str(row)
            if style_idx:
                from ._cell import inject_s_attr
                s_attr = f' s="{style_idx}"'
            else:
                s_attr = ""
            if isinstance(v, bool):
                ct, val, t = CellType.BOOL, "1" if v else "0", ' t="b"'
            elif isinstance(v, (_dt.datetime, _dt.date)):
                if isinstance(v, _dt.datetime):
                    d = v.astimezone(_dt.timezone.utc) if v.tzinfo else v
                    val = d.strftime("%Y-%m-%dT%H:%M:%SZ")
                else:
                    val = v.isoformat() + "T00:00:00Z"
                ct, t = CellType.NUMERIC, ' t="d"'
            elif isinstance(v, (int, float)):
                ct, val, t = CellType.NUMERIC, str(int(v)) if isinstance(v, int) or float(v).is_integer() else repr(float(v)), ""
            else:
                ct, val, t = CellType.STRING, str(self.sheet.sst.ensure(str(v))), ' t="s"'
            cell = build_cell_xml(ref, t, ct, val)
            cells.append(inject_s_attr(cell, s_attr) if s_attr else cell)
        if not cells:
            self._max_row = row
            return
        ws = self.sheet.xml
        tag = f'<row r="{row}">' + "".join(cells) + "</row>"
        i = ws.rfind("</sheetData>")
        set_text(self.book.files, self.sheet.part, ws[:i] + tag + ws[i:] if i != -1 else ws + tag)
        self._max_row = row

    @staticmethod
    def _col_name(n: int) -> str:
        from ._coords import col_num0_to_letters
        return col_num0_to_letters(n - 1)

    def write_row(self, values: Iterable[Any]) -> None:
        self.append_row(values)

    def finish(self) -> None:
        if not self._closed:
            self.book.save_as(self.path)
            self._closed = True

    def close(self) -> None:
        self.finish()

    def __enter__(self) -> "StreamWriter":
        return self

    def __exit__(self, *args) -> None:
        self.finish()


def stream_writer(path: str, sheet: str = "Sheet1") -> StreamWriter:
    return StreamWriter(path, sheet)


def stream_rows(path: str, sheet_ref: object = "Sheet1") -> Iterable[list[Any]]:
    """Iterate rows of an xlsx file with minimal memory overhead."""
    b = Book.open(path)
    s = b.sheet(sheet_ref)
    ws = text_of(b.files, s.part)
    cells = iter_cells(ws)
    if not cells:
        return
    from ._cell import cell_value
    from ._coords import parse_cell_ref
    grouped: dict[int, list[tuple[int, Any]]] = {}
    for ref in cells:
        r0, c0 = parse_cell_ref(ref)
        v = cell_value(b.files, ws, ref)
        if isinstance(v, str) and cells[ref][0].find('t="d"') != -1:
            try:
                v = _dt.datetime.fromisoformat(v.replace("Z", "+00:00"))
            except ValueError:
                pass
        if v is not None:
            grouped.setdefault(r0, []).append((c0, v))
    for r0 in sorted(grouped):
        row = [None] * (max(c for c, _ in grouped[r0]) + 1)
        for c, v in grouped[r0]:
            row[c] = v
        yield row


class StreamCell:
    """Typed value + style index for streaming writes (equivalent to Go's StreamCell)."""

    def __init__(self, value: Any, style: int = 0):
        self.value = value
        self.style = style


def time_cell(value: _dt.datetime, style: int = 0) -> StreamCell:
    return StreamCell(value, style)


class StreamReader:
    """Low-memory streaming reader over one worksheet of an xlsx archive."""

    def __init__(self, path: str, sheet_ref: object = "Sheet1"):
        self.path = path
        self._zf = zipfile.ZipFile(path, "r")
        names = set(self._zf.namelist())
        meta = {n: self._zf.read(n) for n in ("xl/workbook.xml", "xl/_rels/workbook.xml.rels") if n in names}
        from ._pkg import resolve_sheet
        self.part, self.name, self.index, _ = resolve_sheet(meta, sheet_ref)
        self.sst: list[str] = []
        if "xl/sharedStrings.xml" in names:
            from ._cell import extract_shared_strings
            self.sst = extract_shared_strings(self._zf.read("xl/sharedStrings.xml").decode("utf-8"))

    @staticmethod
    def _local(tag: str) -> str:
        return tag.rsplit("}", 1)[-1]

    def _cell_value(self, elem: ET.Element) -> Any:
        from ._cell import typed_value
        t = elem.attrib.get("t", "")
        inner = list(elem)
        f = next((e for e in inner if self._local(e.tag) == "f"), None)
        v = next((e for e in inner if self._local(e.tag) == "v"), None)
        is_el = next((e for e in inner if self._local(e.tag) == "is"), None)
        if is_el is not None:
            return "".join("".join(e.itertext()) for e in is_el if self._local(e.tag) == "t")
        if v is not None:
            raw = "".join(v.itertext())
            if t == "s":
                idx = int(raw) if raw.isdigit() else -1
                return self.sst[idx] if 0 <= idx < len(self.sst) else None
            if t == "d":
                try:
                    return _dt.datetime.fromisoformat(raw.replace("Z", "+00:00"))
                except ValueError:
                    return raw
            return typed_value(raw, t)
        if f is not None:
            return "=" + "".join(f.itertext())
        return None

    def iter_rows(self) -> Iterable[list[Any]]:
        with self._zf.open(self.part) as fh:
            for _, elem in ET.iterparse(fh, events=("end",)):
                if self._local(elem.tag) != "row":
                    continue
                row: list[Any] = []
                for c in elem:
                    if self._local(c.tag) != "c":
                        continue
                    m = re.match(r"([A-Za-z]+)", c.attrib.get("r", ""))
                    if m:
                        from ._coords import col_letters_to_num0
                        c0 = col_letters_to_num0(m.group(1))
                    else:
                        c0 = len(row)
                    val = self._cell_value(c)
                    while len(row) < c0:
                        row.append(None)
                    if c0 < len(row):
                        row[c0] = val
                    else:
                        row.append(val)
                yield row
                elem.clear()

    def close(self) -> None:
        self._zf.close()

    def __enter__(self) -> "StreamReader":
        return self

    def __exit__(self, *args) -> None:
        self.close()


def open_reader(path: str, sheet_ref: object = "Sheet1") -> StreamReader:
    return StreamReader(path, sheet_ref)


stream_open = open_reader
new_stream_writer = stream_writer


Sheet.add_chart = sheet_add_chart
