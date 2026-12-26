"""Style model, styles.xml editing, named styles and outline controls.

Follows the Go implementation's safe string-editing model so that existing
styles, namespace prefixes and WPS extensions remain untouched.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Optional

from ._coords import SheetCoreError, rect_cells
from ._xml import attr_of, normalize_ws, safe_attr, set_attr

VALID_PATTERNS = {
    "none", "solid", "darkDown", "darkGray", "darkGrid", "darkHorizontal",
    "darkTrellis", "darkUp", "darkVertical", "gray0625", "gray125",
    "lightDown", "lightGray", "lightGrid", "lightHorizontal", "lightTrellis",
    "lightUp", "lightVertical",
}
VALID_UNDERLINES = {"", "single", "double", "singleAccounting", "doubleAccounting"}
VALID_BORDER_STYLES = {
    "", "thin", "medium", "thick", "double", "dashDot", "dashDotDot", "dashed",
    "dotted", "hair", "mediumDashDot", "mediumDashDotDot", "mediumDashed",
    "slantDashDot",
}
VALID_HORIZONTAL = {"", "left", "center", "right", "general", "fill", "justify", "centerContinuous", "distributed"}
VALID_VERTICAL = {"", "top", "center", "bottom", "justify", "distributed"}

_XF_RE = re.compile(r"(?s)<xf\b[^>]*/>|<xf\b[^>]*>.*?</xf>")
_BLOCK_RE_CACHE: dict[str, re.Pattern[str]] = {}


@dataclass
class FontStyle:
    bold: bool = False
    italic: bool = False
    underline: str = ""
    strike: bool = False
    size: float = 0
    name: str = ""
    color: str = ""

    def is_empty(self) -> bool:
        return not (
            self.bold or self.italic or self.underline or self.strike
            or self.size or self.name or self.color
        )


@dataclass
class FillStyle:
    color: str = ""
    pattern_type: str = "solid"


@dataclass
class BorderSide:
    style: str = ""
    color: str = ""


@dataclass
class BorderStyle:
    left: BorderSide = field(default_factory=BorderSide)
    right: BorderSide = field(default_factory=BorderSide)
    top: BorderSide = field(default_factory=BorderSide)
    bottom: BorderSide = field(default_factory=BorderSide)
    diagonal: BorderSide = field(default_factory=BorderSide)

    def is_empty(self) -> bool:
        return not any(
            (getattr(self, s).style for s in ("left", "right", "top", "bottom", "diagonal"))
        )


@dataclass
class AlignmentStyle:
    horizontal: str = ""
    vertical: str = ""
    wrap_text: bool = False


@dataclass
class Style:
    font: Optional[FontStyle] = None
    fill: Optional[FillStyle] = None
    border: Optional[BorderStyle] = None
    alignment: Optional[AlignmentStyle] = None
    num_fmt: str = ""
    num_fmt_id: int = 0


@dataclass(frozen=True)
class NamedStyleRef:
    name: str
    index: int


def fmt_num(v: float) -> str:
    if isinstance(v, int) or float(v).is_integer():
        return str(int(v))
    return repr(float(v)).rstrip("0").rstrip(".")


def validate_style_enums(s: Style) -> None:
    if s.font is not None and s.font.underline not in VALID_UNDERLINES:
        raise SheetCoreError(f"无效的下划线类型: {s.font.underline!r}")
    if s.fill is not None and s.fill.color and s.fill.pattern_type and s.fill.pattern_type not in VALID_PATTERNS:
        raise SheetCoreError(f"无效的填充图案: {s.fill.pattern_type!r}")
    if s.border is not None:
        for side in ("left", "right", "top", "bottom", "diagonal"):
            st = getattr(s.border, side)
            if st.style not in VALID_BORDER_STYLES:
                raise SheetCoreError(f"无效的边框 {side} 线型: {st.style!r}")
    if s.alignment is not None:
        if s.alignment.horizontal not in VALID_HORIZONTAL:
            raise SheetCoreError(f"无效的水平对齐: {s.alignment.horizontal!r}")
        if s.alignment.vertical not in VALID_VERTICAL:
            raise SheetCoreError(f"无效的垂直对齐: {s.alignment.vertical!r}")


def build_font(f: FontStyle) -> str:
    parts = ["<font>"]
    if f.bold:
        parts.append("<b/>")
    if f.italic:
        parts.append("<i/>")
    if f.underline:
        parts.append(f'<u val="{safe_attr(f.underline)}"/>')
    if f.strike:
        parts.append("<strike/>")
    parts.append(f'<sz val="{fmt_num(f.size) if f.size else "11"}"/>')
    if f.color:
        parts.append(f'<color rgb="{safe_attr(f.color)}"/>')
    if f.name:
        parts.append(f'<name val="{safe_attr(f.name)}"/>')
    parts.append("</font>")
    return "".join(parts)


def build_fill(f: FillStyle) -> str:
    pat = f.pattern_type or "solid"
    inner = f'<patternFill patternType="{safe_attr(pat)}">'
    if f.color:
        inner += f'<fgColor rgb="{safe_attr(f.color)}"/>'
        inner += '<bgColor indexed="64"/>'
    inner += "</patternFill>"
    return "<fill>" + inner + "</fill>"


def build_border(b: BorderStyle) -> str:
    parts = ["<border>"]
    for side in ("left", "right", "top", "bottom", "diagonal"):
        s = getattr(b, side)
        if s.style:
            inner = f'<color rgb="{safe_attr(s.color)}"/>' if s.color else ""
            parts.append(f'<{side} style="{safe_attr(s.style)}">{inner}</{side}>')
        else:
            parts.append(f"<{side}/>")
    parts.append("</border>")
    return "".join(parts)


def build_xf_for_style(
    s: Style, font_id: Optional[int] = None, fill_id: int = 0,
    border_id: int = 0, num_fmt_id: int = 0,
) -> str:
    fid = 0 if font_id is None else font_id
    attrs = (
        f'numFmtId="{num_fmt_id}" fontId="{fid}" fillId="{fill_id}" '
        f'borderId="{border_id}" xfId="0" applyFont="1" applyFill="1" '
        f'applyBorder="1" applyNumberFormat="1"'
    )
    if s.alignment is not None:
        attrs += ' applyAlignment="1"'
        al = ["<alignment"]
        if s.alignment.horizontal:
            al.append(f' horizontal="{safe_attr(s.alignment.horizontal)}"')
        if s.alignment.vertical:
            al.append(f' vertical="{safe_attr(s.alignment.vertical)}"')
        if s.alignment.wrap_text:
            al.append(' wrapText="1"')
        al.append("/>")
        return f"<xf {attrs}>" + "".join(al) + "</xf>"
    return f"<xf {attrs}/>"


def extract_block(styles: str, tag: str) -> str:
    """Return concatenated body of all <tag> blocks (tolerates duplicate blocks)."""
    pat = _BLOCK_RE_CACHE.setdefault(
        tag,
        re.compile(r"(?s)<" + re.escape(tag) + r"\b[^>]*>(.*?)</" + re.escape(tag) + r">"),
    )
    return "".join(m.group(1) for m in pat.finditer(styles))


def extract_items(block: str, item_tag: str) -> list[str]:
    if item_tag == "xf":
        return _XF_RE.findall(block)
    pat = _BLOCK_RE_CACHE.setdefault(
        "item_" + item_tag,
        re.compile(r"(?s)<" + re.escape(item_tag) + r"\b[^>]*>.*?</" + re.escape(item_tag) + r">|<" + re.escape(item_tag) + r"\b[^>]*/>"),
    )
    return pat.findall(block)


def extract_block_xfs(styles: str, block: str) -> list[str]:
    return extract_items(extract_block(styles, block), "xf")


_ITEM_TAGS = {
    "fonts": "font", "fills": "fill", "borders": "border", "numFmts": "numFmt",
    "cellXfs": "xf", "cellStyleXfs": "xf", "cellStyles": "cellStyle", "dxfs": "dxf",
}


def replace_block_text(styles: str, tag: str, new_body: str) -> str:
    """Replace the first <tag> block and remove any duplicate blocks."""
    pat = re.compile(r"(?s)(<" + re.escape(tag) + r"\b[^>]*>)(.*?)(</" + re.escape(tag) + r">)")
    ms = list(pat.finditer(styles))
    if not ms:
        return styles
    item_tag = _ITEM_TAGS.get(tag, tag)
    count = len(extract_items(new_body, item_tag))
    open_tag = set_attr(ms[0].group(1), "count", str(count))
    for m in reversed(ms[1:]):
        styles = styles[: m.start()] + styles[m.end() :]
    return styles[: ms[0].start()] + open_tag + new_body + ms[0].group(3) + styles[ms[0].end() :]


def upsert_block(styles: str, tag: str, items: list[str], item_tag: str) -> str:
    body = "".join(items)
    if extract_block(styles, tag) or f"<{tag}" in styles:
        return replace_block_text(styles, tag, body)
    block = f'<{tag} count="{len(items)}">' + body + f"</{tag}>"
    anchor = "<fonts"
    idx = styles.find(anchor)
    if idx == -1:
        m = re.search(r"<styleSheet\b[^>]*>", styles)
        if m is None:
            return styles
        idx = m.end()
    return styles[:idx] + block + styles[idx:]


def ensure_item(items: list[str], elem: str) -> int:
    norm = normalize_ws(elem)
    for i, it in enumerate(items):
        if normalize_ws(it) == norm:
            return i
    items.append(elem)
    return len(items) - 1


def default_font() -> str:
    return '<font><sz val="11"/><name val="Calibri"/><family val="2"/></font>'


def default_border() -> str:
    return "<border><left/><right/><top/><bottom/><diagonal/></border>"


def default_xf() -> str:
    return '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'


def apply_style_to_styles_xml(styles_xml: str, s: Style) -> tuple[str, int]:
    validate_style_enums(s)
    fonts = extract_items(extract_block(styles_xml, "fonts"), "font")
    fills = extract_items(extract_block(styles_xml, "fills"), "fill")
    borders = extract_items(extract_block(styles_xml, "borders"), "border")
    num_fmts = extract_items(extract_block(styles_xml, "numFmts"), "numFmt")
    cell_xfs = extract_items(extract_block(styles_xml, "cellXfs"), "xf")
    if not fonts:
        fonts = [default_font()]
    if not fills:
        fills = [
            '<fill><patternFill patternType="none"/></fill>',
            '<fill><patternFill patternType="gray125"/></fill>',
        ]
    elif len(fills) == 1:
        fills.append('<fill><patternFill patternType="gray125"/></fill>')
    if not borders:
        borders = [default_border()]
    if not cell_xfs:
        cell_xfs = [default_xf()]

    font_id = 0
    if s.font is not None and not s.font.is_empty():
        font_id = ensure_item(fonts, build_font(s.font))
    fill_id = 0
    if s.fill is not None and s.fill.color:
        pat = s.fill.pattern_type or "solid"
        if pat not in VALID_PATTERNS:
            raise SheetCoreError(f"无效的填充图案: {pat!r}")
        fill_id = ensure_item(fills, build_fill(FillStyle(s.fill.color, pat)))
    border_id = 0
    if s.border is not None and not s.border.is_empty():
        border_id = ensure_item(borders, build_border(s.border))
    num_fmt_id = 0
    if s.num_fmt:
        existing = next((attr_of(e, "numFmtId") for e in num_fmts if attr_of(e, "formatCode") == s.num_fmt), None)
        if existing is not None:
            num_fmt_id = int(existing)
        else:
            used = {attr_of(e, "numFmtId") for e in num_fmts}
            nid = 164
            while str(nid) in used:
                nid += 1
            num_fmt_id = nid
            num_fmts.append(f'<numFmt numFmtId="{nid}" formatCode="{safe_attr(s.num_fmt)}"/>')

    new_xf = build_xf_for_style(s, font_id, fill_id, border_id, num_fmt_id)
    norm = normalize_ws(new_xf)
    for i, xf in enumerate(cell_xfs):
        if normalize_ws(xf) == norm:
            return rebuild_styles(styles_xml, fonts, fills, borders, num_fmts, cell_xfs), i
    idx = len(cell_xfs)
    cell_xfs.append(new_xf)
    return rebuild_styles(styles_xml, fonts, fills, borders, num_fmts, cell_xfs), idx


def rebuild_styles(
    styles_xml: str, fonts: list[str], fills: list[str], borders: list[str],
    num_fmts: list[str], cell_xfs: list[str],
) -> str:
    out = styles_xml
    if not out.startswith("<?xml"):
        out = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + out
    if 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"' not in out:
        m = re.search(r"<styleSheet\b[^>]*>", out)
        if m and "xmlns=" not in m.group(0):
            out = out[: m.end() - 1] + ' xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"' + out[m.end() - 1 :]
    out = upsert_block(out, "numFmts", num_fmts, "numFmt")
    out = upsert_block(out, "fonts", fonts, "font")
    out = upsert_block(out, "fills", fills, "fill")
    out = upsert_block(out, "borders", borders, "border")
    out = upsert_block(out, "cellXfs", cell_xfs, "xf")
    return out


def extract_xf_at(styles_xml: str, idx: int) -> str:
    xfs = extract_block_xfs(styles_xml, "cellXfs")
    if 0 <= idx < len(xfs):
        return xfs[idx]
    return '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'


def set_cell_xf_xf_id(styles_xml: str, idx: int, xf_id: int) -> str:
    m = re.search(r"(?s)(<cellXfs\b[^>]*>)(.*?)(</cellXfs>)", styles_xml)
    if m is None:
        return styles_xml
    xfs = _XF_RE.findall(m.group(2))
    if idx < 0 or idx >= len(xfs):
        return styles_xml
    xf = xfs[idx]
    new_xf = set_attr(xf, "xfId", str(xf_id))
    return styles_xml[: m.start()] + m.group(1) + m.group(2).replace(xf, new_xf, 1) + m.group(3) + styles_xml[m.end() :]


def insert_before_element(s: str, anchors: list[str], block: str) -> str:
    for a in anchors:
        i = s.find(a)
        if i != -1:
            return s[:i] + block + s[i:]
    return s + block


def register_cell_style(styles_xml: str, name: str, style_xf_idx: int, cell_xf_idx: int) -> tuple[str, int]:
    entry = f'<cellStyle name="{safe_attr(name)}" xfId="{style_xf_idx}"/>'
    m = re.search(r"(?s)(<cellStyles\b[^>]*>)(.*?)(</cellStyles>)", styles_xml)
    if m is not None:
        count = m.group(2).count("<cellStyle ")
        inner = m.group(2) + entry
        new_block = m.group(1) + inner + m.group(3)
        return styles_xml[: m.start()] + set_attr(new_block, "count", str(count + 1)) + styles_xml[m.end() :], cell_xf_idx
    block = f'<cellStyles count="1">{entry}</cellStyles>'
    return insert_before_element(styles_xml, ["<dxfs", "<tableStyles", "</styleSheet>"], block), cell_xf_idx


def apply_named_style(styles_xml: str, name: str, st: Style) -> tuple[str, int]:
    xf_count_before = len(extract_block_xfs(styles_xml, "cellXfs"))
    new_styles, cell_xf_idx = apply_style_to_styles_xml(styles_xml, st)
    m = re.search(r"(?s)(<cellStyleXfs\b[^>]*>)(.*?)(</cellStyleXfs>)", new_styles)
    if m is None:
        xf = build_xf_for_style(st, 0, 0, 0, 0)
        block = f'<cellStyleXfs count="1">{xf}</cellStyleXfs>'
        new_styles = insert_before_element(new_styles, ["<dxfs", "<tableStyles", "</styleSheet>"], block)
        return register_cell_style(new_styles, name, 0, cell_xf_idx)
    inner = m.group(2)
    count = len(_XF_RE.findall(inner))
    style_xf_idx = count
    xf = extract_xf_at(new_styles, cell_xf_idx)
    new_block = m.group(1) + inner + xf + m.group(3)
    new_styles = new_styles[: m.start()] + set_attr(new_block, "count", str(count + 1)) + new_styles[m.end() :]
    if cell_xf_idx >= xf_count_before:
        new_styles = set_cell_xf_xf_id(new_styles, cell_xf_idx, style_xf_idx)
    return register_cell_style(new_styles, name, style_xf_idx, cell_xf_idx)


_CELL_STYLE_RE = re.compile(r'<cellStyle\b[^>]*\bname="([^"]*)"[^>]*\bxfId="(\d+)"')


def list_named_styles(styles_xml: str) -> list[NamedStyleRef]:
    return [NamedStyleRef(m.group(1), int(m.group(2))) for m in _CELL_STYLE_RE.finditer(styles_xml)]


def cell_xf_index_for_named_style(styles_xml: str, xf_id: int) -> Optional[int]:
    """Map cellStyleXfs index -> cellXfs index via explicit xfId link, content match, then position."""
    cell_xfs = extract_block_xfs(styles_xml, "cellXfs")
    for i, xf in enumerate(cell_xfs):
        v = attr_of(xf, "xfId")
        if v.isdigit() and int(v) == xf_id:
            return i
    style_xfs = extract_block_xfs(styles_xml, "cellStyleXfs")
    if 0 <= xf_id < len(style_xfs):
        want = normalize_ws(style_xfs[xf_id])
        for i, xf in enumerate(cell_xfs):
            if normalize_ws(xf) == want:
                return i
    return xf_id if 0 <= xf_id < len(cell_xfs) else None


def lookup_named_style_xf(styles_xml: str, name: str) -> int:
    for m in _CELL_STYLE_RE.finditer(styles_xml):
        if m.group(1) == name:
            xf_id = int(m.group(2))
            idx = cell_xf_index_for_named_style(styles_xml, xf_id)
            if idx is not None:
                return idx
            return xf_id
    raise SheetCoreError(f"找不到命名样式 {name!r}（可用 get_named_styles 列出已有的）")


def get_cell_style(styles_xml: str, s_idx: int) -> Style:
    xfs = extract_block_xfs(styles_xml, "cellXfs")
    if s_idx < 0 or s_idx >= len(xfs):
        return Style()
    xf = xfs[s_idx]
    num_fmt_id = int(attr_of(xf, "numFmtId") or "0")
    font_id = int(attr_of(xf, "fontId") or "0")
    fill_id = int(attr_of(xf, "fillId") or "0")
    border_id = int(attr_of(xf, "borderId") or "0")
    st = Style(num_fmt_id=num_fmt_id)

    num_fmts = extract_items(extract_block(styles_xml, "numFmts"), "numFmt")
    for nf in num_fmts:
        if attr_of(nf, "numFmtId") == str(num_fmt_id):
            st.num_fmt = attr_of(nf, "formatCode")
            break

    fonts = extract_items(extract_block(styles_xml, "fonts"), "font")
    if 0 <= font_id < len(fonts):
        fxml = fonts[font_id]
        st.font = FontStyle(
            bold="<b" in fxml or "<b/" in fxml,
            italic="<i" in fxml or "<i/" in fxml,
            strike="<strike" in fxml,
            underline=(re.search(r'<u\b[^>]*val="([^"]*)"', fxml).group(1)
                       if re.search(r'<u\b[^>]*val="([^"]*)"', fxml) else ("single" if "<u" in fxml else "")),
            size=float(re.search(r'<sz\b[^>]*val="([^"]*)"', fxml).group(1))
            if re.search(r'<sz\b[^>]*val="([^"]*)"', fxml) else 0,
            name=(re.search(r'<name\b[^>]*val="([^"]*)"', fxml).group(1)
                  if re.search(r'<name\b[^>]*val="([^"]*)"', fxml) else ""),
            color=(re.search(r'<color\b[^>]*rgb="([^"]*)"', fxml).group(1)
                   if re.search(r'<color\b[^>]*rgb="([^"]*)"', fxml) else ""),
        )
        if st.font.is_empty():
            st.font = None

    fills = extract_items(extract_block(styles_xml, "fills"), "fill")
    if 0 <= fill_id < len(fills):
        fxml = fills[fill_id]
        m = re.search(r'<fgColor\b[^>]*rgb="([^"]*)"', fxml)
        if m:
            st.fill = FillStyle(m.group(1),
                                attr_of(fxml, "patternType") if "<patternFill" in fxml else "solid")

    borders = extract_items(extract_block(styles_xml, "borders"), "border")
    if 0 <= border_id < len(borders):
        bxml = borders[border_id]
        sides = {}
        for side in ("left", "right", "top", "bottom", "diagonal"):
            m = re.search(r"<" + side + r"\b([^>]*?)(?:/>|>(.*?)</" + side + r">)", bxml, re.S)
            if m:
                style = attr_of("<x " + m.group(1) + "/>", "style")
                cm = re.search(r'<color\b[^>]*rgb="([^"]*)"', m.group(2) or "")
                if style:
                    sides[side] = BorderSide(style, cm.group(1) if cm else "")
        if sides:
            bs = BorderStyle()
            for side, val in sides.items():
                setattr(bs, side, val)
            st.border = bs

    am = re.search(r"<alignment\b([^>]*)/?>", xf)
    if am:
        al = AlignmentStyle(
            horizontal=attr_of("<x " + am.group(1) + "/>", "horizontal"),
            vertical=attr_of("<x " + am.group(1) + "/>", "vertical"),
            wrap_text=attr_of("<x " + am.group(1) + "/>", "wrapText") in ("1", "true"),
        )
        if al.horizontal or al.vertical or al.wrap_text:
            st.alignment = al
    return st


def set_outline_summary(ws_xml: str, below: bool) -> str:
    """Set <sheetPr><outlinePr summaryBelow="..."/> in place (no duplicate sheetPr)."""
    v = "1" if below else "0"
    attr = f' summaryBelow="{v}"'
    m = re.search(r"<outlinePr\b[^>]*?/?>", ws_xml)
    if m:
        tag = m.group(0)
        if ' summaryBelow="' in tag:
            new_tag = re.sub(r' summaryBelow="[^"]*"', attr, tag)
        elif tag.endswith("/>"):
            new_tag = tag[:-2] + attr + "/>"
        else:
            new_tag = tag[:-1] + attr + ">"
        return ws_xml[: m.start()] + new_tag + ws_xml[m.end() :]
    tag = f"<outlinePr{attr}/>"
    if "<sheetPr" in ws_xml:
        m2 = re.search(r"<sheetPr\b[^>]*?/>", ws_xml)
        if m2:
            new_tag = m2.group(0)[:-2] + ">" + tag + "</sheetPr>"
            return ws_xml[: m2.start()] + new_tag + ws_xml[m2.end() :]
        m3 = re.search(r"<sheetPr\b[^>]*?>", ws_xml)
        if m3:
            return ws_xml[: m3.end()] + tag + ws_xml[m3.end() :]
    i = ws_xml.find("<worksheet")
    if i != -1:
        j = ws_xml.find(">", i)
        if j != -1:
            at = j + 1
            return ws_xml[:at] + "<sheetPr>" + tag + "</sheetPr>" + ws_xml[at:]
    return ws_xml


def set_cell_style_attr_in_ws(ws_xml: str, ref: str, style_idx: int) -> str:
    from ._cell import insert_cell_into_row
    from ._coords import parse_cell_ref

    pat = re.compile(
        r'(?s)<c\b[^>]*\br="' + re.escape(ref) + r'"[^>]*?(?:/>|>(?:(?!<c\b).)*?</c>)'
    )
    m = pat.search(ws_xml)
    if m:
        old = m.group(0)
        gt = old.find(">")
        open_tag = old[: gt + 1]
        close = old[gt + 1 :]
        if ' s="' in open_tag:
            open_tag = re.sub(r'\s+s="[^"]*"', f' s="{style_idx}"', open_tag, count=1)
        elif open_tag.endswith("/>"):
            open_tag = open_tag[:-2] + f' s="{style_idx}"/>'
        else:
            open_tag = open_tag[:-1] + f' s="{style_idx}">'
        return ws_xml[: m.start()] + open_tag + close + ws_xml[m.end() :]
    row0, _ = parse_cell_ref(ref)
    return insert_cell_into_row(ws_xml, row0 + 1, f'<c r="{ref}" s="{style_idx}"/>')
