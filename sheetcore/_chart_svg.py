"""静态图表可视化：把 chart 部件渲染成零依赖 SVG。

xlsx 内核负责**编辑**图表 OOXML，渲染是显示层；本模块提供静态预览，
不引入图表引擎、不调用 Excel/LibreOffice。数据源取工作表缓存值（复用
_calc 的部件与引用解析），公式单元格不触发重算，因此渲染绝不改动文件。
"""

from __future__ import annotations

import math
import re
from dataclasses import dataclass, field
from typing import Optional

from ._book import Book
from ._calc import RecalcReport, _Context, _Parser, _Range, _Ref, _lex, as_num
from ._xml import safe_text

_SER = re.compile(r"<c:ser>(.*?)</c:ser>", re.S)
_REF = re.compile(r"<c:(?:val|cat|xVal|yVal|bubbleSize)>\s*<c:(?:numRef|strRef)>\s*<c:f>(.*?)</c:f>", re.S)
_NAME = re.compile(r"<c:tx><c:v>(.*?)</c:v>", re.S)
_TYPE = re.compile(r"<c:(barChart|lineChart|pieChart|areaChart|doughnutChart|radarChart|scatterChart|bubbleChart|bar3DChart|line3DChart|pie3DChart)>")
_TITLE = re.compile(r"<a:t>(.*?)</a:t>", re.S)

COLORS = ["#4472C4", "#ED7D31", "#A5A5A5", "#FFC000", "#5B9BD5", "#70AD47"]


@dataclass
class Series:
    name: str = ""
    xs: list[float] = field(default_factory=list)
    ys: list[float] = field(default_factory=list)
    labels: list[str] = field(default_factory=list)
    sizes: list[float] = field(default_factory=list)


def chart_parts(path: str) -> list[str]:
    b = Book.open(path)
    return sorted(k for k in b.files
                  if k.startswith("xl/charts/chart") and k.endswith(".xml"))


def export_chart_svg(path: str, index: int = 1, width: int = 640,
                     height: int = 400, colors: Optional[list[str]] = None) -> str:
    """渲染第 index（1 基）个图表为 SVG 字符串。"""
    b = Book.open(path)
    parts = sorted(k for k in b.files
                   if k.startswith("xl/charts/chart") and k.endswith(".xml"))
    if not parts:
        raise ValueError("工作簿中没有图表")
    if not 1 <= index <= len(parts):
        raise ValueError(f"图表序号 {index} 超出范围 (1-{len(parts)})")
    chart = b.files[parts[index - 1]].decode("utf-8")
    typ = (_TYPE.search(chart).group(1) if _TYPE.search(chart) else "barChart")
    t = _TITLE.search(chart)
    title = _unescape(t.group(1)) if t else ""
    ctx = _Context(b.files, RecalcReport())
    is_xy = typ in ("scatterChart", "bubbleChart")
    series: list[Series] = []
    for body in _SER.findall(chart):
        s = Series()
        n = _NAME.search(body)
        if n:
            s.name = _unescape(n.group(1))
        for i, r in enumerate(_REF.findall(body)):
            nums, texts = _resolve(ctx, _unescape(r))
            if i == 0:  # 分类图是 <c:cat>（文本标签），散点/气泡图是 <c:xVal>
                if is_xy:
                    s.xs = nums
                else:
                    s.labels, s.xs = texts, nums
            elif i == 1:
                s.ys = nums
            elif i == 2:
                s.sizes = nums
        series.append(s)
    if not series:
        raise ValueError("图表没有可渲染的数据系列")
    return _render(typ, title, series, width, height, colors or COLORS)


def as_number_safe(v) -> float:
    n, e = as_num(v)
    return 0.0 if e else n


def _unescape(s: str) -> str:
    return (s.replace("&lt;", "<").replace("&gt;", ">")
             .replace("&quot;", '"').replace("&apos;", "'").replace("&amp;", "&"))


def _col_num(col: str) -> int:
    n = 0
    for ch in col:
        n = n * 26 + ord(ch) - 64
    return n


def _col_letters(n: int) -> str:
    out = ""
    while n > 0:
        n -= 1
        out = chr(65 + n % 26) + out
        n //= 26
    return out


def _resolve(ctx: _Context, ref: str) -> tuple[list[float], list[str]]:
    try:
        e = _Parser(_lex(ref)).parse()
    except ValueError:
        return [], []
    if isinstance(e, _Ref):
        e = _Range(e, e)
    if not isinstance(e, _Range):
        return [], []
    sheet = e.a.sheet or next(iter(ctx.parts.values()), "")
    part = ctx.part_of(sheet)
    if not part:
        return [], []
    c1, c2 = sorted((_col_num(e.a.col), _col_num(e.b.col)))
    r1, r2 = sorted((e.a.row, e.b.row))
    nums: list[float] = []
    texts: list[str] = []
    for row in range(r1, r2 + 1):
        for col in range(c1, c2 + 1):
            if len(nums) >= 10000:
                return nums, texts
            v = ctx.literal(ctx.cells[part].get(_col_letters(col) + str(row)))
            nums.append(as_number_safe(v))
            texts.append(str(v.text) if v.kind == "s" else f"{v.num:g}" if v.kind == "n" else "")
    return nums, texts


def _render(typ: str, title: str, ss: list[Series], w: int, h: int, colors: list[str]) -> str:
    out = [f'<svg xmlns="http://www.w3.org/2000/svg" width="{w}" height="{h}" viewBox="0 0 {w} {h}">',
           '<rect width="100%" height="100%" fill="#ffffff"/>']
    top = 20
    if title:
        out.append(f'<text x="{w // 2}" y="30" font-size="16" font-family="sans-serif" '
                   f'text-anchor="middle" fill="#333">{safe_text(title)}</text>')
        top = 45
    left, right, bottom = 60, w - 20, h - 45
    pw, ph = max(right - left, 100), max(bottom - top, 100)
    out.append(f'<line x1="{left}" y1="{bottom}" x2="{right}" y2="{bottom}" stroke="#999"/>')
    out.append(f'<line x1="{left}" y1="{top}" x2="{left}" y2="{bottom}" stroke="#999"/>')
    maxv = max([v for s in ss for v in s.ys + s.xs] + [0]) * 1.1 or 1.0
    yof = lambda v: bottom - v / maxv * ph

    if typ in ("pieChart", "pie3DChart", "doughnutChart"):
        _pie(out, ss[0], left, top, pw, ph, colors)
    elif typ in ("scatterChart", "bubbleChart"):
        _scatter(out, ss, typ, left, top, bottom, pw, ph, maxv, yof, colors)
    elif typ == "radarChart":
        _radar(out, ss, left, top, pw, ph, maxv, colors)
    else:
        _cartesian(out, ss, typ, left, right, bottom, pw, ph, maxv, yof, colors)

    lx, ly = left + 5, top + 12
    for i, s in enumerate(ss):
        c = colors[i % len(colors)]
        out.append(f'<rect x="{lx}" y="{ly - 9}" width="10" height="10" fill="{c}"/>')
        out.append(f'<text x="{lx + 14}" y="{ly}" font-size="11" font-family="sans-serif" '
                   f'fill="#333">{safe_text(s.name)}</text>')
        ly += 15
    out.append("</svg>")
    return "".join(out)


def _cartesian(out, ss, typ, left, right, bottom, pw, ph, maxv, yof, colors):
    n = max((len(s.ys) for s in ss), default=0)
    if not n:
        return
    gw = pw / n
    bw = gw / (len(ss) + 1)
    for i, s in enumerate(ss):
        c = colors[i % len(colors)]
        if typ in ("lineChart", "areaChart", "line3DChart"):
            pts = [f"{left + (j + .5) * gw:.1f},{yof(v):.1f}" for j, v in enumerate(s.ys)]
            if typ == "areaChart":
                out.append(f'<polygon points="{left + gw / 2:.1f},{bottom} {" ".join(pts)} '
                           f'{left + (len(s.ys) - .5) * gw:.1f},{bottom}" fill="{c}" opacity="0.35"/>')
            out.append(f'<polyline points="{" ".join(pts)}" fill="none" stroke="{c}" stroke-width="2"/>')
            continue
        for j, v in enumerate(s.ys):
            x = left + j * gw + i * bw + bw * .1
            y, hh = yof(v), bottom - yof(v)
            if hh < 0:
                y, hh = bottom, -hh
            out.append(f'<rect x="{x:.1f}" y="{y:.1f}" width="{bw * .8:.1f}" '
                       f'height="{hh:.1f}" fill="{c}"/>')
    if ss:
        for j in range(min(n, len(ss[0].labels))):
            label = ss[0].labels[j][:8]
            out.append(f'<text x="{left + (j + .5) * gw:.1f}" y="{bottom + 15}" font-size="10" '
                       f'font-family="sans-serif" text-anchor="middle" fill="#666">{safe_text(label)}</text>')
    for k in range(5):
        v = maxv * k / 4
        y = yof(v)
        out.append(f'<line x1="{left}" y1="{y:.1f}" x2="{right}" y2="{y:.1f}" stroke="#eee"/>')
        out.append(f'<text x="{left - 5}" y="{y + 3:.1f}" font-size="10" font-family="sans-serif" '
                   f'text-anchor="end" fill="#666">{v:.0f}</text>')


def _pie(out, s, left, top, pw, ph, colors):
    total = sum(abs(v) for v in s.ys)
    if not total:
        return
    cx, cy = left + pw / 2, top + ph / 2
    r = min(pw, ph) * .38
    start = -math.pi / 2
    for i, v in enumerate(s.ys):
        sweep = abs(v) / total * 2 * math.pi
        end = start + sweep
        x1, y1 = cx + r * math.cos(start), cy + r * math.sin(start)
        x2, y2 = cx + r * math.cos(end), cy + r * math.sin(end)
        large = 1 if sweep > math.pi else 0
        c = colors[i % len(colors)]
        if sweep >= 2 * math.pi - 1e-9:
            out.append(f'<circle cx="{cx:.1f}" cy="{cy:.1f}" r="{r:.1f}" fill="{c}"/>')
        else:
            out.append(f'<path d="M {cx:.1f} {cy:.1f} L {x1:.1f} {y1:.1f} '
                       f'A {r:.1f} {r:.1f} 0 {large} 1 {x2:.1f} {y2:.1f} Z" fill="{c}"/>')
        start = end


def _scatter(out, ss, typ, left, top, bottom, pw, ph, maxv, yof, colors):
    maxx = max([v for s in ss for v in s.xs] + [1.0]) or 1.0
    xof = lambda v: left + v / maxx * pw
    for i, s in enumerate(ss):
        c = colors[i % len(colors)]
        for j, y in enumerate(s.ys):
            x = s.xs[j] if j < len(s.xs) else 0
            r = 4.0
            if typ == "bubbleChart" and j < len(s.sizes):
                r = max(2, math.sqrt(abs(s.sizes[j])) * 3)
            out.append(f'<circle cx="{xof(x):.1f}" cy="{yof(y):.1f}" r="{r:.1f}" '
                       f'fill="{c}" opacity="0.8"/>')


def _radar(out, ss, left, top, pw, ph, maxv, colors):
    cx, cy = left + pw / 2, top + ph / 2
    r = min(pw, ph) * .4
    for i, s in enumerate(ss):
        n = len(s.ys)
        if not n:
            continue
        pts = []
        for j, v in enumerate(s.ys):
            a = -math.pi / 2 + j / n * 2 * math.pi
            rr = r * v / maxv
            pts.append(f"{cx + rr * math.cos(a):.1f},{cy + rr * math.sin(a):.1f}")
        out.append(f'<polygon points="{" ".join(pts)}" fill="none" '
                   f'stroke="{colors[i % len(colors)]}" stroke-width="2"/>')
