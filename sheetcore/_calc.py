"""轻量公式重算引擎：读取 <f> 公式文本并写回 <v> 缓存值。

与 Go 版 ``calc_*.go`` 对称。定位说明：这是**确定性函数子集**求值器，
不是 Excel 全语义引擎；易失函数、外部链接、动态数组、迭代计算不在范围内。
遇到不支持的函数 / 命名区域 / 循环引用时保留原有缓存值不覆盖，并计入报告，
因此 recalculate 永不破坏保真性，且为显式调用、不自动触发。
"""

from __future__ import annotations

import math
import re
from dataclasses import dataclass, field
from typing import Any, Optional

from ._book import Book
from ._pkg import part_rls, rel_map, resolve_part, set_text, sheet_infos, text_of
from ._xml import safe_text

# ---------- AST ----------


@dataclass(frozen=True)
class _Num:
    v: float


@dataclass(frozen=True)
class _Str:
    v: str


@dataclass(frozen=True)
class _Bool:
    v: bool


@dataclass(frozen=True)
class _Err:
    v: str


@dataclass(frozen=True)
class _Ref:
    sheet: str
    col: str
    row: int


@dataclass(frozen=True)
class _Range:
    a: _Ref
    b: _Ref


@dataclass(frozen=True)
class _Unary:
    op: str
    x: Any


@dataclass(frozen=True)
class _Binary:
    op: str
    a: Any
    b: Any


@dataclass(frozen=True)
class _Func:
    name: str
    args: list[Any]


# ---------- 词法 / 语法 ----------

_TOKEN = re.compile(
    r"""(?P<ws>\s+)
      |(?P<str>"(?:[^"]|"")*")
      |(?P<quoted>'(?:[^']|'')*'(?:![A-Za-z0-9_$.]*)?)
      |(?P<num>\d+(?:\.\d+)?(?:[eE][+-]?\d+)?)
      |(?P<ident>[^\s+\-*/^&=<>(),:;%!]+!?[A-Za-z0-9_$.]*|[A-Za-z0-9_$.\u0080-\uffff]+)
      |(?P<op><=|>=|<>|[+\-*/^&=<>])
      |(?P<punct>[(),:;%])
    """,
    re.X,
)

_PREC = {"=": 1, "<>": 1, "<": 1, ">": 1, "<=": 1, ">=": 1,
         "&": 2, "+": 3, "-": 3, "*": 4, "/": 4, "^": 5}


def _lex(src: str) -> list[tuple[str, str]]:
    out: list[tuple[str, str]] = []
    i = 0
    while i < len(src):
        m = _TOKEN.match(src, i)
        if not m:
            raise ValueError(f"无法识别的字符 {src[i]!r}")
        i = m.end()
        kind = m.lastgroup
        text = m.group()
        if kind == "ws":
            continue
        if kind == "str":
            out.append(("s", text[1:-1].replace('""', '"')))
        elif kind == "quoted":
            name = text[1:text.rfind("'")].replace("''", "'")
            out.append(("id", name + text[text.rfind("'") + 1:]))
        elif kind == "num":
            out.append(("n", text))
        elif kind == "ident":
            out.append(("id", text))
        elif kind == "op":
            out.append(("op", text))
        elif kind == "punct":
            out.append(({"(": "(", ")": ")", ",": ",", ";": ",", ":": ":", "%": "%"}[text], text))
    out.append(("eof", ""))
    return out


class _Parser:
    def __init__(self, toks: list[tuple[str, str]]):
        self.t = toks
        self.i = 0

    def peek(self) -> tuple[str, str]:
        return self.t[self.i]

    def next(self) -> tuple[str, str]:
        x = self.t[self.i]
        if self.i < len(self.t) - 1:
            self.i += 1
        return x

    def parse(self, min_prec: int = 1) -> Any:
        left = self.unary()
        while True:
            k, v = self.peek()
            if k == ":":
                self.next()
                right = self.unary()
                if not isinstance(left, _Ref) or not isinstance(right, _Ref):
                    raise ValueError("范围运算符两侧必须是单元格引用")
                left = _Range(left, right)
                continue
            if k == "%":
                self.next()
                left = _Unary("%", left)
                continue
            if k != "op" or _PREC.get(v, 0) < min_prec:
                break
            prec = _PREC[v]
            self.next()
            right = self.parse(prec if v == "^" else prec + 1)
            left = _Binary(v, left, right)
        return left

    def unary(self) -> Any:
        k, v = self.peek()
        if k == "op" and v in ("+", "-"):
            self.next()
            return _Unary(v, self.unary())
        return self.primary()

    def primary(self) -> Any:
        k, v = self.next()
        if k == "n":
            return _Num(float(v))
        if k == "s":
            return _Str(v)
        if k == "(":
            e = self.parse()
            if self.next()[0] != ")":
                raise ValueError("缺少右括号")
            return e
        if k == "id":
            upper = v.upper()
            if self.peek()[0] == "(":
                self.next()
                args: list[Any] = []
                if self.peek()[0] != ")":
                    while True:
                        args.append(self.parse())
                        if self.peek()[0] != ",":
                            break
                        self.next()
                if self.next()[0] != ")":
                    raise ValueError("缺少右括号")
                return _Func(upper, args)
            if upper == "TRUE":
                return _Bool(True)
            if upper == "FALSE":
                return _Bool(False)
            sheet, body = "", v
            if "!" in v:
                pos = v.rfind("!")
                sheet, body = v[:pos].strip("'"), v[pos + 1:]
            if body.startswith("#"):
                return _Err(body.upper())
            ref = _parse_ref(body.upper())
            if ref is None:
                return _Err("#NAME?")
            col, row, _, _ = ref
            return _Ref(sheet, col, row)
        raise ValueError(f"意外的记号 {v!r}")


def _parse_ref(s: str) -> Optional[tuple[str, int, bool, bool]]:
    s = s.replace("$", "")
    m = re.fullmatch(r"([A-Z]{1,3})([1-9][0-9]*)", s)
    if not m:
        return None
    row = int(m.group(2))
    if not 1 <= row <= 1048576:
        return None
    return m.group(1), row, False, False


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


# ---------- 值 ----------


@dataclass
class V:
    kind: str                      # n/s/b/e/r/z/x
    num: float = 0.0
    text: str = ""
    items: list["V"] = field(default_factory=list)


def N(x: float) -> V: return V("n", num=x)
def S(x: str) -> V: return V("s", text=x)
def B(x: bool) -> V: return V("b", num=1.0 if x else 0.0, text="TRUE" if x else "FALSE")
def E(x: str) -> V: return V("e", text=x)
def Z() -> V: return V("z")
def R(x: list[V]) -> V: return V("r", items=x)
def X() -> V: return V("x")


def as_num(v: V) -> tuple[float, Optional[V]]:
    if v.kind in ("n", "b"):
        return v.num, None
    if v.kind == "z":
        return 0.0, None
    if v.kind == "e":
        return 0.0, v
    if v.kind == "s":
        try:
            return float(v.text.strip()), None
        except ValueError:
            return 0.0, E("#VALUE!")
    return 0.0, E("#VALUE!")


def as_text(v: V) -> str:
    if v.kind == "n":
        return f"{v.num:g}"
    if v.kind in ("s", "e"):
        return v.text
    if v.kind == "b":
        return "TRUE" if v.num else "FALSE"
    return ""


def as_bool(v: V) -> tuple[bool, Optional[V]]:
    if v.kind in ("n", "b"):
        return v.num != 0, None
    if v.kind == "z":
        return False, None
    if v.kind == "e":
        return False, v
    if v.kind == "s":
        if v.text.upper() == "TRUE":
            return True, None
        if v.text.upper() == "FALSE":
            return False, None
        return False, E("#VALUE!")
    return False, E("#VALUE!")


def flatten(v: V) -> list[V]:
    return v.items if v.kind == "r" else [v]


def compare(a: V, b: V, op: str) -> bool:
    rank = {"z": 0, "n": 1, "s": 2, "e": 2, "b": 3}
    ra, rb = rank.get(a.kind, 1), rank.get(b.kind, 1)
    cmp = 0
    if ra == rb:
        if a.kind == "n":
            cmp = (a.num > b.num) - (a.num < b.num)
        elif a.kind == "s":
            x, y = a.text.upper(), b.text.upper()
            cmp = (x > y) - (x < y)
        elif a.kind == "b":
            cmp = (a.num > b.num) - (a.num < b.num)
    else:
        cmp = -1 if ra < rb else 1
    return {"=": cmp == 0, "<>": cmp != 0, "<": cmp < 0,
            ">": cmp > 0, "<=": cmp <= 0, ">=": cmp >= 0}[op]


# ---------- 单元格与上下文 ----------

_CELL_TAG = re.compile(r"<c\b[^>]*(?:/>|>.*?</c>)", re.S)
_REF_ATTR = re.compile(r'\br="([A-Za-z$]*[0-9]+)"')
_T_ATTR = re.compile(r'\bt="([^"]*)"')
_F = re.compile(r"<f\b[^>]*(?:/>|>(.*?)</f>)", re.S)
_V = re.compile(r"<v>(.*?)</v>|<v\s*/>", re.S)
_IS = re.compile(r"<is>.*?<t[^>]*>(.*?)</t>.*?</is>", re.S)


def _unescape(s: str) -> str:
    return (s.replace("&lt;", "<").replace("&gt;", ">")
             .replace("&quot;", '"').replace("&apos;", "'").replace("&amp;", "&"))


@dataclass
class _Cell:
    xml: str
    ref: str
    t: str = ""
    formula: str = ""
    has_f: bool = False
    value: str = ""
    has_v: bool = False
    inline: str = ""


def _parse_cells(ws: str) -> dict[str, _Cell]:
    out: dict[str, _Cell] = {}
    for tag in _CELL_TAG.findall(ws):
        r = _REF_ATTR.search(tag)
        if not r:
            continue
        c = _Cell(xml=tag, ref=r.group(1).replace("$", "").upper())
        t = _T_ATTR.search(tag)
        if t:
            c.t = t.group(1)
        f = _F.search(tag)
        if f:
            c.has_f = True
            c.formula = _unescape(f.group(1) or "")
        v = _V.search(tag)
        if v:
            c.has_v = True
            c.value = _unescape(v.group(1) or "")
        it = _IS.search(tag)
        if it:
            c.inline = _unescape(it.group(1))
        out[c.ref] = c
    return out


@dataclass
class RecalcReport:
    cells: int = 0
    formulas: int = 0
    rewritten: int = 0
    skipped: int = 0
    unsupported: dict[str, int] = field(default_factory=dict)
    circular: list[str] = field(default_factory=list)
    errors: dict[str, str] = field(default_factory=dict)

    def __str__(self) -> str:
        return (f"公式 {self.formulas}，写回 {self.rewritten}，保留 {self.skipped}，"
                f"不支持函数 {len(self.unsupported)} 种，循环引用 {len(self.circular)}")


NS_WORKSHEET = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"

# 函数表延迟加载：_calc_funcs 依赖本模块的名字，避免顶层循环导入。
_FUNCTIONS: Any = None


def _functions() -> Any:
    global _FUNCTIONS
    if _FUNCTIONS is None:
        from ._calc_funcs import FUNCTIONS
        _FUNCTIONS = FUNCTIONS
    return _FUNCTIONS


class _Context:
    def __init__(self, files: dict[str, bytes], report: RecalcReport):
        self.files = files
        self.rep = report
        self.sheets: dict[str, str] = {}
        self.parts: dict[str, str] = {}
        self.cells: dict[str, dict[str, _Cell]] = {}
        self.cache: dict[str, V] = {}
        self.visiting: set[str] = set()
        self.results: dict[str, dict[str, V]] = {}
        self.func_name = ""
        wb_xml = text_of(files, "xl/workbook.xml")
        rels = rel_map(text_of(files, "xl/_rels/workbook.xml.rels"))
        for info in sheet_infos(wb_xml):
            rel = rels.get(info["rid"])
            if not rel or rel["type"] != NS_WORKSHEET:
                continue
            part = resolve_part("xl", rel["target"])
            if part not in files:
                continue
            self.sheets[info["name"].lower()] = part
            self.parts[part] = info["name"]
            self.cells[part] = _parse_cells(text_of(files, part))
            report.cells += len(self.cells[part])
        self.sst = _shared_strings(files)

    def part_of(self, sheet: str) -> Optional[str]:
        return self.sheets.get(sheet.strip("'").lower())

    def literal(self, c: Optional[_Cell]) -> V:
        if c is None:
            return Z()
        raw = c.inline or (c.value if c.has_v else "")
        if not raw and not c.inline:
            return Z()
        if c.t == "s":
            try:
                return S(self.sst[int(raw)])
            except (ValueError, IndexError):
                return E("#REF!")
        if c.t in ("str", "inlineStr"):
            return S(raw)
        if c.t == "b":
            return B(raw in ("1", "true", "TRUE"))
        if c.t == "e":
            return E(raw)
        try:
            return N(float(raw))
        except ValueError:
            return S(raw) if raw else Z()

    def value_at(self, sheet: str, ref: str) -> V:
        part = self.part_of(sheet)
        if not part:
            return E("#REF!")
        ref = ref.upper()
        key = part + "!" + ref
        if key in self.cache:
            return self.cache[key]
        if key in self.visiting:
            self.rep.circular.append(self.parts[part] + "!" + ref)
            return X()
        c = self.cells[part].get(ref)
        if c is None or not c.has_f:
            v = self.literal(c)
            self.cache[key] = v
            return v
        self.visiting.add(key)
        try:
            expr = _Parser(_lex(c.formula)).parse()
            v = self.eval(expr, part)
        except ValueError as ex:
            v = X()
            self.rep.errors[self.parts[part] + "!" + ref] = str(ex)
        finally:
            self.visiting.discard(key)
        if v.kind == "x":
            self.rep.skipped += 1
            return v
        self.cache[key] = v
        self.results.setdefault(part, {})[ref] = v
        return v

    def expand(self, r: _Range, part: str) -> list[V]:
        sheet = r.a.sheet or self.parts[part]
        c1, c2 = sorted((_col_num(r.a.col), _col_num(r.b.col)))
        r1, r2 = sorted((r.a.row, r.b.row))
        out: list[V] = []
        for row in range(r1, r2 + 1):
            for col in range(c1, c2 + 1):
                if len(out) >= 100000:
                    return out
                out.append(self.value_at(sheet, _col_letters(col) + str(row)))
        return out

    def eval(self, e: Any, part: str) -> V:
        if isinstance(e, _Num):
            return N(e.v)
        if isinstance(e, _Str):
            return S(e.v)
        if isinstance(e, _Bool):
            return B(e.v)
        if isinstance(e, _Err):
            return E(e.v)
        if isinstance(e, _Ref):
            return self.value_at(e.sheet or self.parts[part], e.col + str(e.row))
        if isinstance(e, _Range):
            return R(self.expand(e, part))
        if isinstance(e, _Unary):
            v = self.eval(e.x, part)
            if v.kind in ("x", "e"):
                return v
            n, err = as_num(v)
            if err:
                return err
            return N({"-": -n, "+": n, "%": n / 100}[e.op])
        if isinstance(e, _Binary):
            a = self.eval(e.a, part)
            if a.kind in ("x", "e"):
                return a
            b = self.eval(e.b, part)
            if b.kind in ("x", "e"):
                return b
            if e.op == "&":
                return S(as_text(a) + as_text(b))
            if e.op in ("=", "<>", "<", ">", "<=", ">="):
                return B(compare(a, b, e.op))
            x, e1 = as_num(a)
            y, e2 = as_num(b)
            if e1:
                return e1
            if e2:
                return e2
            if e.op == "/" and y == 0:
                return E("#DIV/0!")
            try:
                return N({"+": x + y, "-": x - y, "*": x * y,
                          "/": x / y, "^": math.pow(x, y)}[e.op])
            except (OverflowError, ValueError, ZeroDivisionError):
                return E("#NUM!")
        if isinstance(e, _Func):
            return self.call(e.name, e.args, part)
        return X()

    def call(self, name: str, args: list[Any], part: str) -> V:
        fn = _functions().get(name)
        if fn is None:
            self.rep.unsupported[name] = self.rep.unsupported.get(name, 0) + 1
            return X()
        prev, self.func_name = self.func_name, name
        try:
            return fn(self, args, part)
        finally:
            self.func_name = prev


def _shared_strings(files: dict[str, bytes]) -> list[str]:
    data = files.get("xl/sharedStrings.xml")
    if not data:
        return []
    xml = data.decode("utf-8")
    out = []
    for si in re.findall(r"<si>(.*?)</si>", xml, re.S):
        out.append("".join(_unescape(t) for t in re.findall(r"<t[^>]*>(.*?)</t>", si, re.S)))
    return out


# ---------- 写回 ----------


def _rewrite(tag: str, v: V) -> str:
    i = tag.find(">")
    if i < 0:
        return tag
    opening = tag[:i]
    inner = tag[i + 1:tag.rfind("</c>")] if "</c>" in tag else ""
    f = _F.search(inner)
    f_tag = f.group(0) if f else ""
    if v.kind == "n":
        if math.isnan(v.num) or math.isinf(v.num):
            return tag  # 非有限数值不写回，保留原缓存
        val, t = f"{v.num:g}", ""
    elif v.kind == "s":
        val, t = safe_text(v.text), "str"
    elif v.kind == "b":
        val, t = ("1" if v.num else "0"), "b"
    elif v.kind == "e":
        val, t = safe_text(v.text), "e"
    else:
        return tag
    opening = _T_ATTR.sub("", opening).rstrip().rstrip("/").rstrip()
    if t:
        opening += f' t="{t}"'
    return opening + ">" + f_tag + "<v>" + val + "</v></c>"


def _recalculate_map(files: dict[str, bytes], only: Optional[str] = None) -> RecalcReport:
    rep = RecalcReport()
    c = _Context(files, rep)
    targets = list(c.cells)
    if only is not None:
        from ._pkg import resolve_sheet
        targets = [resolve_sheet(files, only)[0]]
    for part in targets:
        sheet = c.parts[part]
        for ref, cell in c.cells[part].items():
            if cell.has_f:
                rep.formulas += 1
                c.value_at(sheet, ref)
    for part, results in c.results.items():
        ws = text_of(files, part)
        for ref, v in results.items():
            cell = c.cells[part].get(ref)
            if cell is None:
                continue
            new = _rewrite(cell.xml, v)
            if new != cell.xml:
                ws = ws.replace(cell.xml, new, 1)
                rep.rewritten += 1
        if rep.rewritten:
            set_text(files, part, ws)
    return rep


def recalculate(path: str) -> RecalcReport:
    """对 path 中所有工作表的公式重算并写回缓存值。"""
    b = Book.open(path)
    rep = _recalculate_map(b.files)
    if rep.rewritten:
        b.save()
    return rep


def recalculate_sheet(path: str, sheet_ref: object) -> RecalcReport:
    """只重算指定工作表，其余表完全不动。"""
    b = Book.open(path)
    rep = _recalculate_map(b.files, only=sheet_ref)
    if rep.rewritten:
        b.save()
    return rep


def book_recalculate(book: Book) -> RecalcReport:
    return _recalculate_map(book.files)


def book_recalculate_sheet(book: Book, sheet_ref: object) -> RecalcReport:
    return _recalculate_map(book.files, only=sheet_ref)


Book.recalculate = book_recalculate
Book.recalculate_sheet = book_recalculate_sheet
