"""确定性函数子集（_calc.py 的函数表）。签名统一为 (上下文, 未求值参数 AST, 当前部件)，
便于 IF / IFERROR / AND 等短路求值，也让「不支持函数」可被显式统计。"""

from __future__ import annotations

import math
import re
from typing import Any, Callable

from ._calc import (V, N, S, B, E, X, R, Z, as_bool, as_num, as_text,
                   compare, flatten, _col_num, _Range, _Ref)

Fn = Callable[[Any, list[Any], str], V]
FUNCTIONS: dict[str, Fn] = {}


def register(names: str, fn: Fn) -> None:
    for n in names.split():
        FUNCTIONS[n] = fn


def arg(c, a, i, p):
    if i >= len(a):
        return Z()
    return c.eval(a[i], p)


def numeric_args(c, a, p) -> tuple[list[float], V | None]:
    out = []
    for i in range(len(a)):
        v = c.eval(a[i], p)
        if v.kind in ("x", "e"):
            return [], v
        for x in flatten(v):
            if x.kind in ("n", "b"):
                out.append(x.num)
            elif x.kind == "e":
                return [], x
    return out, None


def all_args(c, a, p) -> tuple[list[V], V | None]:
    out = []
    for i in range(len(a)):
        v = c.eval(a[i], p)
        if v.kind in ("x", "e"):
            return [], v
        out.extend(flatten(v))
    return out, None


def one_num(c, a, i, p, default=0.0) -> tuple[float, V | None]:
    if i >= len(a):
        return default, None
    v = c.eval(a[i], p)
    if v.kind in ("x", "e"):
        return 0.0, v
    return as_num(v)


def one_text(c, a, i, p, default="") -> tuple[str, V | None]:
    if i >= len(a):
        return default, None
    v = c.eval(a[i], p)
    if v.kind in ("x", "e"):
        return "", v
    return as_text(v), None


def _round(x: float, digits: int) -> float:
    p = 10 ** digits
    # Excel ROUND 为「远离零」；Python round 是银行家舍入
    return math.floor(abs(x) * p + 0.5) * (1 if x >= 0 else -1) / p


# ---------- 聚合 / 数学 ----------

def _sum(c, a, p):
    ns, bad = numeric_args(c, a, p)
    return bad if bad else N(sum(ns))


def _product(c, a, p):
    ns, bad = numeric_args(c, a, p)
    if bad:
        return bad
    v = 1.0
    for n in ns:
        v *= n
    return N(v if ns else 0)


def _average(c, a, p):
    ns, bad = numeric_args(c, a, p)
    if bad:
        return bad
    return N(sum(ns) / len(ns)) if ns else E("#DIV/0!")


def _count(c, a, p):
    ns, bad = numeric_args(c, a, p)
    return bad if bad else N(len(ns))


def _counta(c, a, p):
    vs, bad = all_args(c, a, p)
    return bad if bad else N(sum(1 for v in vs if v.kind != "z"))


def _minmax(c, a, p):
    ns, bad = numeric_args(c, a, p)
    if bad:
        return bad
    return N((max(ns) if c.func_name == "MAX" else min(ns)) if ns else 0)


def _unary_math(c, a, p):
    x, bad = one_num(c, a, 0, p)
    if bad:
        return bad
    name = c.func_name
    if name == "ABS":
        return N(abs(x))
    if name == "SIGN":
        return N((x > 0) - (x < 0))
    if name == "INT":
        return N(math.floor(x))
    if name == "TRUNC":
        return N(math.trunc(x))
    if name == "SQRT":
        return N(math.sqrt(x)) if x >= 0 else E("#NUM!")
    return E("#VALUE!")


def _round_common(c, a, p):
    x, bad = one_num(c, a, 0, p)
    if bad:
        return bad
    d, bad = one_num(c, a, 1, p)
    if bad:
        return bad
    n = int(d)
    name = c.func_name
    if name == "ROUND":
        return N(_round(x, n))
    y = 10 ** n
    sign = 1 if x >= 0 else -1
    if name == "ROUNDUP":
        return N(math.ceil(abs(x) * y) / y * sign)
    return N(math.floor(abs(x) * y) / y * sign)


def _binary_math(c, a, p):
    x, bad = one_num(c, a, 0, p)
    if bad:
        return bad
    y, bad = one_num(c, a, 1, p, 1.0)
    if bad:
        return bad
    name = c.func_name
    if name == "MOD":
        return N(x - y * math.floor(x / y)) if y else E("#DIV/0!")
    if name == "POWER":
        return N(math.pow(x, y))
    if name == "CEILING":
        return N(math.ceil(x / y) * y) if y else N(0)
    if name == "FLOOR":
        return N(math.floor(x / y) * y) if y else N(0)
    return E("#VALUE!")


register("SUM PRODUCT AVERAGE COUNT COUNTA MIN MAX ABS SIGN INT TRUNC SQRT "
         "ROUND ROUNDUP ROUNDDOWN MOD POWER CEILING FLOOR",
         lambda c, a, p: {
             "SUM": _sum, "PRODUCT": _product, "AVERAGE": _average,
             "COUNT": _count, "COUNTA": _counta, "MIN": _minmax, "MAX": _minmax,
             "ABS": _unary_math, "SIGN": _unary_math, "INT": _unary_math,
             "TRUNC": _unary_math, "SQRT": _unary_math,
             "ROUND": _round_common, "ROUNDUP": _round_common, "ROUNDDOWN": _round_common,
             "MOD": _binary_math, "POWER": _binary_math,
             "CEILING": _binary_math, "FLOOR": _binary_math,
         }[c.func_name](c, a, p))
FUNCTIONS["PI"] = lambda c, a, p: N(math.pi)

# ---------- 逻辑 ----------


def _if(c, a, p):
    if len(a) < 2:
        return E("#VALUE!")
    cond = c.eval(a[0], p)
    if cond.kind in ("x", "e"):
        return cond
    b, bad = as_bool(cond)
    if bad:
        return bad
    if b:
        return c.eval(a[1], p)
    return c.eval(a[2], p) if len(a) > 2 else B(False)


def _iferror(c, a, p):
    if len(a) < 2:
        return E("#VALUE!")
    v = c.eval(a[0], p)
    return c.eval(a[1], p) if v.kind == "e" else v


def _ifna(c, a, p):
    if len(a) < 2:
        return E("#VALUE!")
    v = c.eval(a[0], p)
    return c.eval(a[1], p) if v.kind == "e" and v.text == "#N/A" else v


def _logic(c, a, p):
    vs, bad = all_args(c, a, p)
    if bad:
        return bad
    name = c.func_name
    result = name == "AND"
    seen = False
    for v in vs:
        if v.kind in ("z", "s"):
            continue
        b, e = as_bool(v)
        if e:
            return e
        seen = True
        if name == "AND":
            result = result and b
        elif name == "OR":
            result = result or b
        elif name == "XOR":
            result = (not result) if b else result
        elif name == "NOT":
            return B(not b)
    if not seen and name in ("AND", "OR"):
        return E("#VALUE!")
    return B(result)


register("IF IFERROR IFNA AND OR XOR NOT",
         lambda c, a, p: {"IF": _if, "IFERROR": _iferror, "IFNA": _ifna,
                          "AND": _logic, "OR": _logic, "XOR": _logic,
                          "NOT": _logic}[c.func_name](c, a, p))

# ---------- 文本 ----------


def _text_unary(c, a, p):
    v = arg(c, a, 0, p)
    if v.kind in ("x", "e"):
        if v.kind == "e" and c.func_name == "ISERROR":
            return B(True)
        return v
    name = c.func_name
    if name == "LEN":
        s, bad = one_text(c, a, 0, p)
        return bad if bad else N(len(s))
    if name == "UPPER":
        s, bad = one_text(c, a, 0, p)
        return bad if bad else S(s.upper())
    if name == "LOWER":
        s, bad = one_text(c, a, 0, p)
        return bad if bad else S(s.lower())
    if name == "TRIM":
        s, bad = one_text(c, a, 0, p)
        return bad if bad else S(" ".join(s.split()))
    if name == "VALUE":
        try:
            return N(float(as_text(v).strip()))
        except ValueError:
            return E("#VALUE!")
    if name == "T":
        return S(v.text) if v.kind == "s" else S("")
    if name == "N":
        return N(v.num) if v.kind == "n" else N(0)
    if name == "ISBLANK":
        return B(v.kind == "z")
    if name == "ISNUMBER":
        return B(v.kind == "n")
    if name == "ISTEXT":
        return B(v.kind == "s")
    if name == "ISERROR":
        return B(v.kind == "e")
    if name == "NA":
        return E("#N/A")
    if name == "TYPE":
        return N({"n": 1, "s": 2, "b": 4, "e": 16}.get(v.kind, 1))
    return E("#VALUE!")


register("LEN UPPER LOWER TRIM VALUE T N ISBLANK ISNUMBER ISTEXT ISERROR NA TYPE", _text_unary)


def _left_right(c, a, p):
    s, bad = one_text(c, a, 0, p)
    if bad:
        return bad
    n, bad = one_num(c, a, 1, p, 1.0)
    if bad:
        return bad
    k = max(int(n), 0)
    return S(s[:k] if c.func_name == "LEFT" else s[-k:] if k else "")


def _mid(c, a, p):
    s, bad = one_text(c, a, 0, p)
    if bad:
        return bad
    st, bad = one_num(c, a, 1, p, 1.0)
    if bad:
        return bad
    n, bad = one_num(c, a, 2, p, 1e9)
    if bad:
        return bad
    start = max(int(st) - 1, 0)
    return S(s[start:start + int(n)])


def _concat(c, a, p):
    vs, bad = all_args(c, a, p)
    return bad if bad else S("".join(as_text(v) for v in vs))


def _exact(c, a, p):
    x, bad = one_text(c, a, 0, p)
    if bad:
        return bad
    y, bad = one_text(c, a, 1, p)
    return bad if bad else B(x == y)


def _rept(c, a, p):
    s, bad = one_text(c, a, 0, p)
    if bad:
        return bad
    n, bad = one_num(c, a, 1, p)
    if bad:
        return bad
    return S(s * int(n)) if 0 <= n <= 10000 else E("#VALUE!")


def _substitute(c, a, p):
    s, bad = one_text(c, a, 0, p)
    if bad:
        return bad
    old, bad = one_text(c, a, 1, p)
    if bad:
        return bad
    new, bad = one_text(c, a, 2, p)
    if bad:
        return bad
    if len(a) > 3:
        n, bad = one_num(c, a, 3, p)
        if bad:
            return bad
        if n <= 0 or not old:
            return S(s)
        cnt, i = 0, 0
        while i + len(old) <= len(s):
            if s[i:i + len(old)] == old:
                cnt += 1
                if cnt == n:
                    return S(s[:i] + new + s[i + len(old):])
                i += len(old)
            else:
                i += 1
        return S(s)
    return S(s.replace(old, new))


def _find(c, a, p):
    needle, bad = one_text(c, a, 0, p)
    if bad:
        return bad
    hay, bad = one_text(c, a, 1, p)
    if bad:
        return bad
    start, bad = one_num(c, a, 2, p, 1.0)
    if bad:
        return bad
    if c.func_name == "SEARCH":
        needle, hay = needle.lower(), hay.lower()
    pos = hay.find(needle, max(int(start) - 1, 0))
    return N(pos + 1) if pos >= 0 else E("#VALUE!")


def _text(c, a, p):
    n, bad = one_num(c, a, 0, p)
    if bad:
        return bad
    fmt, bad = one_text(c, a, 1, p)
    if bad:
        return bad
    digits = 0
    if "." in fmt:
        for ch in fmt[fmt.index(".") + 1:]:
            if ch in "0#":
                digits += 1
            else:
                break
    return S(f"{n:.{digits}f}")


FUNCTIONS.update({k: v for k, v in {
    "LEFT": _left_right, "RIGHT": _left_right, "MID": _mid,
    "CONCATENATE": _concat, "CONCAT": _concat, "EXACT": _exact,
    "REPT": _rept, "SUBSTITUTE": _substitute, "FIND": _find,
    "SEARCH": _find, "TEXT": _text,
}.items()})

# ---------- 条件统计与查找 ----------


def _criterion(v: V, crit: str) -> bool:
    crit = crit.strip()
    if crit == "":
        return v.kind == "z"
    for op in (">=", "<=", "<>", "=", ">", "<"):
        if crit.startswith(op):
            rhs = crit[len(op):].strip()
            try:
                other = N(float(rhs))
            except ValueError:
                other = S(rhs)
            return compare(v, other, op)
    if "*" in crit or "?" in crit:
        pattern = "".join(".*" if ch == "*" else "." if ch == "?" else re.escape(ch)
                          for ch in crit)
        return re.fullmatch(pattern, as_text(v), re.I | re.S) is not None
    try:
        return compare(v, N(float(crit)), "=")
    except ValueError:
        return as_text(v).strip().lower() == crit.lower()


def _countif(c, a, p):
    if len(a) < 2:
        return E("#VALUE!")
    rng = c.eval(a[0], p)
    if rng.kind in ("x", "e"):
        return rng
    crit = c.eval(a[1], p)
    if crit.kind in ("x", "e"):
        return crit
    return N(sum(1 for v in flatten(rng) if _criterion(v, as_text(crit))))


def _sumif(c, a, p):
    if len(a) < 2:
        return E("#VALUE!")
    rng = c.eval(a[0], p)
    if rng.kind in ("x", "e"):
        return rng
    crit = c.eval(a[1], p)
    if crit.kind in ("x", "e"):
        return crit
    cells = flatten(rng)
    sums = cells
    if len(a) > 2:
        sr = c.eval(a[2], p)
        if sr.kind in ("x", "e"):
            return sr
        sums = flatten(sr)
    total = 0.0
    for i, v in enumerate(cells):
        if _criterion(v, as_text(crit)) and i < len(sums):
            n, bad = as_num(sums[i])
            if not bad:
                total += n
    return N(total)


def _vlookup(c, a, p):
    if len(a) < 3 or not isinstance(a[0], _Range):
        return E("#VALUE!")
    table = c.expand(a[0], p)
    key = c.eval(a[1], p)
    if key.kind in ("x", "e"):
        return key
    col, bad = one_num(c, a, 2, p, 1.0)
    if bad:
        return bad
    exact = False
    if len(a) > 3:
        v = c.eval(a[3], p)
        if v.kind in ("x", "e"):
            return v
        b, e = as_bool(v)
        if e:
            return e
        exact = b
    width = abs(_col_num(a[0].b.col) - _col_num(a[0].a.col)) + 1
    idx = int(col) - 1
    if idx < 0 or idx >= width:
        return E("#REF!")
    for row in range(len(table) // width):
        cell = table[row * width]
        if compare(cell, key, "="):
            return table[row * width + idx]
        if not exact and compare(cell, key, ">"):
            return table[(row - 1) * width + idx] if row else E("#N/A")
    return E("#N/A")


def _index(c, a, p):
    if len(a) < 2:
        return E("#VALUE!")
    rng = c.eval(a[0], p)
    if rng.kind in ("x", "e"):
        return rng
    row, bad = one_num(c, a, 1, p, 1.0)
    if bad:
        return bad
    col, bad = one_num(c, a, 2, p, 1.0)
    if bad:
        return bad
    cells = flatten(rng)
    width = abs(_col_num(a[0].b.col) - _col_num(a[0].a.col)) + 1 if isinstance(a[0], _Range) else 1
    i = (int(row) - 1) * width + int(col) - 1
    return cells[i] if 0 <= i < len(cells) else E("#REF!")


def _match(c, a, p):
    if len(a) < 2:
        return E("#VALUE!")
    rng = c.eval(a[0], p)
    if rng.kind in ("x", "e"):
        return rng
    key = c.eval(a[1], p)
    if key.kind in ("x", "e"):
        return key
    for i, v in enumerate(flatten(rng)):
        if compare(v, key, "="):
            return N(i + 1)
    return E("#N/A")


def _rowcol(c, a, p):
    if a and isinstance(a[0], _Ref):
        return N(a[0].row if c.func_name == "ROW" else _col_num(a[0].col))
    return N(1)


FUNCTIONS.update({
    "COUNTIF": _countif, "SUMIF": _sumif, "VLOOKUP": _vlookup,
    "INDEX": _index, "MATCH": _match, "ROW": _rowcol, "COLUMN": _rowcol,
})
