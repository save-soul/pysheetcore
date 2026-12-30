"""通用数据分析便利层（纯标准库，无需 openpyxl / pandas）。

sheetcore 的 Python 版本身就是 Python：openpyxl 在运行时并非依赖，
这里的分析能力完全建立在标准库之上。pandas 仅为**可选**桥接，不在核心依赖里。

    b = sc.open_workbook("data.xlsx")
    view = b.sheet("Sheet1").data(header=True)
    view.filter(lambda r: r["金额"] > 100).group_by("地区", {"金额": "sum"})
    view.to_csv("out.csv")
"""

from __future__ import annotations

import csv
import json
from dataclasses import dataclass, field
from typing import Any, Callable, Iterable, Optional

from ._book import Book, Sheet


@dataclass
class DataView:
    """一张工作表的轻量表格视图。不持有文件句柄，纯值对象。"""
    columns: list[str]
    rows: list[list[Any]]

    def to_records(self) -> list[dict[str, Any]]:
        return [dict(zip(self.columns, row)) for row in self.rows]

    def to_columns(self) -> dict[str, list[Any]]:
        return {c: [r[i] if i < len(r) else None for r in self.rows]
                for i, c in enumerate(self.columns)}

    def filter(self, predicate: Callable[[dict[str, Any]], bool]) -> "DataView":
        return DataView(list(self.columns),
                        [r for r in self.rows if predicate(dict(zip(self.columns, r)))])

    def sort(self, key: str, reverse: bool = False) -> "DataView":
        if key not in self.columns:
            raise KeyError(f"没有列 {key!r}")
        i = self.columns.index(key)
        def cmp(r: list[Any]):
            v = r[i] if i < len(r) else None
            return (v is None, v if isinstance(v, (int, float)) else str(v))
        return DataView(list(self.columns), sorted(self.rows, key=cmp, reverse=reverse))

    def head(self, n: int = 5) -> "DataView":
        return DataView(list(self.columns), self.rows[:n])

    def column(self, key: str) -> list[Any]:
        if key not in self.columns:
            raise KeyError(f"没有列 {key!r}")
        i = self.columns.index(key)
        return [r[i] if i < len(r) else None for r in self.rows]

    def summarize(self) -> dict[str, dict[str, float]]:
        """按列给出 count / sum / mean / min / max（仅统计数值型单元格）。"""
        out: dict[str, dict[str, float]] = {}
        for i, c in enumerate(self.columns):
            nums = [float(r[i]) for r in self.rows
                    if i < len(r) and isinstance(r[i], (int, float))]
            if not nums:
                out[c] = {"count": 0, "sum": 0, "mean": 0, "min": 0, "max": 0}
                continue
            out[c] = {"count": len(nums), "sum": sum(nums),
                      "mean": sum(nums) / len(nums), "min": min(nums), "max": max(nums)}
        return out

    def group_by(self, key: str,
                 aggregations: Optional[dict[str, str]] = None) -> list[dict[str, Any]]:
        """按 key 分组；aggregations 形如 {"金额": "sum" / "mean" / "count" / "min" / "max"}。"""
        if key not in self.columns:
            raise KeyError(f"没有列 {key!r}")
        aggs = aggregations or {}
        for col, fn in aggs.items():
            if col not in self.columns or fn not in ("sum", "mean", "count", "min", "max"):
                raise ValueError(f"非法聚合 {col!r}: {fn!r}")
        ki = self.columns.index(key)
        groups: dict[Any, list[list[Any]]] = {}
        for r in self.rows:
            groups.setdefault(r[ki] if ki < len(r) else None, []).append(r)
        out: list[dict[str, Any]] = []
        for g, rows in groups.items():
            rec: dict[str, Any] = {key: g}
            for col, fn in aggs.items():
                ci = self.columns.index(col)
                vals = [float(r[ci]) for r in rows
                        if ci < len(r) and isinstance(r[ci], (int, float))]
                if fn == "count":
                    rec[col] = len([r for r in rows if ci < len(r) and r[ci] is not None])
                elif not vals:
                    rec[col] = 0
                elif fn == "sum":
                    rec[col] = sum(vals)
                elif fn == "mean":
                    rec[col] = sum(vals) / len(vals)
                elif fn == "min":
                    rec[col] = min(vals)
                else:
                    rec[col] = max(vals)
            out.append(rec)
        return out

    def to_csv(self, path: str, header: bool = True) -> None:
        with open(path, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f)
            if header:
                w.writerow(self.columns)
            w.writerows(["" if v is None else v for v in r] for r in self.rows)

    def to_json(self, path: str, indent: int = 2) -> None:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(self.to_records(), f, ensure_ascii=False, indent=indent, default=str)

    def to_pandas(self):
        """可选桥接：需要环境中已安装 pandas，不作为运行时依赖。"""
        import pandas as pd  # noqa: F401 — 可选依赖，仅在调用时导入
        return pd.DataFrame(self.rows, columns=self.columns)


def sheet_data(sheet: Sheet, header: bool = True) -> DataView:
    """把工作表读成 DataView；header=True 时首行作列名（空/重名自动补位）。"""
    rows = sheet.get_sheet_data()
    if not rows:
        return DataView([], [])
    width = max(len(r) for r in rows)
    rows = [list(r) + [None] * (width - len(r)) for r in rows]
    if header:
        raw = rows.pop(0)
        used: set[str] = set()
        cols: list[str] = []
        for i, v in enumerate(raw):
            base = str(v) if v not in (None, "") else f"col_{i + 1}"
            name, n = base, 1
            while name in used:
                name, n = f"{base}_{n}", n + 1
            used.add(name)
            cols.append(name)
        return DataView(cols, rows)
    return DataView([f"col_{i + 1}" for i in range(width)], rows)


def read_table(path: str, sheet_ref: object = "Sheet1", header: bool = True) -> DataView:
    return sheet_data(Book.open(path).sheet(sheet_ref), header=header)


def read_records(path: str, sheet_ref: object = "Sheet1") -> list[dict[str, Any]]:
    return read_table(path, sheet_ref).to_records()


def group_by(rows: Iterable[dict[str, Any]], key: str,
             aggregations: Optional[dict[str, str]] = None) -> list[dict[str, Any]]:
    """对记录序列分组聚合（无需先构造 DataView）。"""
    data = list(rows)
    if not data:
        return []
    cols = list(data[0])
    view = DataView(cols, [[r.get(c) for c in cols] for r in data])
    return view.group_by(key, aggregations)


def summarize(values: Iterable[Any]) -> dict[str, float]:
    """单列统计：忽略非数值与空值。"""
    nums = [float(v) for v in values if isinstance(v, (int, float))]
    if not nums:
        return {"count": 0, "sum": 0, "mean": 0, "min": 0, "max": 0}
    return {"count": len(nums), "sum": sum(nums), "mean": sum(nums) / len(nums),
            "min": min(nums), "max": max(nums)}


def from_csv(csv_path: str, xlsx_path: str, sheet: str = "Sheet1",
             header: bool = True) -> None:
    """CSV → xlsx（新建工作簿，逐格写入；纯标准库）。"""
    with open(csv_path, "r", encoding="utf-8-sig", newline="") as f:
        rows = [list(r) for r in csv.reader(f)]
    b = Book.create()
    s = b.sheet(sheet)
    for i, row in enumerate(rows, 1):
        for j, cell in enumerate(row, 1):
            try:
                value: Any = float(cell) if cell and "." in cell else int(cell) if cell else ""
            except ValueError:
                value = cell
            s.set_cell_value(_cell_ref(j, i), value)
    # CSV 的所有行按原样逐格写入；header 仅作为调用方语义标记，不改变写入内容。
    b.save_as(xlsx_path)


def from_pandas(df, xlsx_path: str, sheet: str = "Sheet1") -> None:
    """可选桥接：把 pandas DataFrame 写成 xlsx（pandas 仅在调用时导入）。"""
    b = Book.create()
    s = b.sheet(sheet)
    for j, col in enumerate(df.columns, 1):
        s.set_cell_value(_cell_ref(j, 1), str(col))
    for i, row in enumerate(df.itertuples(index=False, name=None), 2):
        for j, v in enumerate(row, 1):
            s.set_cell_value(_cell_ref(j, i), v)
    b.save_as(xlsx_path)


def _cell_ref(col: int, row: int) -> str:
    out = ""
    while col > 0:
        col -= 1
        out = chr(65 + col % 26) + out
        col //= 26
    return out + str(row)


Sheet.data = sheet_data
