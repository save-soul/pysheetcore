"""sheetcore 命令行工具 —— 与 Go 版 cmd/sheetcore 子命令对齐。

用法与 Go CLI 一致（位置参数 + flags 可任意顺序），便于双版本脚本互换。
"""
from __future__ import annotations

import argparse
import sys
from typing import Any, Callable, List, Sequence, Tuple

import sheetcore as sc

USAGE = """sheetcore - 纯 Python 的 Excel 工具（工作表复制/合并/管理/单元格/图片/行列）

用法：
  sheetcore copy       <输入.xlsx> <输出.xlsx> <表名或索引> [flags]
  sheetcore merge      <目标.xlsx> <源.xlsx>[:表] [源.xlsx:表 ...] [flags]
  sheetcore list       <文件.xlsx>
  sheetcore newsheet   <文件.xlsx> <新表名>
  sheetcore delsheet   <文件.xlsx> <表名或索引>
  sheetcore movesheet  <文件.xlsx> <表名或索引> <目标位置(1基)>
  sheetcore renamesheet <文件.xlsx> <旧名> <新名>
  sheetcore getcell    <文件.xlsx> <表> <单元格>
  sheetcore setcell    <文件.xlsx> <表> <单元格> <值> [--type str|num|bool|formula]
  sheetcore addpic     <文件.xlsx> <表> <图片路径> [--cell A1] [--col-off N] [--row-off N] [--scale F]
  sheetcore addcellpic <文件.xlsx> <表> <单元格> <图片路径>
  sheetcore rows       insert|remove <文件.xlsx> <表> <行号(1基)> <数量>
  sheetcore cols       insert|remove <文件.xlsx> <表> <列号(1基)> <数量>
  sheetcore rangeget   <文件.xlsx> <表> <区域>              例 A1:C10
  sheetcore rangeset   <文件.xlsx> <表> <区域> <数据>        例 "a,b;1,2"（行以;分，单元格以,分；值以=开头视为公式）
  sheetcore setstyle   <文件.xlsx> <表> <单元格或区域> [样式flags]
  sheetcore mergecells <文件.xlsx> <表> <区域>
  sheetcore unmerge    <文件.xlsx> <表> <区域>
  sheetcore colwidth   <文件.xlsx> <表> <列(1基)> <宽度> [--max 末列]
  sheetcore rowheight  <文件.xlsx> <表> <行(1基)> <高度>
  sheetcore freeze     <文件.xlsx> <表> <冻结点>              如 A2(冻首行) B1(冻首列) B2(双冻)
  sheetcore hyperlink  <文件.xlsx> <表> <单元格> <URL> [显示文本]
  sheetcore autofilter <文件.xlsx> <表> <区域>
  sheetcore dropdown   <文件.xlsx> <表> <区域> <选项CSV>
  sheetcore validation <文件.xlsx> <表> <区域> <类型> <公式1> [公式2]
  sheetcore cformat    <文件.xlsx> <表> <区域> <公式> [--fill ARGB] [--bold]
  sheetcore table      <文件.xlsx> <表> <区域> <表名>
  sheetcore comment    <文件.xlsx> <表> <单元格> <文本> [作者]
  sheetcore sheetprops <文件.xlsx> <表> [--tab-color ARGB] [--grid-lines 0|1] [--zoom N]
  sheetcore protect    <文件.xlsx> <表> [密码哈希]
  sheetcore grouprows  <文件.xlsx> <表> <起行> <止行> <级别>
  sheetcore groupcols  <文件.xlsx> <表> <起列> <止列> <级别>
  sheetcore replace    <文件.xlsx> <表> <旧文本> <新文本>
  sheetcore docprops   <文件.xlsx> [--title T] [--author A] [--subject S]
  sheetcore recalculate <文件.xlsx> [--sheet 表]                 显式公式重算并回写缓存
  sheetcore chartsvg   <文件.xlsx> <图表序号(1基)> [输出.svg]    导出静态 SVG 预览
  sheetcore chartsheet <文件.xlsx> <名称> [--type 类型 --values 引用 --title 标题]
  sheetcore pivot      <文件.xlsx> --source-sheet 表 --source-ref A1:C10 --data 字段 [--rows 字段 --cols 字段]
  sheetcore devmode    <文件.xlsx> <表> [--device 名 --orientation 1|2 --copies N --paper N]
  sheetcore csvout     <文件.xlsx> <输出.csv> [--sheet 表]       标准库数据分析导出

copy flags:    --name 指定新表名  --independent 独立媒体副本  --suffix 后缀(默认 _copy)
merge flags:   --suffix 冲突后缀(默认 _merge)
setcell types: str(共享字符串,默认) | num(数值) | bool(布尔) | formula(公式, --result 可选)
addpic flags:  --cell 锚定单元格(默认 A1) --col-off 列偏移像素 --row-off 行偏移像素 --scale 缩放比
setstyle flags: --bold --italic --underline single --strike --size 11 --name 字体 --color ARGB
               --fill ARGB --numfmt 0.00 --align-h left|center|right --align-v top|center|bottom --wrap
"""


def _sheet_ref(s: str):
    """Go CLI 允许以 1 基索引指代工作表；Python API 的 sheet_ref 支持 int。"""
    if s.isdigit():
        return int(s)
    return s


def _num(s: str) -> Any:
    try:
        return int(s)
    except ValueError:
        pass
    try:
        return float(s)
    except ValueError:
        return s


# ---------- 命令实现 ----------

def cmd_list(a):
    for name in sc.get_sheet_list(a.file):
        print(name)


def cmd_newsheet(a):
    print(sc.new_sheet(a.file, a.name))


def cmd_delsheet(a):
    sc.delete_sheet(a.file, _sheet_ref(a.sheet))
    print("成功：已删除工作表", a.sheet)


def cmd_movesheet(a):
    sc.move_sheet(a.file, _sheet_ref(a.sheet), a.pos)
    print("成功：已移动工作表", a.sheet)


def cmd_renamesheet(a):
    sc.rename_sheet(a.file, a.old, a.new)
    print("成功：已重命名", a.old, "->", a.new)


def cmd_getcell(a):
    print(sc.get_cell(a.file, _sheet_ref(a.sheet), a.cell))


def cmd_setcell(a):
    t = a.type
    if t == "num":
        sc.set_cell_numeric(a.file, _sheet_ref(a.sheet), a.cell, float(a.value))
    elif t == "bool":
        sc.set_cell_bool(a.file, _sheet_ref(a.sheet), a.cell,
                         a.value.lower() in ("1", "true", "yes"))
    elif t == "formula":
        sc.set_cell_formula(a.file, _sheet_ref(a.sheet), a.cell, a.value, a.result or "")
    else:
        sc.set_cell_str(a.file, _sheet_ref(a.sheet), a.cell, a.value)
    print("成功：已写入", a.cell)


def cmd_addpic(a):
    opts = sc.PictureOptions(scale_x=a.scale, scale_y=a.scale,
                             col_offset=a.col_off, row_offset=a.row_off, cell=a.cell)
    sc.add_picture(a.file, _sheet_ref(a.sheet), a.pic, opts)
    print("成功：已插入图片", a.pic)


def cmd_addcellpic(a):
    sc.add_cell_picture(a.file, _sheet_ref(a.sheet), a.cell, a.pic)
    print("成功：已插入单元格图片", a.pic)


def cmd_rows(a):
    fn = sc.insert_rows if a.action == "insert" else sc.remove_rows
    fn(a.file, _sheet_ref(a.sheet), a.row, a.n)
    print("成功：", a.action, a.n, "行")


def cmd_cols(a):
    fn = sc.insert_cols if a.action == "insert" else sc.remove_cols
    fn(a.file, _sheet_ref(a.sheet), a.col, a.n)
    print("成功：", a.action, a.n, "列")


def cmd_rangeget(a):
    for row in sc.get_range(a.file, _sheet_ref(a.sheet), a.ref):
        print("\t".join("" if v is None else str(v) for v in row))


def cmd_rangeset(a):
    rows = []
    for line in a.data.split(";"):
        cells = []
        for c in line.split(","):
            c = c.strip()
            if c == "":
                cells.append(None)
            else:
                cells.append(_num(c))
        rows.append(cells)
    sc.set_range(a.file, _sheet_ref(a.sheet), a.ref, rows)
    print(f"成功：已将 {len(rows)} 行数据写入 {a.sheet}!{a.ref}")


def cmd_setstyle(a):
    font = sc.FontStyle(bold=a.bold, italic=a.italic, underline=a.underline or "",
                        strike=a.strike, size=a.size, name=a.name or "", color=a.color or "")
    style = sc.Style(font=font if not font.is_empty() else None,
                     fill=sc.FillStyle(color=a.fill) if a.fill else None,
                     alignment=sc.AlignmentStyle(horizontal=a.align_h or "",
                                                 vertical=a.align_v or "",
                                                 wrap_text=a.wrap) if (a.align_h or a.align_v or a.wrap) else None,
                     num_fmt=a.numfmt or "")
    if ":" in a.ref:
        sc.set_cell_style_range(a.file, _sheet_ref(a.sheet), a.ref, style)
    else:
        sc.set_cell_style(a.file, _sheet_ref(a.sheet), a.ref, style)
    print("成功：已设置样式", a.ref)


def cmd_mergecells(a):
    sc.merge_cells(a.file, _sheet_ref(a.sheet), a.ref)
    print("成功：已合并", a.ref)


def cmd_unmerge(a):
    sc.unmerge_cells(a.file, _sheet_ref(a.sheet), a.ref)
    print("成功：已取消合并", a.ref)


def cmd_colwidth(a):
    if a.max is not None:
        sc.set_col_width_range(a.file, _sheet_ref(a.sheet), a.col, a.max, a.width)
    else:
        sc.set_col_width(a.file, _sheet_ref(a.sheet), a.col, a.width)
    print("成功：已设置列宽", a.width)


def cmd_rowheight(a):
    sc.set_row_height(a.file, _sheet_ref(a.sheet), a.row, a.height)
    print("成功：已设置行高", a.height)


def cmd_freeze(a):
    sc.freeze_panes(a.file, _sheet_ref(a.sheet), a.cell)
    print("成功：已冻结", a.cell)


def cmd_hyperlink(a):
    sc.add_hyperlink(a.file, _sheet_ref(a.sheet), a.cell, a.url, a.text or "")
    print("成功：已添加超链接", a.cell)


def cmd_autofilter(a):
    sc.auto_filter(a.file, _sheet_ref(a.sheet), a.ref)
    print("成功：已设置筛选", a.ref)


def cmd_dropdown(a):
    values = [v.strip() for v in a.csv.split(",") if v.strip()]
    sc.add_data_validation_list(a.file, _sheet_ref(a.sheet), a.ref, values)
    print("成功：已设置下拉列表", a.ref)


def cmd_validation(a):
    sc.add_data_validation(a.file, _sheet_ref(a.sheet), a.ref, a.typ, "between",
                           a.formula1, a.formula2 or "")
    print("成功：已设置数据验证", a.ref)


def cmd_cformat(a):
    style = sc.Style(font=sc.FontStyle(bold=True) if a.bold else None,
                     fill=sc.FillStyle(color=a.fill) if a.fill else None)
    sc.set_conditional_format(a.file, _sheet_ref(a.sheet), a.ref, "expression",
                              a.formula, 1, style)
    print("成功：已设置条件格式", a.ref)


def cmd_table(a):
    sc.add_table(a.file, _sheet_ref(a.sheet), a.ref, a.name)
    print("成功：已创建表格", a.name)


def cmd_comment(a):
    sc.add_comment(a.file, _sheet_ref(a.sheet), a.cell, a.text, a.author or "")
    print("成功：已添加批注", a.cell)


def cmd_sheetprops(a):
    props = sc.SheetProps(tab_color=a.tab_color or "",
                          show_grid_lines=None if a.grid_lines is None else bool(a.grid_lines),
                          zoom_scale=a.zoom)
    sc.set_sheet_props(a.file, _sheet_ref(a.sheet), props)
    print("成功：已设置工作表属性")


def cmd_protect(a):
    sc.protect_sheet(a.file, _sheet_ref(a.sheet), a.hash or "")
    print("成功：已保护工作表")


def cmd_grouprows(a):
    sc.group_rows(a.file, _sheet_ref(a.sheet), a.r1, a.r2, a.level)
    print("成功：已分组行", a.r1, "-", a.r2)


def cmd_groupcols(a):
    sc.group_cols(a.file, _sheet_ref(a.sheet), a.c1, a.c2, a.level)
    print("成功：已分组列", a.c1, "-", a.c2)


def cmd_replace(a):
    n = sc.replace_text(a.file, _sheet_ref(a.sheet), a.old, a.new)
    print(f"成功：替换 {n} 处")


def cmd_docprops(a):
    props = {}
    for k, v in (("title", a.title), ("author", a.author), ("subject", a.subject)):
        if v:
            props[k] = v
    sc.set_doc_props(a.file, props)
    print("成功：已设置文档属性")


def cmd_copy(a):
    sc.copy_sheet(a.input, a.output, _sheet_ref(a.sheet), a.name or "",
                  media=sc.MEDIA_INDEPENDENT if a.independent else sc.MEDIA_SHARED,
                  suffix=a.suffix)
    print("成功：已复制工作表", a.sheet, "->", a.output)


def cmd_merge(a):
    sc.merge_workbook(a.target, a.sources, rename_suffix=a.suffix)
    print("成功：已合并", len(a.sources), "个源")


# ---------- 扩展能力命令 ----------

def cmd_recalculate(a):
    rep = (sc.recalculate_sheet(a.file, a.sheet) if a.sheet else sc.recalculate(a.file))
    print(rep)
    if rep.unsupported:
        print("不支持的函数:", ", ".join(f"{k}({v})" for k, v in rep.unsupported.items()))
    if rep.circular:
        print("循环引用:", ", ".join(rep.circular))


def cmd_chartsvg(a):
    svg = sc.export_chart_svg(a.file, a.index)
    if a.out:
        with open(a.out, "w", encoding="utf-8") as f:
            f.write(svg)
        print("已写出", a.out)
    else:
        sys.stdout.write(svg)


def cmd_chartsheet(a):
    name = sc.add_chartsheet(a.file, a.name, sc.ChartOptions(
        type=a.type, title=a.title,
        series=[sc.ChartSeries(name=a.title or a.name, values=a.values)]))
    print("已创建图表工作表:", name)


def cmd_pivot(a):
    split = lambda s: [x.strip() for x in s.split(",") if x.strip()] if s else []
    sc.add_pivot_table(a.file, sc.PivotOptions(
        name=a.name, source_sheet=a.source_sheet, source_ref=a.source_ref,
        dest_sheet=a.dest_sheet, dest_ref=a.dest_ref, subtotal=a.subtotal,
        row_fields=split(a.rows), col_fields=split(a.cols),
        data_fields=split(a.data)))
    print("已创建透视表")


def cmd_devmode(a):
    part = sc.set_devmode(a.file, a.sheet, b"", sc.PrinterOptions(
        device_name=a.device or "Microsoft Print to PDF",
        orientation=a.orientation, copies=a.copies, paper_size=a.paper))
    print("已合成并挂载最小 DEVMODE:", part)


def cmd_csvout(a):
    view = sc.read_table(a.file, a.sheet or "Sheet1")
    view.to_csv(a.out)
    print("已写出", a.out, "行数", len(view.rows))


# ---------- 命令表 ----------
# (位置参数, 可选参数, 处理函数)；argparse 允许 flags 出现在位置参数前后。

POS = lambda *names: [(n, {}) for n in names]

SPEC = {
    "list":       (POS("file"), [], cmd_list),
    "newsheet":   (POS("file", "name"), [], cmd_newsheet),
    "delsheet":   (POS("file", "sheet"), [], cmd_delsheet),
    "movesheet":  ([("file", {}), ("sheet", {}), ("pos", {"type": int})], [], cmd_movesheet),
    "renamesheet": (POS("file", "old", "new"), [], cmd_renamesheet),
    "getcell":    (POS("file", "sheet", "cell"), [], cmd_getcell),
    "setcell":    (POS("file", "sheet", "cell", "value"),
                   [(["--type"], {"default": "str", "choices": ["str", "num", "bool", "formula"]}),
                    (["--result"], {"default": ""})], cmd_setcell),
    "addpic":     (POS("file", "sheet", "pic"),
                   [(["--cell"], {"default": "A1"}),
                    (["--col-off"], {"type": int, "default": 0}),
                    (["--row-off"], {"type": int, "default": 0}),
                    (["--scale"], {"type": float, "default": 1.0})], cmd_addpic),
    "addcellpic": (POS("file", "sheet", "cell", "pic"), [], cmd_addcellpic),
    "rows":       ([("action", {"choices": ["insert", "remove"]}), ("file", {}),
                    ("sheet", {}), ("row", {"type": int}), ("n", {"type": int})], [], cmd_rows),
    "cols":       ([("action", {"choices": ["insert", "remove"]}), ("file", {}),
                    ("sheet", {}), ("col", {"type": int}), ("n", {"type": int})], [], cmd_cols),
    "rangeget":   (POS("file", "sheet", "ref"), [], cmd_rangeget),
    "rangeset":   (POS("file", "sheet", "ref", "data"), [], cmd_rangeset),
    "setstyle":   (POS("file", "sheet", "ref"),
                   [(["--bold"], {"action": "store_true"}),
                    (["--italic"], {"action": "store_true"}),
                    (["--underline"], {"default": ""}),
                    (["--strike"], {"action": "store_true"}),
                    (["--size"], {"type": float, "default": 0}),
                    (["--name"], {"default": ""}),
                    (["--color"], {"default": ""}),
                    (["--fill"], {"default": ""}),
                    (["--numfmt"], {"default": ""}),
                    (["--align-h"], {"default": ""}),
                    (["--align-v"], {"default": ""}),
                    (["--wrap"], {"action": "store_true"})], cmd_setstyle),
    "mergecells": (POS("file", "sheet", "ref"), [], cmd_mergecells),
    "unmerge":    (POS("file", "sheet", "ref"), [], cmd_unmerge),
    "colwidth":   ([("file", {}), ("sheet", {}), ("col", {"type": int}),
                    ("width", {"type": float})],
                   [(["--max"], {"type": int, "default": None})], cmd_colwidth),
    "rowheight":  ([("file", {}), ("sheet", {}), ("row", {"type": int}),
                    ("height", {"type": float})], [], cmd_rowheight),
    "freeze":     (POS("file", "sheet", "cell"), [], cmd_freeze),
    "hyperlink":  ([("file", {}), ("sheet", {}), ("cell", {}), ("url", {}),
                    ("text", {"nargs": "?", "default": ""})], [], cmd_hyperlink),
    "autofilter": (POS("file", "sheet", "ref"), [], cmd_autofilter),
    "dropdown":   (POS("file", "sheet", "ref", "csv"), [], cmd_dropdown),
    "validation": ([("file", {}), ("sheet", {}), ("ref", {}), ("typ", {}),
                    ("formula1", {}), ("formula2", {"nargs": "?", "default": ""})],
                   [], cmd_validation),
    "cformat":    (POS("file", "sheet", "ref", "formula"),
                   [(["--fill"], {"default": ""}), (["--bold"], {"action": "store_true"})], cmd_cformat),
    "table":      (POS("file", "sheet", "ref", "name"), [], cmd_table),
    "comment":    ([("file", {}), ("sheet", {}), ("cell", {}), ("text", {}),
                    ("author", {"nargs": "?", "default": ""})], [], cmd_comment),
    "sheetprops": (POS("file", "sheet"),
                   [(["--tab-color"], {"default": ""}),
                    (["--grid-lines"], {"type": int, "default": None}),
                    (["--zoom"], {"type": int, "default": None})], cmd_sheetprops),
    "protect":    ([("file", {}), ("sheet", {}), ("hash", {"nargs": "?", "default": ""})],
                   [], cmd_protect),
    "grouprows":  ([("file", {}), ("sheet", {}), ("r1", {"type": int}),
                    ("r2", {"type": int}), ("level", {"type": int})], [], cmd_grouprows),
    "groupcols":  ([("file", {}), ("sheet", {}), ("c1", {"type": int}),
                    ("c2", {"type": int}), ("level", {"type": int})], [], cmd_groupcols),
    "replace":    (POS("file", "sheet", "old", "new"), [], cmd_replace),
    "docprops":   (POS("file"),
                   [(["--title"], {"default": ""}), (["--author"], {"default": ""}),
                    (["--subject"], {"default": ""})], cmd_docprops),
    "copy":       (POS("input", "output", "sheet"),
                   [(["--name"], {"default": ""}),
                    (["--independent"], {"action": "store_true"}),
                    (["--suffix"], {"default": "_copy"})], cmd_copy),
    "merge":      ([("target", {}), ("sources", {"nargs": "+"})],
                   [(["--suffix"], {"default": "_merge"})], cmd_merge),
    "recalculate": (POS("file"),
                   [(["--sheet"], {"default": ""})], cmd_recalculate),
    "chartsvg":   ([("file", {}), ("index", {"type": int}),
                    ("out", {"nargs": "?", "default": ""})], [], cmd_chartsvg),
    "chartsheet": (POS("file", "name"),
                   [(["--type"], {"default": "barChart"}),
                    (["--values"], {"default": "Sheet1!$B$2:$B$7"}),
                    (["--title"], {"default": ""})], cmd_chartsheet),
    "pivot":      (POS("file"),
                   [(["--source-sheet"], {"default": ""}),
                    (["--source-ref"], {"default": ""}),
                    (["--dest-sheet"], {"default": ""}),
                    (["--dest-ref"], {"default": "E1"}),
                    (["--rows"], {"default": ""}),
                    (["--cols"], {"default": ""}),
                    (["--data"], {"default": ""}),
                    (["--name"], {"default": ""}),
                    (["--subtotal"], {"default": "sum"})], cmd_pivot),
    "devmode":    (POS("file", "sheet"),
                   [(["--device"], {"default": ""}),
                    (["--orientation"], {"type": int, "default": 1}),
                    (["--copies"], {"type": int, "default": 1}),
                    (["--paper"], {"type": int, "default": 9})], cmd_devmode),
    "csvout":     (POS("file", "out"),
                   [(["--sheet"], {"default": ""})], cmd_csvout),
}


def main(argv: Sequence[str] = None) -> int:
    args = list(sys.argv[1:] if argv is None else argv)
    if not args or args[0] in ("-h", "--help", "help"):
        sys.stderr.write(USAGE)
        return 0 if args else 1
    sub, rest = args[0], args[1:]
    if sub not in SPEC:
        sys.stderr.write(f"未知子命令: {sub!r}\n\n")
        sys.stderr.write(USAGE)
        return 1
    positionals, flags, handler = SPEC[sub]
    p = argparse.ArgumentParser(prog="sheetcore " + sub)
    for name, kw in positionals:
        p.add_argument(name, **kw)
    for names, kw in flags:
        p.add_argument(*names, **kw)
    a = p.parse_args(rest)
    try:
        handler(a)
    except (sc.SheetCoreError, OSError, ValueError) as e:
        sys.stderr.write(f"错误: {e}\n")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
