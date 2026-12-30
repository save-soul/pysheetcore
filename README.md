# pysheetcore

> ⚠️ **重要声明**：本库由 **AI 编写**。项目已做若干自动化测试（单元测试、OOXML 结构回归、与 Go 版及 openpyxl 的对照测试等），但测试覆盖仍有限，不能替代针对真实业务数据的验证。**请充分测试后再使用，不建议直接用于生产环境。**

Python 版 [`sheetcore`](https://pypi.org/project/sheetcore/)：保真编辑 `.xlsx` 的 OOXML 工具库，纯 Python 标准库实现，无需安装 Excel / WPS，也不依赖 `openpyxl` 运行。

与 Go 版 [`save-soul/sheetcore`](https://github.com/save-soul/sheetcore) 同宗：以「XML 文本片段级编辑」替代整表重建，保留原有命名空间前缀、打印设置、条件格式、WPS 单元格内嵌图片（`_xlfn.DISPIMG` + `xl/cellimages.xml`）与 VML 批注等扩展内容。本仓库为 Python 实现的独立源码仓库。

## 安装

```bash
pip install sheetcore
```

## 快速开始

```python
import sheetcore as sc

# 创建并写入
b = sc.create_workbook()
s = b.sheet("Sheet1")
s.set_cell_value("A1", "hello")
s.set_cell_numeric("B1", 42)
s.set_cell_formula("C1", "SUM(A1:B1)")
s.set_cell_style("A1", sc.Style(font=sc.FontStyle(bold=True),
                                fill=sc.FillStyle(color="FFFFFF00")))
b.save_as("demo.xlsx")

# 原地保真编辑
b = sc.open_workbook("demo.xlsx")
s = b.sheet("Sheet1")
s.insert_rows(2, 3)
s.set_col_width(1, 22.5)
s.merge_cells("D1:E2")
s.add_comment("A1", "备注", "作者")
b.save()
```

## 主要功能

| 类别 | API |
|---|---|
| 工作簿 / 工作表 | `create_workbook`, `open_workbook`, `new_sheet`, `delete_sheet`, `rename_sheet`, `move_sheet`, `set_sheet_visible`, `get_sheet_visible`, `copy_sheet`, `merge_workbook` |
| 单元格 | `set_cell_value`, `set_cell_str`, `set_cell_int`, `set_cell_numeric`, `set_cell_bool`, `set_cell_inline`, `set_cell_time`, `set_cell_formula`, `set_cell_array_formula`, `get_cell_value`, `get_cell_formula`, `get_cell_type`, `get_range`, `set_range`, `get_rows`, `get_sheet_data`, `set_sheet_data` |
| 样式 | `set_cell_style`, `set_cell_style_range`, `get_cell_style`, `copy_style`, `new_named_style`, `set_named_style`, `get_named_styles`, `Style`, `FontStyle`, `FillStyle`, `BorderStyle`, `AlignmentStyle` |
| 行列与布局 | `insert_rows`, `remove_rows`, `insert_cols`, `remove_cols`, `set_row_height`, `set_row_visible`, `set_col_width`, `set_col_width_range`, `get_col_width`, `set_col_visible`, `merge_cells`, `unmerge_cells`, `freeze_panes`, `auto_filter`, `move_range` |
| 大纲与打印 | `group_rows`, `group_cols`, `collapse_rows`, `expand_rows`, `set_outline_summary`, `set_sheet_props`, `set_printer_settings`, `get_printer_settings` |
| 扩展要素 | `add_picture`, `add_picture_from_bytes`, `add_cell_picture`, `add_cell_picture_from_bytes`, `get_pictures`, `extract_picture`, `add_chart`, `add_comment`, `add_hyperlink`, `add_data_validation_list`, `set_conditional_format`, `set_conditional_format_rules`, `add_table` |
| 保护与属性 | `protect_sheet`, `protect_sheet_with_password`, `unprotect_sheet`, `protect_workbook`, `unprotect_workbook`, `get_workbook_protection`, `excel_password_hash`, `set_doc_props`, `get_props`, `set_defined_name` |
| 流式读写 | `stream_writer`, `new_stream_writer`, `StreamWriter`, `stream_rows`, `open_reader`, `StreamReader`, `time_cell` |

同时提供 Go 风格 CamelCase 别名（`Open`, `SetCellValue`, `InsertRows`, `CopySheet`, ...），便于从 Go 版迁移。

## 扩展能力（公式重算 / 数据分析 / 透视表 / 图表 / 可视化 / DEVMODE）

| 类别 | API |
|---|---|
| 公式重算 | `recalculate`, `recalculate_sheet`, `Book.recalculate`, `Book.recalculate_sheet`, `RecalcReport` |
| 数据分析 | `Sheet.data`, `DataView`, `read_table`, `read_records`, `group_by`, `summarize`, `from_csv`, `from_pandas`（pandas 可选） |
| 数据透视表 | `add_pivot_table`, `get_pivot_tables`, `Book.add_pivot_table`, `Book.get_pivot_tables`, `PivotOptions`, `PivotTableInfo` |
| 图表工作表 / 高级图表 | `add_chartsheet`, `is_chartsheet`, `ChartPlot`, `TrendlineOptions`, `ChartOptions.plots`, `ChartOptions.data_table`, `ChartSeries.secondary`, `ChartSeries.trendline` |
| 静态可视化 | `export_chart_svg`, `chart_parts` |
| DEVMODE | `new_printer_settings`, `set_devmode`, `capture_devmode`（Windows）, `PrinterOptions` |

```python
import sheetcore as sc

# 公式重算：显式调用，回写 <v> 缓存值
report = sc.recalculate("wb.xlsx")
print(report, report.unsupported)

# 数据分析（纯标准库，无需 openpyxl / pandas）
view = sc.read_table("data.xlsx")
print(view.group_by("地区", {"金额": "sum"}))
view.to_csv("out.csv")

# 图表工作表 + 静态 SVG 预览
b = sc.open_workbook("wb.xlsx")
b.add_chartsheet("图表", sc.ChartOptions(type=sc.CHART_BAR, series=[
    sc.ChartSeries(name="产值", values="Sheet1!$B$2:$B$7")]))
b.save()
print(sc.export_chart_svg("wb.xlsx"))
```

**边界说明**：`recalculate` 是确定性函数子集求值器（50+ 常用函数），遇到不支持的函数或循环引用时
保留原缓存并给出覆盖率报告，不是 Excel 全语义引擎；`export_chart_svg` 输出静态 SVG，交互式图表
仍属前端显示层；`new_printer_settings` 合成不含驱动私有段的最小 DEVMODE，完整 blob 需在 Windows
上用 `capture_devmode` 从驱动抓取；透视表结果单元格由 Excel/WPS 打开时刷新。

## 设计要点

- **保真**：不经过 DOM 解析重写整表，未涉及的 XML 部件与属性原样保留；所有用户数据经 `safe_text` / `safe_attr` 清洗，非法 XML 控制字符自动剔除。
- **公式平移**：插入/删除行列时平移单元格引用、公式、合并区域、打印区域与批注锚点，跳过字符串字面量，正确处理绝对引用 `$`。
- **跨簿复制 / 合并**：语义合并样式表（font/fill/border/numFmt/xf/dxf 去重重映射），共享字符串转内联字符串，关联媒体/图表/批注部件按 `MEDIA_SHARED` 或 `MEDIA_INDEPENDENT` 策略复制，目标簿损坏时拒绝覆盖。
- **零运行时依赖**：仅使用 Python 标准库，`openpyxl` 仅用于测试对照。

## WPS / Excel 兼容性

- **批注**：`add_comment` 同时写入 `xl/comments/commentsN.xml` 与 `xl/drawings/vmlDrawingN.vml`（含 `<legacyDrawing>`、`shapeId`、`x:Row`/`x:Column`、显式宽高），WPS 与 Excel 均可显示批注内容。
- **单元格内嵌图片**：`add_cell_picture` 采用 WPS 原生 `_xlfn.DISPIMG("ID_...",1)` + `xl/cellimages.xml` 五部件链，WPS 中随单元格移动与缩放。
- **Excel 的限制**：`DISPIMG` 是 WPS 私有函数，Microsoft Excel 不识别，打开时该单元格显示 `=@_xlfn.DISPIMG("ID_...",1)` 或 `#NAME?`，图片不渲染（图片二进制仍保留在包内，不丢失）。若需 Excel 显示图片，请改用 `add_picture`（浮动图片，Excel/WPS 均可见），或在 WPS 中把内嵌图片「切换为浮动图片」后再另存。Excel 365/2024 的「放在单元格中」使用 `xl/metadata.xml` + `xl/richData/`，与 WPS 的 `cellimages.xml` 并不互通。
- 完整示例见 `examples/demo.py`。

## 测试

```bash
python -m unittest discover -s tests -p "test_*.py" -v
```

依赖 Go 仓库二进制夹具与 CLI 的对照测试会自动探测，也可用环境变量显式指定：

```bash
SHEETCORE_FIXTURES=/path/to/sheetcore/testfixtures \
SHEETCORE_GO_CLI=/path/to/sheetcore.exe \
python -m unittest discover -s tests -p "test_*.py" -v
```

## 许可证

MIT
