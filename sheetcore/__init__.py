"""sheetcore — faithful, language-neutral OOXML spreadsheet toolkit.

Edits .xlsx packages in place without a DOM parser so namespace prefixes,
WPS cell-embedded pictures (mc:AlternateContent / x14:picture) and page layout
survive round trips intact. Pure Python standard library, no Office required.
"""

from __future__ import annotations

from ._api import *  # noqa: F401,F403 — module-level convenience functions
from ._book import (
    Book, Cell, Range, Sheet, SHEET_HIDDEN, SHEET_VERY_HIDDEN,
    SHEET_VISIBLE, WorkbookProtection,
)
from ._cell import CellType
from ._coords import SheetCoreError
from ._merge import (
    MEDIA_INDEPENDENT, MEDIA_SHARED, CopyOptions, book_copy_sheet,
    book_copy_sheet_to, book_merge, copy_sheet, merge_styles, merge_workbook,
)
from ._ops import get_merge_cells as _get_merge_cells
from ._media import (  # noqa: F401  — installs Sheet/Book extension methods
    Comment, ConditionalFormatRule, DataValidation, HeaderFooter,
    PageMargins, PageSetup, PictureInfo, PictureOptions, PrinterSettings,
    SheetProps, excel_password_hash,
)
from ._extra import (  # noqa: F401 — installs Sheet.add_chart
    CHART_AREA, CHART_BAR, CHART_BAR_3D, CHART_BUBBLE, CHART_DOUGHNUT,
    CHART_LINE, CHART_LINE_3D, CHART_PIE, CHART_PIE_3D, CHART_RADAR,
    CHART_SCATTER, CHART_SURFACE, ChartOptions, ChartSeries, StreamCell,
    StreamReader, StreamWriter, add_chart, new_stream_writer, open_reader,
    stream_open, stream_rows, stream_writer, time_cell,
)
from ._styles import (
    AlignmentStyle, BorderSide, BorderStyle, FillStyle, FontStyle,
    NamedStyleRef, Style,
)

__version__ = "0.3.0"
__all__ = [
    "Book", "Sheet", "Cell", "Range", "CellType", "SheetCoreError",
    "Style", "FontStyle", "FillStyle", "BorderStyle", "BorderSide",
    "AlignmentStyle", "NamedStyleRef", "CopyOptions", "WorkbookProtection",
    "SHEET_VISIBLE", "SHEET_HIDDEN", "SHEET_VERY_HIDDEN",
    "MEDIA_SHARED", "MEDIA_INDEPENDENT",
    "open_workbook", "create_workbook", "Open", "Create", "File",
    "copy_sheet", "merge_workbook",
    "new_sheet", "delete_sheet", "rename_sheet", "move_sheet",
    "get_sheet_list", "get_sheet_index", "sheet_exists",
    "get_cell_value", "get_cell", "get_cell_formula", "get_cell_type", "get_cell_style",
    "set_cell_value", "set_cell_str", "set_cell_int", "set_cell_numeric",
    "set_cell_bool", "set_cell_inline", "set_cell_time", "set_cell_default",
    "set_cell_formula", "set_cell_array_formula",
    "get_range", "set_range", "get_sheet_data", "set_sheet_data",
    "set_cell_style", "set_cell_style_range",
    "insert_rows", "remove_rows", "insert_cols", "remove_cols",
    "merge_cells", "unmerge_cells", "get_merge_cells",
    "set_col_width", "set_col_width_range", "get_col_width",
    "set_row_height", "set_row_visible", "set_col_visible", "is_row_hidden",
    "freeze_panes", "auto_filter", "move_range", "replace_text",
    "group_rows", "group_cols", "collapse_rows", "expand_rows",
    "set_outline_summary", "new_named_style", "set_named_style", "get_named_styles",
    "set_defined_name", "delete_defined_name", "get_defined_name",
    "set_doc_props", "get_props", "merge_styles",
    "split_cell_name", "join_cell_name", "column_name_to_number",
    "column_number_to_name", "cell_name_to_coordinates", "coordinates_to_cell_name",
]

# Go-style CamelCase aliases ease migration from the Go implementation.
Open = open_workbook
Create = create_workbook
File = Book
CopySheet = copy_sheet
MergeWorkbook = merge_workbook
NewSheet = new_sheet
DeleteSheet = delete_sheet
RenameSheet = rename_sheet
MoveSheet = move_sheet
GetSheetList = get_sheet_list
GetSheetIndex = get_sheet_index
SheetExists = sheet_exists
GetCellValue = get_cell_value
GetCell = get_cell
GetCellFormula = get_cell_formula
GetCellType = get_cell_type
GetCellStyle = get_cell_style
SetCellValue = set_cell_value
SetCellStr = set_cell_str
SetCellInt = set_cell_int
SetCellNumeric = set_cell_numeric
SetCellBool = set_cell_bool
SetCellInline = set_cell_inline
SetCellTime = set_cell_time
SetCellDefault = set_cell_default
SetCellFormula = set_cell_formula
SetCellArrayFormula = set_cell_array_formula
GetRange = get_range
SetRange = set_range
GetSheetData = get_sheet_data
SetCellStyle = set_cell_style
SetCellStyleRange = set_cell_style_range
InsertRows = insert_rows
RemoveRows = remove_rows
InsertCols = insert_cols
RemoveCols = remove_cols
MergeCells = merge_cells
UnmergeCells = unmerge_cells
GetMergeCells = get_merge_cells
SetColWidth = set_col_width
SetColWidthRange = set_col_width_range
GetColWidth = get_col_width
SetRowHeight = set_row_height
SetRowVisible = set_row_visible
SetColVisible = set_col_visible
IsRowHidden = is_row_hidden
FreezePanes = freeze_panes
AutoFilter = auto_filter
MoveRange = move_range
ReplaceText = replace_text
GroupRows = group_rows
GroupCols = group_cols
CollapseRows = collapse_rows
ExpandRows = expand_rows
SetOutlineSummary = set_outline_summary
NewNamedStyle = new_named_style
SetNamedStyle = set_named_style
GetNamedStyles = get_named_styles
SetDefinedName = set_defined_name
DeleteDefinedName = delete_defined_name
GetDefinedName = get_defined_name
SetDocProps = set_doc_props
GetProps = get_props
SplitCellName = split_cell_name
JoinCellName = join_cell_name
ColumnNameToNumber = column_name_to_number
ColumnNumberToName = column_number_to_name
CellNameToCoordinates = cell_name_to_coordinates
CoordinatesToCellName = coordinates_to_cell_name

__all__ += [k for k in globals() if k.startswith("Set") or k.startswith("Get") or k in ("Open", "Create", "File")]

# ---- Media / formatting / protection module-level helpers ----

def _with_sheet_ex(path: str, sheet_ref: object, fn):
    b = Book.open(path)
    result = fn(b.sheet(sheet_ref))
    b.save()
    return result


def add_picture(path: str, sheet_ref: object, pic_path: str, opts=None) -> None:
    kw = {} if opts is None else {
        "scale_x": opts.scale_x, "scale_y": opts.scale_y,
        "col_offset": opts.col_offset, "row_offset": opts.row_offset,
        "cell": opts.cell,
    }
    _with_sheet_ex(path, sheet_ref, lambda s: s.add_picture(pic_path, **kw))


def add_picture_from_bytes(path: str, sheet_ref: object, data: bytes, opts=None) -> None:
    kw = {} if opts is None else {
        "scale_x": opts.scale_x, "scale_y": opts.scale_y,
        "col_offset": opts.col_offset, "row_offset": opts.row_offset,
        "cell": opts.cell,
    }
    _with_sheet_ex(path, sheet_ref, lambda s: s.add_picture(data=data, **kw))


def add_cell_picture(path: str, sheet_ref: object, cell: str, pic_path: str) -> None:
    _with_sheet_ex(path, sheet_ref, lambda s: s.add_cell_picture(cell, path=pic_path))


def add_cell_picture_from_bytes(path: str, sheet_ref: object, cell: str, data: bytes) -> None:
    """WPS 单元格内嵌图片（直接接收图片字节，对齐 Go 版 AddCellPictureFromBytes）。"""
    _with_sheet_ex(path, sheet_ref, lambda s: s.add_cell_picture(cell, data=data))


def get_pictures(path: str, sheet_ref: object):
    return Book.open(path).sheet(sheet_ref).get_pictures()


def extract_picture(path: str, sheet_ref: object, target: str, output_path: str) -> None:
    """导出图片是只读操作，不应回写 xlsx。"""
    Book.open(path).sheet(sheet_ref).extract_picture(target, output_path)


def add_comment(path: str, sheet_ref: object, cell: str, text: str, author: str = "") -> None:
    _with_sheet_ex(path, sheet_ref, lambda s: s.add_comment(cell, text, author))


def get_comment(path: str, sheet_ref: object, cell: str) -> str:
    return Book.open(path).sheet(sheet_ref).get_comment(cell)


def get_comments(path: str, sheet_ref: object):
    return Book.open(path).sheet(sheet_ref).get_comments()


def add_hyperlink(path: str, sheet_ref: object, cell: str, url: str, display_text: str = "") -> None:
    _with_sheet_ex(path, sheet_ref, lambda s: s.add_hyperlink(cell, url, display_text))


def get_hyperlinks(path: str, sheet_ref: object):
    return Book.open(path).sheet(sheet_ref).get_hyperlinks()


def add_data_validation(path: str, sheet_ref: object, ref: str, typ: str, op: str,
                        formula1: str, formula2: str = "", allow_blank: bool = True) -> None:
    _with_sheet_ex(path, sheet_ref, lambda s: s.add_data_validation(ref, typ, op, formula1, formula2, allow_blank))


def add_data_validation_list(path: str, sheet_ref: object, ref: str, values, allow_blank: bool = True) -> None:
    _with_sheet_ex(path, sheet_ref, lambda s: s.add_data_validation_list(ref, list(values), allow_blank))


def get_data_validations(path: str, sheet_ref: object):
    return Book.open(path).sheet(sheet_ref).get_data_validations()


def set_conditional_format(path: str, sheet_ref: object, ref: str, cf_type: str,
                           formula: str, priority: int, style: Style) -> None:
    _with_sheet_ex(path, sheet_ref, lambda s: s.set_conditional_format(ref, cf_type, formula, priority, style))


def set_conditional_format_rules(path: str, sheet_ref: object, ref: str, rules) -> None:
    _with_sheet_ex(path, sheet_ref, lambda s: s.set_conditional_format_rules(ref, rules))


def get_conditional_formats(path: str, sheet_ref: object):
    return Book.open(path).sheet(sheet_ref).get_conditional_formats()


def add_table(path: str, sheet_ref: object, ref: str, name: str) -> None:
    _with_sheet_ex(path, sheet_ref, lambda s: s.add_table(ref, name))


def protect_sheet(path: str, sheet_ref: object, password_hash: str = "") -> None:
    _with_sheet_ex(path, sheet_ref, lambda s: s.protect(password_hash))


def protect_sheet_with_password(path: str, sheet_ref: object, plaintext: str) -> None:
    _with_sheet_ex(path, sheet_ref, lambda s: s.protect_with_password(plaintext))


def unprotect_sheet(path: str, sheet_ref: object) -> None:
    """撤销工作表保护（顶层入口，对齐 Sheet.unprotect）。"""
    _with_sheet_ex(path, sheet_ref, lambda s: s.unprotect())


def set_sheet_props(path: str, sheet_ref: object, props: SheetProps) -> None:
    _with_sheet_ex(path, sheet_ref, lambda s: s.set_props(props))


def set_printer_settings(path: str, sheet_ref: object, settings: PrinterSettings) -> None:
    _with_sheet_ex(path, sheet_ref, lambda s: s.set_printer_settings(settings))


def get_printer_settings(path: str, sheet_ref: object) -> PrinterSettings:
    return Book.open(path).sheet(sheet_ref).get_printer_settings()


def protect_workbook(path: str, password: str = "") -> None:
    b = Book.open(path)
    b.protect_workbook(password)
    b.save()


def unprotect_workbook(path: str) -> None:
    b = Book.open(path)
    b.unprotect_workbook()
    b.save()


__all__ += [
    "Comment", "ConditionalFormatRule", "DataValidation", "HeaderFooter",
    "PageMargins", "PageSetup", "PictureInfo", "PictureOptions",
    "PrinterSettings", "SheetProps", "excel_password_hash",
    "add_picture", "add_picture_from_bytes", "add_cell_picture",
    "add_cell_picture_from_bytes", "get_pictures",
    "extract_picture", "add_comment", "get_comment", "get_comments",
    "add_hyperlink", "get_hyperlinks", "add_data_validation",
    "add_data_validation_list", "get_data_validations", "set_conditional_format",
    "set_conditional_format_rules",
    "get_conditional_formats", "add_table", "protect_sheet",
    "protect_sheet_with_password", "unprotect_sheet", "set_sheet_props", "set_printer_settings",
    "get_printer_settings", "protect_workbook", "unprotect_workbook",
    "CHART_AREA", "CHART_BAR", "CHART_BAR_3D", "CHART_BUBBLE", "CHART_DOUGHNUT",
    "CHART_LINE", "CHART_LINE_3D", "CHART_PIE", "CHART_PIE_3D", "CHART_RADAR",
    "CHART_SCATTER", "CHART_SURFACE", "ChartOptions", "ChartSeries",
    "StreamWriter", "StreamReader", "StreamCell", "add_chart", "stream_rows",
    "stream_writer", "new_stream_writer", "open_reader", "stream_open", "time_cell",
    "get_rows", "set_sheet_visible", "get_sheet_visible", "get_workbook_protection",
    "copy_style",
]

AddChart = add_chart
AddPicture = add_picture
AddPictureFromBytes = add_picture_from_bytes
AddCellPicture = add_cell_picture
AddCellPictureFromBytes = add_cell_picture_from_bytes
GetPictures = get_pictures
ExtractPicture = extract_picture
AddComment = add_comment
GetComment = get_comment
GetComments = get_comments
AddHyperlink = add_hyperlink
GetHyperlinks = get_hyperlinks
AddDataValidation = add_data_validation
AddDataValidationList = add_data_validation_list
GetDataValidations = get_data_validations
SetConditionalFormat = set_conditional_format
SetConditionalFormatRules = set_conditional_format_rules
GetConditionalFormats = get_conditional_formats
AddTable = add_table
ProtectSheet = protect_sheet
ProtectSheetWithPassword = protect_sheet_with_password
UnprotectSheet = unprotect_sheet
ProtectWorkbook = protect_workbook
UnprotectWorkbook = unprotect_workbook
SetSheetProps = set_sheet_props
SetPrinterSettings = set_printer_settings
GetPrinterSettings = get_printer_settings
__all__ += [k for k in globals() if (k.startswith("Add") or k.startswith("Protect") or k.startswith("Unprotect")) and k not in __all__]

# ---------- 扩展能力（全部零运行时依赖；pandas 仅可选桥接） ----------
from ._extra import ChartPlot, TrendlineOptions  # noqa: E402,F401
from ._chartsheet import add_chartsheet, is_chartsheet  # noqa: E402,F401  — installs Book.add_chartsheet
from ._calc import RecalcReport, recalculate, recalculate_sheet  # noqa: E402,F401  — installs Book.recalculate*
from ._devmode import (  # noqa: E402,F401
    PrinterOptions, new_printer_settings, set_devmode, capture_devmode,
)
from ._chart_svg import export_chart_svg, chart_parts  # noqa: E402,F401
from ._analytics import (  # noqa: E402,F401  — installs Sheet.data
    DataView, sheet_data, read_table, read_records, group_by, summarize,
    from_csv, from_pandas,
)
from ._pivot import (  # noqa: E402,F401  — installs Book.add_pivot_table / get_pivot_tables
    PivotOptions, PivotTableInfo, PivotDataField, add_pivot_table, get_pivot_tables,
)

__all__ += [
    "ChartPlot", "TrendlineOptions", "add_chartsheet", "is_chartsheet",
    "RecalcReport", "recalculate", "recalculate_sheet",
    "PrinterOptions", "new_printer_settings", "set_devmode", "capture_devmode",
    "export_chart_svg", "chart_parts",
    "DataView", "sheet_data", "read_table", "read_records", "group_by",
    "summarize", "from_csv", "from_pandas",
    "PivotOptions", "PivotTableInfo", "PivotDataField", "add_pivot_table",
    "get_pivot_tables",
]

AddChartsheet = add_chartsheet
AddPivotTable = add_pivot_table
Recalculate = recalculate
ExportChartSVG = export_chart_svg
NewPrinterSettings = new_printer_settings
GetPivotTables = get_pivot_tables
__all__ += [k for k in ("AddChartsheet", "AddPivotTable", "Recalculate",
                        "ExportChartSVG", "NewPrinterSettings", "GetPivotTables")
            if k not in __all__]
