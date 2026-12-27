"""Regression tests for the Go/Python parity fixes (2026-12-27 audit).

Each test maps to one audited defect (P0-1..P1-7, G1..G3) or one of the
newly added APIs, and asserts the XML structure rather than only the
high-level return value.
"""

from __future__ import annotations

import os
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
import zipfile
import xml.etree.ElementTree as ET

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import sheetcore as sc
from _paths import FIXTURE_PNG


def parts(path: str) -> dict[str, str]:
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n).decode("utf-8", "replace") for n in z.namelist()}


def assert_wellformed(test: unittest.TestCase, path: str) -> dict[str, str]:
    fm = parts(path)
    for name, content in fm.items():
        if name.endswith((".xml", ".rels", ".vml")):
            try:
                ET.fromstring(content)
            except ET.ParseError as e:
                test.fail(f"部件 {name} 不是良构 XML: {e}\n{content[:800]}")
    return fm


def col_defs(ws: str) -> list[tuple[int, int, str]]:
    return [(int(m.group(1)), int(m.group(2)), m.group(0))
            for m in re.finditer(r"<col\b[^>]*\bmin=\"(\d+)\"[^>]*\bmax=\"(\d+)\"[^>]*?/?>", ws)]


class Base(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.mkdtemp(prefix="sc_reg_")
        self.p = os.path.join(self.dir, "wb.xlsx")
        sc.create_workbook().save_as(self.p)

    def tearDown(self):
        shutil.rmtree(self.dir, ignore_errors=True)

    def sheet1(self) -> str:
        return parts(self.p)["xl/worksheets/sheet1.xml"]


class TestP0Regressions(Base):
    def test_header_footer_replaced_as_whole_block(self):
        """P0-1: set_printer_settings 不能只删开标签留下孤儿 </headerFooter>。"""
        sc.set_printer_settings(self.p, "Sheet1", sc.PrinterSettings(
            header_footer=sc.HeaderFooter(odd_header="旧页眉", odd_footer="旧页脚")))
        self.assertIn("<headerFooter", self.sheet1())
        sc.set_printer_settings(self.p, "Sheet1", sc.PrinterSettings(
            page_setup=sc.PageSetup(paper_size=9),
            page_margins=sc.PageMargins(),
            header_footer=sc.HeaderFooter(odd_header="新页眉")))
        ws = self.sheet1()
        fm = assert_wellformed(self, self.p)
        self.assertEqual(len(re.findall(r"<headerFooter\b", ws)), 1)
        self.assertEqual(len(re.findall(r"</headerFooter>", ws)), 1)
        self.assertIn("新页眉", ws)
        self.assertNotIn("旧页脚", ws)
        self.assertIn("<pageSetup", ws)

    @unittest.skipUnless(FIXTURE_PNG, "Go fixture PNG not available")
    def test_two_pictures_reuse_one_drawing_part(self):
        """P0-2: 连续插图不能产生孤儿 drawingN.xml / 多余 drawing 关系。"""
        sc.add_picture(self.p, "Sheet1", FIXTURE_PNG)
        sc.add_picture(self.p, "Sheet1", FIXTURE_PNG)
        fm = assert_wellformed(self, self.p)
        drawings = [k for k in fm if re.match(r"xl/drawings/drawing\d+\.xml$", k)]
        rels = fm.get("xl/worksheets/_rels/sheet1.xml.rels", "")
        self.assertEqual(len(drawings), 1, drawings)
        self.assertEqual(fm["xl/worksheets/sheet1.xml"].count("<drawing "), 1)
        self.assertEqual(len(re.findall(r"/drawing\d+\.xml", rels)), 1, rels)
        self.assertEqual(len(re.findall(r"<xdr:twoCellAnchor\b|<xdr:oneCellAnchor\b",
                                        fm[drawings[0]])), 2)

    def test_two_tables_share_one_table_parts(self):
        """P0-3: 多张表必须复用一个 <tableParts> 并递增 count。"""
        sc.set_range(self.p, "Sheet1", "A1:B2", [["a", "b"], [1, 2]])
        sc.add_table(self.p, "Sheet1", "A1:B2", "T1")
        sc.add_table(self.p, "Sheet1", "D1:E2", "T2")
        ws = self.sheet1()
        assert_wellformed(self, self.p)
        self.assertEqual(ws.count("<tableParts"), 1)
        self.assertIn('count="2"', ws)
        self.assertEqual(len(re.findall(r"<tablePart\b", ws)), 2)

    def test_col_defs_cross_pivot_on_insert_and_remove(self):
        """P0-4 / G1: 跨界列定义插入时扩 hi、删除时裁剪并去重。"""
        sc.set_col_width_range(self.p, "Sheet1", 1, 10, 20)
        sc.insert_cols(self.p, "Sheet1", 5, 2)
        defs = col_defs(self.sheet1())
        self.assertEqual([(d[0], d[1]) for d in defs], [(1, 12)], defs)
        sc.remove_cols(self.p, "Sheet1", 5, 2)
        defs = col_defs(self.sheet1())
        self.assertEqual([(d[0], d[1]) for d in defs], [(1, 10)], defs)
        assert_wellformed(self, self.p)

    def test_array_formula_is_not_a_noop(self):
        """P0-5: 数组公式必须写 <f t=\"array\" ref=\"...\">。"""
        sc.set_cell_array_formula(self.p, "Sheet1", "A1", "B1:C1", array_ref="A1:A3")
        ws = self.sheet1()
        assert_wellformed(self, self.p)
        self.assertIn('<f t="array" ref="A1:A3">B1:C1</f>', ws)
        self.assertIn('r="A1"', ws)


class TestP1Regressions(Base):
    def test_formula_type_follows_cached_result(self):
        """P1-7 / G3: 数值缓存不能标 t=\"str\"，文本缓存必须标。"""
        sc.set_cell_formula(self.p, "Sheet1", "A1", "1+2", "3")
        sc.set_cell_formula(self.p, "Sheet1", "A2", '\"x\"&\"y\"', "xy")
        ws = self.sheet1()
        self.assertRegex(ws, r'<c r="A1"[^>]*><f>1\+2</f><v>3</v></c>')
        self.assertNotIn('r="A1" s="0" t="str"', ws)
        self.assertRegex(ws, r'<c r="A2"[^>]*t="str"[^>]*>')
        assert_wellformed(self, self.p)
        self.assertEqual(sc.get_cell_value(self.p, "Sheet1", "A1"), 3)

    def test_get_rows_keeps_column_positions(self):
        """P1-1: 稀疏行不能压缩空列。"""
        b = sc.open_workbook(self.p)
        s = b.sheet("Sheet1")
        s.set_range("A1:F3", [
            ["", "", "", "a", "b", "c"],
            [1, 2, 3, "d", "e", "f"],
            [4, 5, 6, "g", "h", "i"],
        ])
        b.save()
        rows = sc.get_rows(self.p, "Sheet1")
        self.assertEqual(rows[0], ["", "", "", "a", "b", "c"])
        # get_rows 返回原始文本值（与 Go 版 GetRows 一致），此处只校验列位不压缩
        self.assertEqual(rows[1], ["1", "2", "3", "d", "e", "f"])

    def test_hide_then_show_keeps_column_width(self):
        """P1-2: 隐藏/显示只改 hidden 属性，不覆盖 width。"""
        sc.set_col_width(self.p, "Sheet1", 3, 25)
        sc.set_col_visible(self.p, "Sheet1", 3, False)
        ws = self.sheet1()
        self.assertIn("hidden", ws)
        self.assertIn('width="25"', ws)
        sc.set_col_visible(self.p, "Sheet1", 3, True)
        ws = self.sheet1()
        self.assertNotIn("hidden", ws)
        self.assertIn('width="25"', ws)
        self.assertEqual(sc.get_col_width(self.p, "Sheet1", 3), 25)

    def test_delete_sheet_reindexes_defined_names(self):
        """P1-3: 删表后 localSheetId 必须整体前移。"""
        sc.new_sheet(self.p, "S2")
        sc.new_sheet(self.p, "S3")
        sc.set_defined_name(self.p, "_xlnm.Print_Area", "S3!$A$1:$B$2", 2)
        sc.delete_sheet(self.p, "S2")
        wb = parts(self.p)["xl/workbook.xml"]
        assert_wellformed(self, self.p)
        m = re.search(r'<definedName\b[^>]*localSheetId="(\d+)"[^>]*>', wb)
        self.assertIsNotNone(m)
        self.assertEqual(m.group(1), "1")

    def test_group_cols_splits_overlapping_defs(self):
        """P1-4: 追加列定义前切分重叠区间，结果不得重叠。"""
        sc.set_col_width_range(self.p, "Sheet1", 2, 5, 13)
        sc.group_cols(self.p, "Sheet1", 3, 4, 1)
        defs = col_defs(self.sheet1())
        pairs = sorted((d[0], d[1]) for d in defs)
        for (a1, b1), (a2, b2) in zip(pairs, pairs[1:]):
            self.assertLess(b1, a2, f"列定义重叠: {pairs}")
        self.assertIn("outlineLevel", self.sheet1())
        assert_wellformed(self, self.p)

    def test_conditional_format_dxf_is_valid(self):
        """P1-5: 条件格式引用的 dxf 必须是合规 <dxf> 且索引存在。"""
        sc.set_conditional_format(self.p, "Sheet1", "A1:A5", "cellIs", "10", 1,
                                  sc.Style(font=sc.FontStyle(bold=True)))
        sc.set_conditional_format(self.p, "Sheet1", "B1:B5", "cellIs", "20", 2,
                                  sc.Style(font=sc.FontStyle(bold=True, color="FFFF0000")))
        fm = assert_wellformed(self, self.p)
        styles = fm["xl/styles.xml"]
        dxfs = re.search(r"(?s)<dxfs\b[^>]*>(.*?)</dxfs>", styles)
        self.assertIsNotNone(dxfs)
        blocks = re.findall(r"(?s)<dxf>.*?</dxf>", dxfs.group(1))
        self.assertTrue(blocks)
        for blk in blocks:
            self.assertNotIn("<xf", blk)
        ws = self.sheet1()
        for dxf_id in re.findall(r'<cfRule\b[^>]*\bdxfId="(\d+)"', ws):
            self.assertLess(int(dxf_id), len(blocks))

    @unittest.skipUnless(FIXTURE_PNG, "Go fixture PNG not available")
    def test_extract_picture_does_not_rewrite_workbook(self):
        """P1-6: 只读导出不得回写 xlsx。"""
        sc.add_picture(self.p, "Sheet1", FIXTURE_PNG)
        before = open(self.p, "rb").read()
        pics = sc.get_pictures(self.p, "Sheet1")
        out = os.path.join(self.dir, "out.png")
        sc.extract_picture(self.p, "Sheet1", pics[0].media_path, out)
        self.assertEqual(open(self.p, "rb").read(), before)
        with open(FIXTURE_PNG, "rb") as f:
            self.assertEqual(open(out, "rb").read(), f.read())


class TestParityFixesAndNewApis(Base):
    def test_scatter_and_bubble_chart_use_xval_yval(self):
        """G2: 散点/气泡图必须生成 xVal/yVal（气泡图还需 bubbleSize）。"""
        p = os.path.join(self.dir, "chart.xlsx")
        sc.create_workbook().save_as(p)
        opts = sc.ChartOptions(
            type=sc.CHART_SCATTER, anchor="E2",
            series=[sc.ChartSeries(name="S", categories="Sheet1!$A$2:$A$4",
                                   values="Sheet1!$B$2:$B$4")])
        b = sc.open_workbook(p)
        b.sheet("Sheet1").add_chart(opts)
        b.save()
        fm = assert_wellformed(self, p)
        chart = next(v for k, v in fm.items() if k.startswith("xl/charts/chart") and k.endswith(".xml"))
        self.assertIn("<c:xVal>", chart)
        self.assertIn("<c:yVal>", chart)
        self.assertNotIn("<c:cat>", chart)

        p2 = os.path.join(self.dir, "bubble.xlsx")
        sc.create_workbook().save_as(p2)
        sc.add_chart(p2, "Sheet1", sc.ChartOptions(
            type=sc.CHART_BUBBLE,
            series=[sc.ChartSeries(name="S", categories="Sheet1!$A$2:$A$4",
                                   values="Sheet1!$B$2:$B$4",
                                   bubble_size="Sheet1!$C$2:$C$4")]))
        fm2 = assert_wellformed(self, p2)
        bubble_xml = next(v for k, v in fm2.items()
                          if k.startswith("xl/charts/chart") and k.endswith(".xml"))
        self.assertIn("<c:xVal>", bubble_xml)
        self.assertIn("<c:yVal>", bubble_xml)
        self.assertIn("<c:bubbleSize>", bubble_xml)

    def test_set_sheet_data_writes_a1_anchored_block(self):
        sc.set_sheet_data(self.p, "Sheet1", [[1, 2, 3], ["a", "b", "c"]])
        self.assertEqual(sc.get_sheet_data(self.p, "Sheet1"), [[1, 2, 3], ["a", "b", "c"]])
        self.assertEqual(sc.SetSheetData, sc.set_sheet_data)
        assert_wellformed(self, self.p)

    @unittest.skipUnless(FIXTURE_PNG, "Go fixture PNG not available")
    def test_add_cell_picture_from_bytes(self):
        with open(FIXTURE_PNG, "rb") as f:
            data = f.read()
        sc.add_cell_picture_from_bytes(self.p, "Sheet1", "D4", data)
        fm = assert_wellformed(self, self.p)
        self.assertIn("_xlfn.DISPIMG", fm["xl/worksheets/sheet1.xml"])
        self.assertIn("<etc:cellImage>", fm["xl/cellimages.xml"])
        self.assertEqual(len(sc.get_pictures(self.p, "Sheet1")), 1)

    def test_new_camelcase_and_snakecase_exports(self):
        for name in ("AddCellPictureFromBytes", "SetSheetData", "set_sheet_data",
                     "add_cell_picture_from_bytes", "unprotect_sheet", "set_sheet_props"):
            self.assertTrue(hasattr(sc, name), name)

    def test_cli_rangeset_and_docprops(self):
        cmd = [sys.executable, "-m", "sheetcore.cli"]
        r = subprocess.run(cmd + ["rangeset", self.p, "Sheet1", "A1:B2", "1,2;3,4"],
                           capture_output=True, text=True)
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertEqual(sc.get_range(self.p, "Sheet1", "A1:B2"), [[1, 2], [3, 4]])
        r = subprocess.run(cmd + ["docprops", self.p, "--title", "UT"],
                           capture_output=True, text=True)
        self.assertEqual(r.returncode, 0, r.stderr)
        assert_wellformed(self, self.p)


if __name__ == "__main__":
    unittest.main()
