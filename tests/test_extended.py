"""Extended API, cross-book merge, media, and openpyxl oracle tests."""

from __future__ import annotations

import base64
import os
import shutil
import sys
import tempfile
import unittest
import zipfile
import xml.etree.ElementTree as ET

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import sheetcore as sc
from _paths import FIXTURE_PNG

try:
    import openpyxl
except ImportError:
    openpyxl = None


def parts(path: str) -> dict[str, str]:
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n).decode("utf-8", "replace") for n in z.namelist()}


def assert_wellformed(tc: unittest.TestCase, path: str) -> dict[str, str]:
    fm = parts(path)
    for n, v in fm.items():
        if n.endswith((".xml", ".rels", ".vml")):
            try:
                ET.fromstring(v)
            except ET.ParseError as e:
                tc.fail(f"{n} 非良构 XML: {e}\n{v[:600]}")
    return fm


class ExtendedBase(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.mkdtemp(prefix="sheetcore_ext_")
        self.p = os.path.join(self.dir, "wb.xlsx")
        sc.create_workbook().save_as(self.p)

    def tearDown(self):
        shutil.rmtree(self.dir, ignore_errors=True)


class TestStyles(ExtendedBase):
    def test_full_style_and_roundtrip(self):
        b = sc.open_workbook(self.p)
        s = b.sheet("Sheet1")
        st = sc.Style(
            font=sc.FontStyle(bold=True, italic=True, size=14, name="微软雅黑", color="FFFF0000"),
            fill=sc.FillStyle(color="FFFFFF00", pattern_type="solid"),
            border=sc.BorderStyle(left=sc.BorderSide("thin", "FF000000"),
                                  bottom=sc.BorderSide("medium", "FF0000FF")),
            alignment=sc.AlignmentStyle(horizontal="center", vertical="center", wrap_text=True),
            num_fmt="0.00%",
        )
        idx = s.set_cell_style("A1:C2", st)
        b.save()
        assert_wellformed(self, self.p)
        got = sc.open_workbook(self.p).sheet("Sheet1").get_cell_style("B2")
        self.assertTrue(got.font.bold)
        self.assertTrue(got.font.italic)
        self.assertEqual(got.font.name, "微软雅黑")
        self.assertEqual(got.fill.color, "FFFFFF00")
        self.assertEqual(got.border.left.style, "thin")
        self.assertEqual(got.alignment.horizontal, "center")
        self.assertTrue(got.alignment.wrap_text)
        self.assertEqual(got.num_fmt, "0.00%")
        self.assertEqual(got.num_fmt_id, 164)
        if openpyxl:
            c = openpyxl.load_workbook(self.p)["Sheet1"]["B2"]
            self.assertTrue(c.font.bold)
            self.assertEqual(c.number_format, "0.00%")

    def test_style_enum_validation(self):
        b = sc.open_workbook(self.p)
        s = b.sheet("Sheet1")
        with self.assertRaises(sc.SheetCoreError):
            s.set_cell_style("A1", sc.Style(fill=sc.FillStyle(color="FFFFFF00", pattern_type="evil")))
        with self.assertRaises(sc.SheetCoreError):
            s.set_cell_style("A1", sc.Style(border=sc.BorderStyle(left=sc.BorderSide("laser"))))
        with self.assertRaises(sc.SheetCoreError):
            s.set_cell_style("A1", sc.Style(alignment=sc.AlignmentStyle(horizontal="diagonal")))

    def test_named_styles_and_outline(self):
        b = sc.open_workbook(self.p)
        s = b.sheet("Sheet1")
        s.new_named_style("强调", sc.Style(font=sc.FontStyle(bold=True)))
        s.set_named_style("A1:B2", "强调")
        self.assertEqual([x.name for x in s.get_named_styles()], ["Normal", "强调"])
        s.set_outline_summary(False)
        s.group_rows(2, 3, 1)
        s.collapse_rows(2, 3)
        self.assertTrue(s.is_row_hidden(2))
        self.assertTrue(s.is_row_hidden(3))
        s.expand_rows(2, 3)
        self.assertFalse(s.is_row_hidden(2))
        b.save()
        assert_wellformed(self, self.p)


class TestLayoutProtection(ExtendedBase):
    def test_col_widths_row_heights_visibility(self):
        b = sc.open_workbook(self.p)
        s = b.sheet("Sheet1")
        s.set_col_width(1, 22.5)
        s.set_col_width_range(3, 5, 12)
        self.assertEqual(s.get_col_width(1), 22.5)
        self.assertEqual(s.get_col_width(4), 12)
        s.set_row_height(2, 33)
        s.set_row_visible(3, False)
        self.assertTrue(s.is_row_hidden(3))
        s.set_row_visible(3, True)
        self.assertFalse(s.is_row_hidden(3))
        s.set_col_visible(4, False)
        s.set_col_visible(4, True)
        s.freeze_panes("C3")
        s.auto_filter("A1:D5")
        b.save()
        assert_wellformed(self, self.p)

    def test_protection(self):
        b = sc.open_workbook(self.p)
        s = b.sheet("Sheet1")
        s.protect_with_password("secret")
        b.protect_workbook("secret")
        self.assertEqual(sc.excel_password_hash("secret"), "DAA7")
        self.assertEqual(sc.excel_password_hash(""), "CE4B")
        self.assertEqual(sc.excel_password_hash("a"), "CE88")
        b.save()
        fm = assert_wellformed(self, self.p)
        self.assertIn('<sheetProtection', fm["xl/worksheets/sheet1.xml"])
        self.assertIn('<workbookProtection', fm["xl/workbook.xml"])
        if openpyxl:
            wb = openpyxl.load_workbook(self.p)
            self.assertTrue(wb["Sheet1"].protection.sheet)
        b2 = sc.open_workbook(self.p)
        b2.sheet("Sheet1").unprotect()
        b2.unprotect_workbook()
        b2.save()
        fm2 = assert_wellformed(self, self.p)
        self.assertNotIn("<sheetProtection", fm2["xl/worksheets/sheet1.xml"])
        self.assertNotIn("<workbookProtection", fm2["xl/workbook.xml"])

    def test_props_print_and_defined_names(self):
        b = sc.open_workbook(self.p)
        s = b.sheet("Sheet1")
        s.set_props(sc.SheetProps(tab_color="FFFF0000", show_grid_lines=False, zoom_scale=120))
        s.set_printer_settings(sc.PrinterSettings(
            page_setup=sc.PageSetup(orientation="landscape", paper_size=9),
            header_footer=sc.HeaderFooter(odd_header="&CReport", odd_footer="&CPage 1"),
        ))
        b.set_doc_props({"title": "标题", "creator": "sheetcore"})
        b.set_defined_name("DataRange", "Sheet1!$A$1:$B$5")
        b.save()
        assert_wellformed(self, self.p)
        got = sc.open_workbook(self.p)
        self.assertEqual(got.get_defined_name("DataRange"), "Sheet1!$A$1:$B$5")
        self.assertEqual(got.get_props().get("dc:title"), "标题")
        ps = got.sheet("Sheet1").get_printer_settings()
        self.assertEqual(ps.page_setup.orientation, "landscape")
        self.assertEqual(ps.header_footer.odd_header, "&CReport")
        self.assertEqual(ps.header_footer.odd_footer, "&CPage 1")
        got.delete_defined_name("DataRange")
        self.assertIsNone(got.get_defined_name("DataRange"))
        got.save()
        assert_wellformed(self, self.p)

    def test_replace_text(self):
        b = sc.open_workbook(self.p)
        s = b.sheet("Sheet1")
        s.set_cell_value("A1", "hello")
        s.set_cell_inline("A2", "hello world")
        s.set_cell_value("B1", "hello again")
        n = b.replace_text("hello", "hi")
        b.save()
        assert_wellformed(self, self.p)
        self.assertEqual(n, 3)
        self.assertEqual(s.get_cell_value("A1"), "hi")
        self.assertEqual(s.get_cell_value("A2"), "hi world")


class TestMedia(ExtendedBase):
    @unittest.skipUnless(FIXTURE_PNG, "Go fixture PNG not available")
    def test_floating_and_cell_picture(self):
        with open(FIXTURE_PNG, "rb") as f:
            data = f.read()
        b = sc.open_workbook(self.p)
        s = b.sheet("Sheet1")
        s.add_picture_from_bytes(data, cell="B2", scale_x=0.5)
        s.add_cell_picture_from_bytes("D4", data)
        b.save()
        fm = assert_wellformed(self, self.p)
        self.assertIn("_xlfn.DISPIMG", fm["xl/worksheets/sheet1.xml"])
        self.assertIn("<etc:cellImage>", fm["xl/cellimages.xml"])
        pics = s.get_pictures()
        self.assertEqual(len(pics), 2)
        out = os.path.join(self.dir, "extracted.png")
        s.extract_picture(pics[0].media_path, out)
        with open(out, "rb") as f:
            self.assertEqual(f.read(), data)
        try:
            import PIL  # noqa: F401
        except ImportError:
            PIL = None
        if openpyxl and PIL:
            wb = openpyxl.load_workbook(self.p)
            self.assertGreaterEqual(len(wb["Sheet1"]._images), 1)
        else:
            # openpyxl 无 Pillow 时会丢弃图片，直接校验 drawing 部件与关系指向媒体
            drawings = [k for k in fm if k.startswith("xl/drawings/drawing") and k.endswith(".xml")]
            self.assertTrue(drawings)
            rels = [k for k in fm if k.startswith("xl/drawings/_rels/")]
            self.assertTrue(rels)
            self.assertIn("../media/", fm[rels[0]])

    def test_comments_hyperlinks_validations_cf_tables(self):
        b = sc.open_workbook(self.p)
        s = b.sheet("Sheet1")
        s.set_cell_value("A1", "click")
        s.add_comment("A1", "提醒内容", "张三")
        s.add_hyperlink("A1", "https://example.com", "click")
        s.add_data_validation_list("B1:B5", ["甲", "乙", "丙"])
        s.set_conditional_format("C1:C5", "cellIs", "10", 1,
                                 sc.Style(font=sc.FontStyle(bold=True)))
        s.add_table("D1:E4", "MyTable")
        b.save()
        assert_wellformed(self, self.p)
        self.assertEqual(s.get_comment("A1"), "提醒内容")
        self.assertEqual(len(s.get_comments()), 1)
        self.assertEqual(s.get_hyperlinks()[0]["target"], "https://example.com")
        dvs = s.get_data_validations()
        self.assertEqual(len(dvs), 1)
        self.assertIn("甲", dvs[0].formula1)
        cfs = s.get_conditional_formats()
        self.assertEqual(len(cfs), 1)
        self.assertEqual(cfs[0].cf_type, "cellIs")
        if openpyxl:
            ws = openpyxl.load_workbook(self.p)["Sheet1"]
            self.assertEqual(ws["A1"].comment.text, "提醒内容")
            self.assertEqual(ws["A1"].hyperlink.target, "https://example.com")
            self.assertEqual(len(ws.data_validations.dataValidation), 1)
            self.assertIn("MyTable", ws.tables)

    def test_chart_and_stream(self):
        p = os.path.join(self.dir, "chart.xlsx")
        b = sc.create_workbook()
        s = b.sheet("Sheet1")
        s.set_range("A1:B4", [["月份", "数值"], ["1月", 10], ["2月", 20], ["3月", 30]])
        s.add_chart(sc.ChartOptions(
            type=sc.CHART_BAR, title="月度", anchor="D2",
            series=[sc.ChartSeries(name="数值", categories="Sheet1!$A$2:$A$4",
                                   values="Sheet1!$B$2:$B$4")],
        ))
        b.save_as(p)
        assert_wellformed(self, p)
        if openpyxl:
            self.assertEqual(len(openpyxl.load_workbook(p)["Sheet1"]._charts), 1)

        sp = os.path.join(self.dir, "stream.xlsx")
        with sc.stream_writer(sp) as sw:
            for i in range(5):
                sw.append_row([f"row{i}", i, i * 1.5])
        assert_wellformed(self, sp)
        self.assertEqual(list(sc.stream_rows(sp))[2], ["row2", 2, 3.0])


class TestCopyMerge(ExtendedBase):
    def test_same_book_copy(self):
        b = sc.open_workbook(self.p)
        s = b.sheet("Sheet1")
        s.set_cell_value("A1", "orig")
        s.add_comment("A1", "note", "me")
        b.add_sheet("Dest")
        name = b.copy_sheet("Sheet1", "Sheet1_Copy")
        self.assertEqual(name, "Sheet1_Copy")
        b.save()
        assert_wellformed(self, self.p)
        self.assertEqual(sc.get_cell_value(self.p, "Sheet1_Copy", "A1"), "orig")
        self.assertEqual(sc.get_comment(self.p, "Sheet1_Copy", "A1"), "note")

    def test_cross_book_copy_named_conflict_and_styles(self):
        src = os.path.join(self.dir, "src.xlsx")
        dst = os.path.join(self.dir, "dst.xlsx")
        bs = sc.create_workbook()
        s = bs.sheet("Sheet1")
        s.set_cell_str("A1", "源数据")
        s.set_cell_style("A1", sc.Style(font=sc.FontStyle(bold=True, color="FF00FF00")))
        bs.save_as(src)
        sc.create_workbook().save_as(dst)
        sc.copy_sheet(src, dst, "Sheet1", "")
        sc.copy_sheet(src, dst, "Sheet1", "")
        sc.copy_sheet(src, dst, "Sheet1", "Sheet1")
        assert_wellformed(self, dst)
        names = sc.get_sheet_list(dst)
        self.assertEqual(names, ["Sheet1", "Sheet1_copy", "Sheet1_copy_1", "Sheet1_1"])
        self.assertEqual(sc.get_cell_value(dst, "Sheet1_copy", "A1"), "源数据")
        if openpyxl:
            wb = openpyxl.load_workbook(dst)
            self.assertTrue(wb["Sheet1_copy"]["A1"].font.bold)

    @unittest.skipUnless(FIXTURE_PNG, "Go fixture PNG not available")
    def test_cross_book_copy_with_media_strategies(self):
        src = os.path.join(self.dir, "src.xlsx")
        dst = os.path.join(self.dir, "dst.xlsx")
        with open(FIXTURE_PNG, "rb") as f:
            data = f.read()
        bs = sc.create_workbook()
        s = bs.sheet("Sheet1")
        s.set_cell_value("A1", "img")
        s.add_picture_from_bytes(data, cell="B2")
        bs.save_as(src)
        sc.create_workbook().save_as(dst)
        sc.copy_sheet(src, dst, "Sheet1", "Shared", media=sc.MEDIA_SHARED)
        sc.copy_sheet(src, dst, "Sheet1", "Indep", media=sc.MEDIA_INDEPENDENT)
        fm = assert_wellformed(self, dst)
        media = [k for k in fm if k.startswith("xl/media/")]
        self.assertEqual(len(media), 2)
        self.assertEqual(sc.get_cell_value(dst, "Indep", "A1"), "img")

    def test_merge_multiple_sources(self):
        dst = os.path.join(self.dir, "dst.xlsx")
        sc.create_workbook().save_as(dst)
        srcs = []
        for i in range(2):
            p = os.path.join(self.dir, f"s{i}.xlsx")
            b = sc.create_workbook()
            b.sheet("Sheet1").set_cell_value("A1", f"source{i}")
            b.save_as(p)
            srcs.append((p, "Sheet1"))
        sc.merge_workbook(dst, srcs)
        assert_wellformed(self, dst)
        self.assertEqual(sc.get_sheet_list(dst), ["Sheet1", "Sheet1_merge1", "Sheet1_merge2"])
        self.assertEqual(sc.get_cell_value(dst, "Sheet1_merge2", "A1"), "source1")

    def test_corrupt_dst_not_overwritten(self):
        src = os.path.join(self.dir, "src.xlsx")
        dst = os.path.join(self.dir, "dst.xlsx")
        sc.create_workbook().save_as(src)
        with open(dst, "wb") as f:
            f.write(b"not a zip file")
        with self.assertRaises(Exception):
            sc.copy_sheet(src, dst, "Sheet1", "Copy")
        with open(dst, "rb") as f:
            self.assertEqual(f.read(), b"not a zip file")


class TestAliases(ExtendedBase):
    def test_go_style_aliases(self):
        sc.Open(self.p)
        sc.SetCellValue(self.p, "Sheet1", "A1", "alias")
        self.assertEqual(sc.GetCellValue(self.p, "Sheet1", "A1"), "alias")
        sc.InsertRows(self.p, "Sheet1", 1, 1)
        self.assertEqual(sc.GetCell(self.p, "Sheet1", "A2"), "alias")
        self.assertEqual(sc.ColumnNameToNumber("Z"), 26)
        self.assertEqual(sc.ColumnNumberToName(26), "Z")
        assert_wellformed(self, self.p)


class TestWpsRenderingCompat(ExtendedBase):
    """Regressions for WPS-visible comments and DISPIMG cell-embedded pictures."""

    def test_comment_vml_and_text_compatible_with_wps(self):
        b = sc.open_workbook(self.p)
        s = b.sheet("Sheet1")
        s.add_comment("A1", "由 sheetcore 生成", "demo")
        s.add_comment("C3", "第二条批注", "demo")
        b.save()
        fm = assert_wellformed(self, self.p)
        comments = fm["xl/comments1.xml"]
        vml = fm["xl/drawings/vmlDrawing1.vml"]
        self.assertIn('ref="A1" authorId="0" shapeId="0"', comments)
        self.assertIn('ref="C3" authorId="1" shapeId="1"', comments)
        self.assertIn("由 sheetcore 生成", comments)
        self.assertIn("第二条批注", comments)
        self.assertNotIn("<v:group", vml)
        self.assertIn("width:144px;height:79px", vml)
        self.assertIn("<x:Row>0</x:Row><x:Column>0</x:Column>", vml)
        self.assertIn("<x:Row>2</x:Row><x:Column>2</x:Column>", vml)
        self.assertEqual(len([n for n in fm if n.startswith("xl/comments")]), 1)
        self.assertEqual(len([n for n in fm if "vmlDrawing" in n]), 1)
        if openpyxl:
            wb = openpyxl.load_workbook(self.p)
            got = {c.coordinate: c.comment.text
                   for row in wb["Sheet1"].iter_rows() for c in row if c.comment}
            self.assertEqual(got, {"A1": "由 sheetcore 生成", "C3": "第二条批注"})

    def test_cell_picture_same_and_cross_book_copy(self):
        img = (
            open(FIXTURE_PNG, "rb").read() if FIXTURE_PNG else
            base64.b64decode(
                "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="
            )
        )
        b = sc.create_workbook()
        s = b.sheet("Sheet1")
        s.add_cell_picture_from_bytes("B2", img)
        copied = b.copy_sheet("Sheet1", "副本")
        p = os.path.join(self.dir, "same.xlsx")
        b.save_as(p)
        fm = assert_wellformed(self, p)
        self.assertIn("_xlfn.DISPIMG", fm["xl/worksheets/sheet1.xml"])
        self.assertIn("_xlfn.DISPIMG", fm["xl/worksheets/sheet2.xml"])
        self.assertIn("<etc:cellImage>", fm["xl/cellimages.xml"])
        self.assertIn("http://www.wps.cn/officeDocument/2020/cellImage", fm["xl/_rels/workbook.xml.rels"])
        for name in ("Sheet1", copied):
            pics = sc.get_pictures(p, name)
            self.assertEqual(len(pics), 1, name)
            self.assertEqual(pics[0].cell, "B2")
            out = os.path.join(self.dir, "same_" + name + ".png")
            sc.extract_picture(p, name, pics[0].media_path, out)
            with open(out, "rb") as f:
                self.assertEqual(f.read(), img)

        src = os.path.join(self.dir, "src.xlsx")
        dst = os.path.join(self.dir, "dst.xlsx")
        sc.create_workbook().save_as(src)
        sc.create_workbook().save_as(dst)
        bs = sc.open_workbook(src)
        bs.sheet("Sheet1").add_cell_picture_from_bytes("B2", img)
        bs.save()
        sc.copy_sheet(src, dst, "Sheet1", "Copied")
        fm2 = assert_wellformed(self, dst)
        self.assertIn("<etc:cellImage>", fm2["xl/cellimages.xml"])
        pics = sc.get_pictures(dst, "Copied")
        self.assertEqual(len(pics), 1)
        out2 = os.path.join(self.dir, "cross.png")
        sc.extract_picture(dst, "Copied", pics[0].media_path, out2)
        with open(out2, "rb") as f:
            self.assertEqual(f.read(), img)


if __name__ == "__main__":
    unittest.main()
