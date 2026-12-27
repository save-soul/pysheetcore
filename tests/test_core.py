"""Core API, Go-parity bug regressions, XML injection and fidelity tests."""

from __future__ import annotations

import os
import re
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


def assert_all_xml_wellformed(test: unittest.TestCase, path: str) -> dict[str, str]:
    fm = parts(path)
    for name, content in fm.items():
        if name.endswith((".xml", ".rels", ".vml")):
            try:
                ET.fromstring(content)
            except ET.ParseError as e:
                test.fail(f"部件 {name} 不是良构 XML: {e}\n{content[:800]}")
    return fm


class BaseCase(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.mkdtemp(prefix="sheetcore_test_")
        self.path = os.path.join(self.dir, "wb.xlsx")

    def tearDown(self):
        shutil.rmtree(self.dir, ignore_errors=True)

    def blank(self, path: str | None = None) -> str:
        path = path or self.path
        sc.create_workbook().save_as(path)
        return path


class TestCoordsAndCells(BaseCase):
    def test_coordinate_helpers(self):
        self.assertEqual(sc.column_name_to_number("AK"), 37)
        self.assertEqual(sc.column_number_to_name(37), "AK")
        self.assertEqual(sc.cell_name_to_coordinates("AK74"), (37, 74))
        self.assertEqual(sc.coordinates_to_cell_name(37, 74), "AK74")
        self.assertEqual(sc.coordinates_to_cell_name(37, 74, True), "$AK$74")
        self.assertEqual(sc.split_cell_name("AK74"), ("AK", 74))
        self.assertEqual(sc.join_cell_name("ak", 74), "AK74")
        with self.assertRaises(sc.SheetCoreError):
            sc.column_name_to_number("")
        with self.assertRaises(sc.SheetCoreError):
            sc.cell_name_to_coordinates("A0")

    def test_cell_value_types(self):
        b = sc.create_workbook()
        s = b.sheet("Sheet1")
        s.set_cell_value("A1", "hello & <world>")
        s.set_cell_value("A2", 42)
        s.set_cell_value("A3", 3.5)
        s.set_cell_value("A4", True)
        s.set_cell_value("A5", False)
        s.set_cell_formula("A6", "=SUM(A2:A3)")
        s.set_cell_inline("A7", "inline \"text\"")
        s.set_cell_bool("A8", True)
        s.set_cell_int("A9", -7)
        s.set_cell_numeric("A10", 1.25)
        s.set_cell_time("A11", __import__("datetime").date(2026, 1, 1))
        b.save_as(self.path)
        assert_all_xml_wellformed(self, self.path)
        b2 = sc.open_workbook(self.path)
        s2 = b2.sheet("Sheet1")
        self.assertEqual(s2.get_cell_value("A1"), "hello & <world>")
        self.assertEqual(s2.get_cell_value("A2"), 42)
        self.assertEqual(s2.get_cell_value("A3"), 3.5)
        self.assertIs(s2.get_cell_value("A4"), True)
        self.assertIs(s2.get_cell_value("A5"), False)
        self.assertEqual(s2.get_cell_formula("A6"), "SUM(A2:A3)")
        self.assertEqual(s2.get_cell_value("A7"), 'inline "text"')
        self.assertEqual(s2.get_cell_type("A6"), "formula")
        self.assertEqual(s2.get_cell_value("A9"), -7)
        self.assertEqual(s2.get_cell_value("A10"), 1.25)
        self.assertIsInstance(s2.get_cell_value("A11"), (int, float))
        if openpyxl:
            ws = openpyxl.load_workbook(self.path)["Sheet1"]
            self.assertEqual(ws["A1"].value, "hello & <world>")
            self.assertEqual(ws["A6"].value, "=SUM(A2:A3)")

    def test_range_read_write_and_object_api(self):
        b = sc.create_workbook()
        s = b.sheet("Sheet1")
        s.range("A1:C2").values = [[1, 2, 3], ["a", "b", "c"]]
        self.assertEqual(s.range("A1:C2").values, [[1, 2, 3], ["a", "b", "c"]])
        self.assertEqual(s.get_sheet_data()[0], [1, 2, 3])
        cell = s.cell("B1")
        self.assertEqual(cell.value, 2)
        cell.value = 99
        self.assertEqual(cell.value, 99)
        s.set_range("D1:E2", [["x", None], [True, 1.5]])
        self.assertEqual(s.get_range("D1:E2"), [["x", None], [True, 1.5]])
        b.save_as(self.path)
        assert_all_xml_wellformed(self, self.path)

    def test_sheet_lifecycle(self):
        p = self.blank()
        idx = sc.new_sheet(p, "数据")
        self.assertEqual(idx, 2)
        sc.rename_sheet(p, "数据", "汇总")
        self.assertEqual(sc.get_sheet_list(p), ["Sheet1", "汇总"])
        sc.move_sheet(p, "汇总", 1)
        self.assertEqual(sc.get_sheet_list(p), ["汇总", "Sheet1"])
        self.assertEqual(sc.get_sheet_index(p, "Sheet1"), 2)
        self.assertTrue(sc.sheet_exists(p, "汇总"))
        sc.delete_sheet(p, "Sheet1")
        self.assertEqual(sc.get_sheet_list(p), ["汇总"])
        with self.assertRaises(sc.SheetCoreError):
            sc.delete_sheet(p, "汇总")
        assert_all_xml_wellformed(self, p)

    def test_sheet_name_validation(self):
        b = sc.create_workbook()
        for bad in ("", "a" * 32, "a/b", "a?b", "a*b", "a[b]", "a:b"):
            with self.assertRaises(sc.SheetCoreError):
                b.add_sheet(bad)
        s = b.add_sheet('A&B<>"')
        b.save_as(self.path)
        self.assertIn('A&amp;B&lt;&gt;&quot;', parts(self.path)["xl/workbook.xml"])
        assert_all_xml_wellformed(self, self.path)


class TestGoBugRegressions(BaseCase):
    """Every bug found and fixed in the Go implementation must stay fixed."""

    def test_bug1_outline_summary_existing_sheetpr(self):
        b = sc.create_workbook()
        s = b.sheet("Sheet1")
        s.xml = s.xml.replace("<sheetData", '<sheetPr><outlinePr summaryBelow="1"/></sheetPr><sheetData', 1)
        b.save_as(self.path)
        b2 = sc.open_workbook(self.path)
        b2.sheet("Sheet1").set_outline_summary(False)
        b2.save()
        fm = assert_all_xml_wellformed(self, self.path)
        ws = fm["xl/worksheets/sheet1.xml"]
        self.assertEqual(ws.count("<sheetPr"), 1)
        self.assertEqual(ws.count("<outlinePr"), 1)
        self.assertIn('summaryBelow="0"', ws)
        if openpyxl:
            wb = openpyxl.load_workbook(self.path)
            self.assertEqual(wb["Sheet1"].sheet_properties.outlinePr.summaryBelow, False)

    def test_bug1_outline_summary_self_closing_sheetpr(self):
        b = sc.create_workbook()
        s = b.sheet("Sheet1")
        s.xml = s.xml.replace("<sheetData", '<sheetPr/><sheetData', 1)
        b.save_as(self.path)
        b2 = sc.open_workbook(self.path)
        b2.sheet("Sheet1").set_outline_summary(False)
        b2.save()
        fm = assert_all_xml_wellformed(self, self.path)
        ws = fm["xl/worksheets/sheet1.xml"]
        self.assertEqual(ws.count("<sheetPr"), 1)
        self.assertEqual(ws.count("<outlinePr"), 1)

    def test_bug2_named_style_misaligned_xfs(self):
        p = self.blank()
        fm = parts(p)
        st = fm["xl/styles.xml"]
        st = st.replace('<fonts count="1">', '<fonts count="2">', 1)
        st = st.replace("</fonts>", '<font><b/><sz val="11"/><name val="Calibri"/></font></fonts>', 1)
        st = st.replace(
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>',
            '<cellStyleXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>'
            '<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>', 1)
        st = st.replace(
            f'<cellXfs count="1">{sc._pkg.DEFAULT_XF}</cellXfs>',
            '<cellXfs count="3">'
            f'{sc._pkg.DEFAULT_XF}'
            '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
            '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>', 1)
        fm["xl/styles.xml"] = st
        with zipfile.ZipFile(p, "w") as z:
            for k, v in fm.items():
                z.writestr(k, v)
        b = sc.open_workbook(p)
        s = b.sheet("Sheet1")
        s.set_cell_str("A1", "hello")
        s.new_named_style("强调", sc.Style(font=sc.FontStyle(italic=True)))
        s.set_named_style("A1", "强调")
        b.save()
        fm2 = assert_all_xml_wellformed(self, p)
        import re
        m = re.search(r'<c r="A1"[^>]*\bs="(\d+)"', fm2["xl/worksheets/sheet1.xml"])
        self.assertIsNotNone(m)
        xfs = sc._styles.extract_block_xfs(fm2["xl/styles.xml"], "cellXfs")
        xf = xfs[int(m.group(1))]
        font_id = int(sc._xml.attr_of(xf, "fontId"))
        fonts = sc._styles.extract_items(sc._styles.extract_block(fm2["xl/styles.xml"], "fonts"), "font")
        self.assertIn("<i/>", fonts[font_id])
        self.assertNotIn("<b/>", fonts[font_id])

    def test_bug3_cross_book_named_style_xfid_remap(self):
        src = os.path.join(self.dir, "src.xlsx")
        dst = os.path.join(self.dir, "dst.xlsx")
        sf = parts(self.blank(src))
        st = sf["xl/styles.xml"]
        st = st.replace('<fonts count="1">', '<fonts count="2">', 1)
        st = st.replace("</fonts>", "<font><i/></font></fonts>", 1)
        st = st.replace(
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>',
            '<cellStyleXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>'
            '<xf numFmtId="0" fontId="1" fillId="0" borderId="0"/></cellStyleXfs>', 1)
        st = st.replace("</styleSheet>", '<cellStyles count="1"><cellStyle name="强调" xfId="1"/></cellStyles></styleSheet>', 1)
        sf["xl/styles.xml"] = st
        with zipfile.ZipFile(src, "w") as z:
            for k, v in sf.items():
                z.writestr(k, v)
        df = parts(self.blank(dst))
        dt = df["xl/styles.xml"].replace(
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>',
            '<cellStyleXfs count="3">'
            '<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>'
            '<xf numFmtId="1" fontId="0" fillId="0" borderId="0"/>'
            '<xf numFmtId="2" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>', 1)
        df["xl/styles.xml"] = dt
        with zipfile.ZipFile(dst, "w") as z:
            for k, v in df.items():
                z.writestr(k, v)
        sc.copy_sheet(src, dst, "Sheet1", "Copied")
        fm = assert_all_xml_wellformed(self, dst)
        style_xfs = sc._styles.extract_block_xfs(fm["xl/styles.xml"], "cellStyleXfs")
        m = re.search(r'<cellStyle\b[^>]*name="强调"[^>]*xfId="(\d+)"', fm["xl/styles.xml"])
        self.assertIsNotNone(m)
        idx = int(m.group(1))
        self.assertLess(idx, len(style_xfs))
        self.assertIn('<font><i/></font>', fm["xl/styles.xml"])

    def test_bug4_formula_shift_with_rc_literal(self):
        p = self.blank()
        sc.set_cell_formula(p, "Sheet1", "A2", 'SUM(A1)+LEN("RC")')
        sc.set_cell_formula(p, "Sheet1", "A3", 'SUM(A1)+LEN("OK")')
        sc.insert_rows(p, "Sheet1", 1, 1)
        fm = assert_all_xml_wellformed(self, p)
        fs = re.findall(r"<f[^>]*>(.*?)</f>", fm["xl/worksheets/sheet1.xml"])
        self.assertEqual(len(fs), 2)
        for f in fs:
            self.assertIn("SUM(A2)", f)
            self.assertIn('LEN(&quot;RC&quot;)' if "RC" in f else 'LEN(&quot;OK&quot;)', f)

    def test_bug5_xml_escaped_string_literal(self):
        p = self.blank()
        sc.set_cell_formula(p, "Sheet1", "A2", 'SUM(A1)+LEN("A1")')
        sc.insert_rows(p, "Sheet1", 1, 1)
        fm = assert_all_xml_wellformed(self, p)
        f = re.search(r"<f[^>]*>(.*?)</f>", fm["xl/worksheets/sheet1.xml"]).group(1)
        self.assertIn("SUM(A2)", f)
        self.assertIn("&quot;A1&quot;", f)


class TestFormulaAndRowColOps(BaseCase):
    def test_formula_absolute_and_range_shift(self):
        p = self.blank()
        sc.set_cell_formula(p, "Sheet1", "B2", "SUM($A$1:A2)+A1:B2")
        sc.insert_rows(p, "Sheet1", 1, 2)
        fm = assert_all_xml_wellformed(self, p)
        f = re.search(r"<f[^>]*>(.*?)</f>", fm["xl/worksheets/sheet1.xml"]).group(1)
        self.assertIn("$A$1", f)
        self.assertIn("A4", f)

    def test_insert_delete_rows_and_cols(self):
        p = self.blank()
        sc.set_range(p, "Sheet1", "A1:C3", [[1, 2, 3], [4, 5, 6], [7, 8, 9]])
        sc.set_cell_formula(p, "Sheet1", "D2", "SUM(A2:C2)")
        sc.insert_rows(p, "Sheet1", 2, 1)
        self.assertEqual(sc.get_range(p, "Sheet1", "A1:D4"),
                         [[1, 2, 3, None], [None, None, None, None],
                          [4, 5, 6, "=SUM(A3:C3)"], [7, 8, 9, None]])
        sc.remove_rows(p, "Sheet1", 2, 1)
        self.assertEqual(sc.get_range(p, "Sheet1", "A1:C3"), [[1, 2, 3], [4, 5, 6], [7, 8, 9]])
        sc.insert_cols(p, "Sheet1", 2, 1)
        self.assertEqual(sc.get_range(p, "Sheet1", "A1:D3"),
                         [[1, None, 2, 3], [4, None, 5, 6], [7, None, 8, 9]])
        sc.remove_cols(p, "Sheet1", 2, 1)
        self.assertEqual(sc.get_range(p, "Sheet1", "A1:C3"), [[1, 2, 3], [4, 5, 6], [7, 8, 9]])
        assert_all_xml_wellformed(self, p)

    def test_merge_and_move_range(self):
        p = self.blank()
        sc.set_range(p, "Sheet1", "A1:B2", [[1, 2], [3, 4]])
        sc.merge_cells(p, "Sheet1", "D1:E2")
        self.assertEqual(sc.get_merge_cells(p, "Sheet1"), ["D1:E2"])
        sc.unmerge_cells(p, "Sheet1", "D1:E2")
        self.assertEqual(sc.get_merge_cells(p, "Sheet1"), [])
        sc.move_range(p, "Sheet1", "A1:B2", "C1")
        self.assertEqual(sc.get_range(p, "Sheet1", "C1:D2"), [[1, 2], [3, 4]])
        self.assertEqual(sc.get_range(p, "Sheet1", "A1:B2"), [[None, None], [None, None]])
        assert_all_xml_wellformed(self, p)


class TestXMLInjectionResistance(BaseCase):
    PAYLOADS = [
        "</v><evil/>",
        "</v>&amp;<evil/>",
        'x" y="injected',
        "]]><![CDATA[<evil/>]]>",
        "<!--evil--><evil/>",
        "A\x00B\x08C\x1fD",
    ]

    def test_injection_all_write_points(self):
        for payload in self.PAYLOADS:
            with self.subTest(payload=repr(payload)):
                p = os.path.join(self.dir, "inj.xlsx")
                b = sc.create_workbook()
                s = b.sheet("Sheet1")
                s.set_cell_str("A1", payload)
                s.set_cell_inline("A2", payload)
                s.set_cell_formula("A3", f'LEN("{payload}")')
                b.set_defined_name("N_" + payload[:3], "Sheet1!$A$1")
                b.set_doc_props({"title": payload})
                s.add_comment("B1", payload, payload)
                s.add_hyperlink("C1", "https://example.com/?q=" + payload.replace(" ", ""), payload)
                s.add_data_validation_list("D1", [payload])
                s.set_conditional_format("E1", "containsText", payload, 1,
                                         sc.Style(font=sc.FontStyle(bold=True)))
                s.set_props(sc.SheetProps(tab_color="FFFF0000"))
                s.set_printer_settings(sc.PrinterSettings(
                    header_footer=sc.HeaderFooter(odd_header="&C" + payload)))
                b.save_as(p)
                assert_all_xml_wellformed(self, p)
                # No injected element anywhere
                self.assertNotIn("<evil", "".join(parts(p).values()))
                os.remove(p)


class TestFidelity(BaseCase):
    @unittest.skipUnless(FIXTURE_PNG, "Go fixture PNG not available")
    def test_wps_cell_picture_and_namespaces_preserved(self):
        p = self.blank()
        with open(FIXTURE_PNG, "rb") as f:
            data = f.read()
        b = sc.open_workbook(p)
        b.sheet("Sheet1").add_cell_picture_from_bytes("A1", data)
        b.save()
        fm = assert_all_xml_wellformed(self, p)
        ws = fm["xl/worksheets/sheet1.xml"]
        self.assertIn("_xlfn.DISPIMG", ws)
        self.assertIn("<etc:cellImage>", fm["xl/cellimages.xml"])
        self.assertIn("application/vnd.wps-officedocument.cellimage+xml", fm["[Content_Types].xml"])
        self.assertIn("http://www.wps.cn/officeDocument/2020/cellImage", fm["xl/_rels/workbook.xml.rels"])
        # Now edit a cell and ensure WPS cell-image chain survives untouched
        sc.set_cell_value(p, "Sheet1", "B1", "after")
        fm2 = assert_all_xml_wellformed(self, p)
        ws2 = fm2["xl/worksheets/sheet1.xml"]
        self.assertIn("_xlfn.DISPIMG", ws2)
        self.assertEqual(fm2["xl/cellimages.xml"], fm["xl/cellimages.xml"])
        self.assertEqual(ws2.count("<sheetPr"), ws.count("<sheetPr"))

    def test_openpyxl_generated_real_file(self):
        if openpyxl is None:
            self.skipTest("openpyxl 未安装")
        p = os.path.join(self.dir, "real.xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "数据"
        ws["A1"] = "标题"
        ws["B2"] = 123
        ws["B3"] = "=SUM(B2:B2)"
        ws.sheet_properties.outlinePr.summaryBelow = False
        ws.column_dimensions["A"].width = 18
        ws.freeze_panes = "A2"
        wb.save(p)
        b = sc.open_workbook(p)
        s = b.sheet("数据")
        self.assertEqual(s.get_cell_value("A1"), "标题")
        s.set_cell_value("C2", "新增")
        s.set_outline_summary(True)
        b.save()
        assert_all_xml_wellformed(self, p)
        wb2 = openpyxl.load_workbook(p)
        self.assertEqual(wb2["数据"]["C2"].value, "新增")
        self.assertEqual(wb2["数据"]["A1"].value, "标题")
        self.assertEqual(wb2["数据"].sheet_properties.outlinePr.summaryBelow, True)


if __name__ == "__main__":
    unittest.main()
