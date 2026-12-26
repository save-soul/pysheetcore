"""Parity, security, round-trip and new-API regression tests."""

from __future__ import annotations

import datetime as dt
import os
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
from _paths import FIXTURE_DIR, FIXTURE_PNG

try:
    import openpyxl
except ImportError:
    openpyxl = None

GO_CLI = os.environ.get("SHEETCORE_GO_CLI", "")


def parts(path: str) -> dict[str, bytes]:
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist()}


def assert_wellformed(tc: unittest.TestCase, path: str) -> dict[str, bytes]:
    fm = parts(path)
    for n, v in fm.items():
        if n.endswith((".xml", ".rels", ".vml")):
            try:
                ET.fromstring(v)
            except ET.ParseError as e:
                tc.fail(f"{n} 非良构 XML: {e}\n{v[:600]!r}")
    return fm


class Base(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.mkdtemp(prefix="sheetcore_par_")
        self.p = os.path.join(self.dir, "wb.xlsx")
        sc.create_workbook().save_as(self.p)

    def tearDown(self):
        shutil.rmtree(self.dir, ignore_errors=True)


class TestNewApis(Base):
    def test_rows_copy_style_visibility_protection(self):
        b = sc.open_workbook(self.p)
        s = b.sheet("Sheet1")
        s.set_range("A1:C2", [["名称", 12, True], ["中文", 3.5, False]])
        s.set_cell_style("A1", sc.Style(font=sc.FontStyle(bold=True)))
        s.copy_style("A1", "C2")
        self.assertEqual(s.get_cell_style("C2").font.bold, True)
        self.assertEqual(b.sheet("Sheet1").get_rows(), [["名称", "12", "TRUE"], ["中文", "3.5", "FALSE"]])
        b.set_sheet_visible("Sheet1", sc.SHEET_HIDDEN)
        self.assertEqual(b.get_sheet_visible("Sheet1"), sc.SHEET_HIDDEN)
        b.protect_workbook("secret")
        wp = b.get_workbook_protection()
        self.assertTrue(wp.lock_structure)
        self.assertEqual(wp.password_hash, "DAA7")
        b.save()
        assert_wellformed(self, self.p)
        b2 = sc.open_workbook(self.p)
        self.assertEqual(b2.get_sheet_visible("Sheet1"), sc.SHEET_HIDDEN)
        self.assertEqual(b2.get_workbook_protection().password_hash, "DAA7")
        b2.set_sheet_visible("Sheet1", sc.SHEET_VISIBLE)
        b2.unprotect_workbook()
        b2.save()
        assert_wellformed(self, self.p)
        with self.assertRaises(sc.SheetCoreError):
            sc.open_workbook(self.p).set_sheet_visible("Sheet1", "bogus")

    def test_conditional_format_rules_and_stream_reader(self):
        b = sc.open_workbook(self.p)
        s = b.sheet("Sheet1")
        s.set_conditional_format_rules("A1:A10", [
            sc.ConditionalFormatRule("A1:A10", "cellIs", "10", 1,
                                     style=sc.Style(font=sc.FontStyle(bold=True))),
            sc.ConditionalFormatRule("A1:A10", "cellIs", "20", 2,
                                     style=sc.Style(font=sc.FontStyle(italic=True))),
        ])
        b.save()
        fm = assert_wellformed(self, self.p)
        self.assertEqual(fm["xl/worksheets/sheet1.xml"].count(b"<cfRule"), 2)
        self.assertEqual(len(s.get_conditional_formats()), 2)

        sp = os.path.join(self.dir, "stream.xlsx")
        with sc.new_stream_writer(sp) as sw:
            sw.append_row(["标题", 123, True, sc.time_cell(dt.datetime(2026, 1, 2, 3, 4, 5))])
            sw.append_row([None, "中文 & <标签>", 4.5])
        assert_wellformed(self, sp)
        with sc.open_reader(sp) as sr:
            rows = list(sr.iter_rows())
        self.assertEqual(rows[0][0], "标题")
        self.assertEqual(rows[0][1], 123)
        self.assertEqual(rows[0][3], dt.datetime(2026, 1, 2, 3, 4, 5, tzinfo=dt.timezone.utc))
        self.assertEqual(rows[1][1], "中文 & <标签>")
        self.assertEqual(list(sc.stream_rows(sp)), rows)


class TestSecurityAndEscaping(Base):
    def test_xml_special_chars_everywhere(self):
        payload = 'A&B<>"\'\n\t中😀'
        b = sc.open_workbook(self.p)
        s = b.sheet("Sheet1")
        s.set_cell_value("A1", payload)
        s.set_cell_inline("B1", payload)
        s.set_cell_formula("C1", 'CONCAT("A&B", "C<D")')
        s.add_comment("A1", payload, payload)
        s.add_hyperlink("D1", "https://example.com/?a=1&b=<2>", payload)
        s.add_data_validation_list("E1:E3", ["甲&乙", "<丙>"])
        s.set_conditional_format("F1:F3", "cellIs", '"<&>"', 1,
                                 sc.Style(font=sc.FontStyle(bold=True)))
        b.set_doc_props({"title": payload, "creator": payload})
        b.set_defined_name("N_名", "Sheet1!$A$1")
        b.save()
        assert_wellformed(self, self.p)
        self.assertEqual(s.get_cell_value("A1"), payload)
        self.assertEqual(s.get_cell_value("B1"), payload)
        self.assertEqual(s.get_cell_formula("C1"), 'CONCAT("A&B", "C<D")')
        self.assertEqual(s.get_comment("A1"), payload)
        self.assertEqual(b.get_props().get("dc:title"), payload)
        if openpyxl:
            ws = openpyxl.load_workbook(self.p)["Sheet1"]
            self.assertEqual(ws["A1"].value, payload)
            self.assertEqual(ws["A1"].comment.text, payload)
            self.assertEqual(ws["C1"].value, '=CONCAT("A&B", "C<D")')

    def test_illegal_xml_chars_stripped(self):
        b = sc.open_workbook(self.p)
        s = b.sheet("Sheet1")
        s.set_cell_value("A1", "ok\x00\x01\x0b\x0c\x1f中")
        s.set_cell_inline("A2", "ok\x00\x07<&>")
        b.save()
        assert_wellformed(self, self.p)
        self.assertEqual(s.get_cell_value("A1"), "ok中")
        self.assertEqual(s.get_cell_value("A2"), "ok<&>")

    def test_invalid_refs_rejected(self):
        b = sc.open_workbook(self.p)
        s = b.sheet("Sheet1")
        for bad in ("", "A0", "A1048577", "XFE1", "1A", "$$A$1"):
            with self.assertRaises(sc.SheetCoreError):
                s.set_cell_value(bad, "x")
        with self.assertRaises(sc.SheetCoreError):
            sc.open_workbook(self.p).add_sheet("坏:名/字")


class TestFormulaShift(Base):
    def test_insert_delete_rows_cols_formula_shift(self):
        b = sc.open_workbook(self.p)
        s = b.sheet("Sheet1")
        s.set_cell_value("A1", 1)
        s.set_cell_value("B2", 2)
        s.set_cell_formula("C1", '=SUM(A1:B2)+COUNTIF(A:A,"A1")+A$1+$B2+NOTAFUNC(1)')
        s.insert_rows(2, 1)
        f1 = s.get_cell_formula("C1")
        self.assertIn('"A1"', f1)  # string literal untouched
        self.assertIn("A1", f1)
        s.remove_rows(2, 1)
        s.insert_cols(1, 1)
        f2 = s.get_cell_formula("D1")
        self.assertIn('"A1"', f2)
        b.save()
        assert_wellformed(self, self.p)


class TestWpsRoundTrip(Base):
    @unittest.skipUnless(FIXTURE_PNG, "Go fixture PNG not available")
    def test_alternate_content_preserved(self):
        with open(FIXTURE_PNG, "rb") as f:
            data = f.read()
        b = sc.open_workbook(self.p)
        s = b.sheet("Sheet1")
        s.add_cell_picture_from_bytes("B2", data)
        s.add_picture_from_bytes(data, cell="D4")
        b.save()
        fm = assert_wellformed(self, self.p)
        self.assertIn(b"<mc:AlternateContent>", fm["xl/worksheets/sheet1.xml"])
        self.assertIn(b"<x14:picture>", fm["xl/worksheets/sheet1.xml"])
        # Round-trip again and check byte-stable sheet XML
        orig = fm["xl/worksheets/sheet1.xml"]
        b2 = sc.open_workbook(self.p)
        b2.save()
        self.assertEqual(parts(self.p)["xl/worksheets/sheet1.xml"], orig)


class TestRealFixtures(Base):
    @unittest.skipUnless(FIXTURE_DIR, "Go fixtures not available")
    def test_read_edit_all_fixtures(self):
        fix_dir = FIXTURE_DIR
        for name in ("full.xlsx", "grid.xlsx", "src1.xlsx", "src2.xlsx", "target.xlsx"):
            src = os.path.join(fix_dir, name)
            if not os.path.isfile(src):
                continue
            dst = os.path.join(self.dir, "edited_" + name)
            shutil.copyfile(src, dst)
            b = sc.open_workbook(dst)
            s = b.sheet(1)
            s.set_cell_value("A1", " Edited & <test> ")
            s.set_cell_style("A1", sc.Style(font=sc.FontStyle(bold=True)))
            b.save()
            assert_wellformed(self, dst)
            self.assertEqual(s.get_cell_value("A1"), " Edited & <test> ")
            if openpyxl:
                wb = openpyxl.load_workbook(dst)
                self.assertEqual(wb.worksheets[0]["A1"].value, " Edited & <test> ")
                self.assertTrue(wb.worksheets[0]["A1"].font.bold)


@unittest.skipUnless(GO_CLI and os.path.isfile(GO_CLI), "Go CLI not configured")
class TestGoCliParity(Base):
    def _run_go(self, *args):
        r = subprocess.run([GO_CLI, *args], capture_output=True, text=True)
        self.assertEqual(r.returncode, 0, f"Go CLI 失败: {r.stderr}")

    def test_setcell_insert_copy_parity(self):
        go_p = os.path.join(self.dir, "go.xlsx")
        py_p = os.path.join(self.dir, "py.xlsx")
        shutil.copyfile(self.p, go_p)
        shutil.copyfile(self.p, py_p)
        self._run_go("setcell", go_p, "Sheet1", "A1", "hello&<>", "--type", "str")
        self._run_go("setcell", go_p, "Sheet1", "B1", "42", "--type", "num")
        self._run_go("setcell", go_p, "Sheet1", "C1", "SUM(A1:B1)", "--type", "formula")
        self._run_go("rows", "insert", go_p, "Sheet1", "1", "1")
        self._run_go("copy", go_p, go_p, "Sheet1", "--name", "Sheet1_Copy")
        sc.set_cell_str(py_p, "Sheet1", "A1", "hello&<>")
        sc.set_cell_numeric(py_p, "Sheet1", "B1", 42)
        sc.set_cell_formula(py_p, "Sheet1", "C1", "SUM(A1:B1)")
        sc.insert_rows(py_p, "Sheet1", 1, 1)
        sc.copy_sheet(py_p, py_p, "Sheet1", "Sheet1_Copy")
        assert_wellformed(self, go_p)
        assert_wellformed(self, py_p)
        self.assertEqual(sc.get_sheet_list(go_p), sc.get_sheet_list(py_p))
        for sname in sc.get_sheet_list(go_p):
            for ref in ("A1", "A2", "B2", "C2"):
                self.assertEqual(sc.get_cell_value(go_p, sname, ref),
                                 sc.get_cell_value(py_p, sname, ref), (sname, ref))
        if openpyxl:
            for f in (go_p, py_p):
                wb = openpyxl.load_workbook(f)
                self.assertEqual(wb["Sheet1_Copy"]["A2"].value, "hello&<>")
                self.assertEqual(wb["Sheet1_Copy"]["C2"].value, "=SUM(A2:B2)")

    def test_merge_and_cols_parity(self):
        go_p = os.path.join(self.dir, "go_merge.xlsx")
        py_p = os.path.join(self.dir, "py_merge.xlsx")
        src = os.path.join(self.dir, "src.xlsx")
        sc.create_workbook().save_as(src)
        sc.set_cell_value(self.p, "Sheet1", "A1", "target")
        sc.set_cell_value(src, "Sheet1", "A1", "incoming")
        shutil.copyfile(self.p, go_p)
        shutil.copyfile(self.p, py_p)
        self._run_go("merge", go_p, src + ":Sheet1")
        self._run_go("cols", "insert", go_p, "Sheet1", "1", "1")
        sc.merge_workbook(py_p, [(src, "Sheet1")])
        sc.insert_cols(py_p, "Sheet1", 1, 1)
        assert_wellformed(self, go_p)
        assert_wellformed(self, py_p)
        self.assertEqual(sc.get_sheet_list(go_p), sc.get_sheet_list(py_p))
        self.assertEqual(sc.get_cell_value(go_p, "Sheet1", "B1"), sc.get_cell_value(py_p, "Sheet1", "B1"))
        for name in sc.get_sheet_list(go_p)[1:]:
            self.assertEqual(sc.get_cell_value(go_p, name, "B1"), sc.get_cell_value(py_p, name, "B1"))


if __name__ == "__main__":
    unittest.main()
