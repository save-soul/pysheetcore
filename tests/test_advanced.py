"""Tests for the extended capabilities: advanced charts, chartsheets, formula
recalculation, SVG export, analytics, DEVMODE synthesis and pivot tables.
"""

from __future__ import annotations

import os
import struct
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import sheetcore as sc
from test_regressions import assert_wellformed


class AdvancedTests(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.mkdtemp()
        self.p = os.path.join(self.dir, "wb.xlsx")
        sc.create_workbook().save_as(self.p)

    def test_advanced_chart_features(self):
        sc.add_chart(self.p, "Sheet1", sc.ChartOptions(
            type=sc.CHART_BAR, title="组合图", data_table=True,
            plots=[
                sc.ChartPlot(type=sc.CHART_BAR, series=[sc.ChartSeries(
                    name="产值", values="Sheet1!$B$2:$B$7",
                    trendline=sc.TrendlineOptions(type="linear", disp_equation=True))]),
                sc.ChartPlot(type=sc.CHART_LINE, secondary=True, series=[sc.ChartSeries(
                    name="增长率", values="Sheet1!$C$2:$C$7")]),
            ]))
        fm = assert_wellformed(self, self.p)
        chart = next(v for k, v in fm.items()
                     if k.startswith("xl/charts/chart") and k.endswith(".xml"))
        for want in ("<c:barChart>", "<c:lineChart>", '<c:trendlineType val="linear"/>',
                     '<c:dispEq val="1"/>', "<c:dTable>", '<c:axId val="3"/>',
                     '<c:axPos val="r"/>'):
            self.assertIn(want, chart)
        self.assertLess(chart.index("<c:trendline>"), chart.index("<c:val>"))

    def test_chartsheet_creation(self):
        b = sc.open_workbook(self.p)
        name = b.add_chartsheet("销售图表", sc.ChartOptions(
            type=sc.CHART_BAR, series=[sc.ChartSeries(name="x", values="Sheet1!$B$2:$B$7")]))
        b.save()
        self.assertEqual(name, "销售图表")
        self.assertTrue(sc.is_chartsheet(self.p, name))
        self.assertFalse(sc.is_chartsheet(self.p, "Sheet1"))
        fm = assert_wellformed(self, self.p)
        cs = next(v for k, v in fm.items()
                  if k.startswith("xl/chartsheets/") and k.endswith(".xml") and "_rels" not in k)
        self.assertIn('<drawing r:id=', cs)
        self.assertIn("/relationships/chartsheet", fm["xl/_rels/workbook.xml.rels"])
        self.assertNotIn('type="chartsheet"', fm["xl/workbook.xml"])

    def test_recalculate(self):
        b = sc.open_workbook(self.p)
        s = b.sheet("Sheet1")
        for i, v in enumerate([10, 20, 30], 1):
            s.set_cell_value(f"A{i}", v)
        s.set_cell_value("B1", "hello")
        for ref, f in (("C1", "SUM(A1:A3)"), ("C2", "AVERAGE(A1:A3)*2"),
                       ("C3", 'IF(SUM(A1:A3)>50,"ok","no")'),
                       ("C4", 'B1&"-"&ROUND(PI(),2)'), ("C5", "A1/0"),
                       ("C6", "UNKNOWNFN(A1)")):
            s.set_cell_formula(ref, f)
        b.save()
        rep = sc.recalculate(self.p)
        self.assertEqual(rep.formulas, 6)
        self.assertEqual(rep.rewritten, 5)
        self.assertEqual(rep.unsupported.get("UNKNOWNFN"), 1)
        rows = sc.get_sheet_data(self.p, "Sheet1")
        self.assertEqual(rows[0][2], 60)
        self.assertEqual(rows[1][2], 40)
        self.assertEqual(rows[2][2], "ok")
        self.assertEqual(rows[3][2], "hello-3.14")
        self.assertEqual(rows[4][2], "#DIV/0!")
        self.assertEqual(rows[5][2], "=UNKNOWNFN(A1)")
        fm = assert_wellformed(self, self.p)
        self.assertIn("<f>SUM(A1:A3)</f><v>60</v>", fm["xl/worksheets/sheet1.xml"])

    def test_recalculate_sheet_scoped(self):
        sc.new_sheet(self.p, "Other")
        sc.set_cell_formula(self.p, "Sheet1", "A1", "1+1")
        sc.set_cell_formula(self.p, "Other", "A1", "2+2")
        import zipfile
        with zipfile.ZipFile(self.p) as z:
            before = z.read("xl/worksheets/sheet2.xml")
        rep = sc.recalculate_sheet(self.p, "Sheet1")
        self.assertEqual(rep.rewritten, 1)
        with zipfile.ZipFile(self.p) as z:
            self.assertEqual(z.read("xl/worksheets/sheet2.xml"), before)

    def test_svg_export(self):
        s = sc.open_workbook(self.p).sheet("Sheet1")
        s.set_range("A1:B4", [["月份", "数值"], ["1月", 10], ["2月", 20], ["3月", 30]])
        s.add_chart(sc.ChartOptions(
            type=sc.CHART_BAR, title="月度",
            series=[sc.ChartSeries(name="数值", categories="Sheet1!$A$2:$A$4",
                                   values="Sheet1!$B$2:$B$4")]))
        # 复用对象式保存
        b = s.book
        b.save()
        self.assertEqual(len(sc.chart_parts(self.p)), 1)
        svg = sc.export_chart_svg(self.p)
        ET.fromstring(svg)
        for want in ("<svg", "<rect", "月度", "数值", "1月"):
            self.assertIn(want, svg)
        self.assertGreaterEqual(svg.count("<rect"), 5)

    def test_analytics(self):
        b = sc.open_workbook(self.p)
        b.sheet("Sheet1").set_range("A1:C4", [
            ["地区", "月份", "金额"], ["华东", "1月", 100], ["华东", "2月", 200],
            ["华南", "1月", 50]])
        b.save()
        view = sc.read_table(self.p)
        self.assertEqual(view.columns, ["地区", "月份", "金额"])
        self.assertEqual(view.summarize()["金额"]["sum"], 350)
        self.assertEqual(view.group_by("地区", {"金额": "sum"}),
                         [{"地区": "华东", "金额": 300.0}, {"地区": "华南", "金额": 50.0}])
        self.assertEqual(len(view.filter(lambda r: r["金额"] > 80).to_records()), 2)
        csv_path = os.path.join(self.dir, "out.csv")
        view.to_csv(csv_path)
        out = os.path.join(self.dir, "out.xlsx")
        sc.from_csv(csv_path, out)
        self.assertEqual(sc.get_sheet_data(out, "Sheet1")[0], ["地区", "月份", "金额"])

    def test_devmode_synthesis(self):
        data = sc.new_printer_settings(sc.PrinterOptions(
            device_name="Test Printer", orientation=2, copies=3))
        self.assertEqual(len(data), 224)
        self.assertEqual(struct.unpack_from("<I", data)[0], 220)
        self.assertEqual(struct.unpack_from("<H", data, 4 + 68)[0], 220)
        part = sc.set_devmode(self.p, "Sheet1", data)
        self.assertTrue(part.startswith("xl/printerSettings/"))
        fm = assert_wellformed(self, self.p)
        self.assertIn('Extension="bin"', fm["[Content_Types].xml"])
        self.assertIn("r:id=", fm["xl/worksheets/sheet1.xml"])

    def test_pivot_table_and_copy_remap(self):
        b = sc.open_workbook(self.p)
        b.sheet("Sheet1").set_range("A1:C4", [
            ["地区", "月份", "金额"], ["华东", "1月", 100],
            ["华东", "2月", 200], ["华南", "1月", 50]])
        b.save()
        sc.add_pivot_table(self.p, sc.PivotOptions(
            source_sheet="Sheet1", source_ref="A1:C4", dest_ref="E1",
            row_fields=["地区"], data_fields=["金额"]))
        infos = sc.get_pivot_tables(self.p)
        self.assertEqual(len(infos), 1)
        self.assertEqual(infos[0].cache_id, 1)
        self.assertEqual(infos[0].row_fields, ["地区"])
        self.assertEqual(infos[0].data_fields[0].field, "金额")
        fm = assert_wellformed(self, self.p)
        for prefix in ("xl/pivotTables/pivotTable1.xml",
                       "xl/pivotCache/pivotCacheDefinition1.xml",
                       "xl/pivotCache/pivotCacheRecords1.xml"):
            self.assertIn(prefix, fm)
        self.assertIn('<pivotCache cacheId="1"', fm["xl/workbook.xml"])
        b2 = sc.open_workbook(self.p)
        b2.copy_sheet("Sheet1", "副本")
        b2.save()
        with __import__("zipfile").ZipFile(self.p) as z:
            ids = __import__("re").findall(
                rb'<pivotCache[^>]*cacheId="(\d+)"', z.read("xl/workbook.xml"))
            pts = [k for k in z.namelist()
                   if k.startswith("xl/pivotTables/") and k.endswith(".xml")]
        self.assertEqual(len(ids), 2)
        self.assertEqual(len(set(ids)), 2)
        self.assertEqual(len(pts), 2)
        assert_wellformed(self, self.p)


if __name__ == "__main__":
    unittest.main()
