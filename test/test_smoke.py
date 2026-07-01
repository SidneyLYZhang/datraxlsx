"""端到端冒烟测试。"""
import os
import shutil
import tempfile
import unittest

import pandas as pd
from openpyxl import load_workbook

import datraxlsx
from datraxlsx import ExcelWriter


class TestSmoke(unittest.TestCase):
    def setUp(self):
        self.tmpdir = tempfile.mkdtemp()
        self.tmppath = os.path.join(self.tmpdir, "smoke.xlsx")
        self.df = pd.DataFrame({
            "产品": ["A", "B", "C"],
            "数量": [10, 20, 30],
            "金额": [100.5, 200.5, 300.5],
            "比例": [0.1, 0.2, 0.3],
        })

    def tearDown(self):
        shutil.rmtree(self.tmpdir, ignore_errors=True)

    def test_exports(self):
        for name in ["CellStyle", "RowBorder", "TableTheme", "ExcelWriter", "Sheet", "transColname2Letter"]:
            self.assertTrue(hasattr(datraxlsx, name))
            self.assertIn(name, datraxlsx.__all__)

    def test_end_to_end(self):
        with ExcelWriter(self.tmppath) as wb:
            ws = wb.sheet("销售")
            ws.use(self.df)
            ws.write_title("销售报表")
            ws.write_data()
            ws.write_summary(agg_cols=["数量", "金额"], merge_cols=["产品"], pass_cols=["比例"])
        self.assertTrue(os.path.exists(self.tmppath))
        self.assertGreater(os.path.getsize(self.tmppath), 0)
        wb2 = load_workbook(self.tmppath)
        self.assertIn("销售", wb2.sheetnames)
        ws2 = wb2["销售"]
        self.assertEqual(ws2["A1"].value, "销售报表")
        headers = [ws2.cell(row=2, column=c).value for c in range(1, 5)]
        self.assertEqual(headers, ["产品", "数量", "金额", "比例"])
        self.assertEqual(ws2["A3"].value, "A")
        self.assertEqual(ws2["B3"].value, 10)


if __name__ == "__main__":
    unittest.main()