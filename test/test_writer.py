"""写入器单元测试。"""
import os
import shutil
import tempfile
import unittest

import pandas as pd
import polars as pl
from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.utils.cell import get_column_letter

from datraxlsx import CellStyle, ExcelWriter, Sheet, TableTheme, transColname2Letter


class _Base(unittest.TestCase):
    def setUp(self):
        self.tmpdir = tempfile.mkdtemp()
        self.tmppath = os.path.join(self.tmpdir, "test.xlsx")
        self.df = pd.DataFrame({
            "产品": ["A", "B", "C"],
            "数量": [10, 20, 30],
            "金额": [100.5, 200.5, 300.5],
            "比例": [0.1, 0.2, 0.3],
        })

    def tearDown(self):
        shutil.rmtree(self.tmpdir, ignore_errors=True)


class TestTransColname2Letter(_Base):
    def test_basic(self):
        result = transColname2Letter(["a", "b", "c"], "A1:C1")
        self.assertEqual(result, {"a": "A", "b": "B", "c": "C"})

    def test_mismatch_raises(self):
        with self.assertRaises(ValueError):
            transColname2Letter(["a", "b"], "A1:C1")


class TestExcelWriter(_Base):
    def test_default_theme(self):
        wb = ExcelWriter(self.tmppath)
        self.assertIsInstance(wb._theme, TableTheme)
        self.assertEqual(wb._theme.title.font.name, "微软雅黑")

    def test_custom_theme(self):
        t = TableTheme.default()
        wb = ExcelWriter(self.tmppath, theme=t)
        self.assertIs(wb._theme, t)

    def test_sheet_returns_sheet(self):
        wb = ExcelWriter(self.tmppath)
        ws = wb.sheet()
        self.assertIsInstance(ws, Sheet)

    def test_two_sheets(self):
        wb = ExcelWriter(self.tmppath)
        wb.sheet("A")
        wb.sheet("B")
        self.assertEqual(len(wb._wb.sheetnames), 2)
        self.assertEqual(wb._wb.sheetnames, ["A", "B"])

    def test_context_saves_on_normal_exit(self):
        path = os.path.join(self.tmpdir, "normal.xlsx")
        self.assertFalse(os.path.exists(path))
        with ExcelWriter(path) as wb:
            ws = wb.sheet()
            ws.use(self.df)
            ws.write_title("x")
            ws.write_data()
        self.assertTrue(os.path.exists(path))
        wb2 = load_workbook(path)
        self.assertIsNotNone(wb2)

    def test_context_no_save_on_exception(self):
        path = os.path.join(self.tmpdir, "exc.xlsx")
        self.assertFalse(os.path.exists(path))
        with self.assertRaises(RuntimeError):
            with ExcelWriter(path) as wb:
                ws = wb.sheet()
                ws.use(self.df)
                ws.write_title("x")
                raise RuntimeError("boom")
        self.assertFalse(os.path.exists(path))


class TestSheetUse(_Base):
    def test_pandas(self):
        wb = ExcelWriter(self.tmppath)
        ws = wb.sheet()
        ws.use(self.df)
        self.assertIs(ws._df, self.df)
        self.assertEqual(ws._columns, list(self.df.columns))

    def test_polars(self):
        wb = ExcelWriter(self.tmppath)
        ws = wb.sheet()
        pl_df = pl.DataFrame({
            "产品": ["A", "B", "C"],
            "数量": [10, 20, 30],
            "金额": [100.5, 200.5, 300.5],
            "比例": [0.1, 0.2, 0.3],
        })
        ws.use(pl_df)
        self.assertIsInstance(ws._df, pd.DataFrame)
        self.assertEqual(ws._columns, ["产品", "数量", "金额", "比例"])

    def test_columns_subset_reorder(self):
        wb = ExcelWriter(self.tmppath)
        ws = wb.sheet()
        ws.use(self.df, columns=["金额", "数量"])
        self.assertEqual(ws._columns, ["金额", "数量"])


class TestWriteTitle(_Base):
    def test_raises_before_use(self):
        wb = ExcelWriter(self.tmppath)
        ws = wb.sheet()
        with self.assertRaises(ValueError):
            ws.write_title("标题")

    def test_writes_title_text(self):
        wb = ExcelWriter(self.tmppath)
        ws = wb.sheet()
        ws.use(self.df)
        ws.write_title("标题")
        self.assertEqual(ws._ws["A1"].value, "标题")
        merged = [str(r) for r in ws._ws.merged_cells.ranges]
        self.assertIn("A1:D1", merged)

    def test_crossline(self):
        wb = ExcelWriter(self.tmppath)
        ws = wb.sheet()
        ws.use(self.df)
        ws.write_title("标题", crossline=2)
        for r in [1, 2, 3]:
            self.assertIsNotNone(ws._ws.row_dimensions[r].height)

    def test_default_theme_style(self):
        wb = ExcelWriter(self.tmppath)
        ws = wb.sheet()
        ws.use(self.df)
        ws.write_title("标题")
        self.assertEqual(ws._ws["A1"].font.name, "微软雅黑")
        self.assertEqual(ws._ws["A1"].font.size, 23)

    def test_per_call_override(self):
        wb = ExcelWriter(self.tmppath)
        ws = wb.sheet()
        ws.use(self.df)
        ws.write_title("标题", style=CellStyle(font=Font(name="Arial", size=10)))
        self.assertEqual(ws._ws["A1"].font.name, "Arial")


class TestWriteData(_Base):
    def test_raises_before_use(self):
        wb = ExcelWriter(self.tmppath)
        ws = wb.sheet()
        with self.assertRaises(ValueError):
            ws.write_data()

    def test_writes_header_and_body(self):
        wb = ExcelWriter(self.tmppath)
        ws = wb.sheet()
        ws.use(self.df)
        ws.write_data()
        for j, col in enumerate(self.df.columns):
            self.assertEqual(ws._ws.cell(row=1, column=1 + j).value, col)
        self.assertEqual(ws._ws.cell(row=2, column=1).value, "A")
        self.assertEqual(ws._ws.cell(row=2, column=2).value, 10)
        self.assertEqual(ws._ws.cell(row=2, column=3).value, 100.5)
        self.assertEqual(ws._ws.cell(row=4, column=1).value, "C")

    def test_default_styles(self):
        wb = ExcelWriter(self.tmppath)
        ws = wb.sheet()
        ws.use(self.df)
        ws.write_data()
        self.assertTrue(ws._ws.cell(row=1, column=1).font.bold)
        self.assertFalse(ws._ws.cell(row=2, column=1).font.bold)

    def test_body_style_override(self):
        wb = ExcelWriter(self.tmppath)
        ws = wb.sheet()
        ws.use(self.df)
        ws.write_data(body_style=CellStyle(font=Font(italic=True)))
        self.assertTrue(ws._ws.cell(row=2, column=1).font.italic)
        self.assertTrue(ws._ws.cell(row=1, column=1).font.bold)

    def test_number_format_str(self):
        wb = ExcelWriter(self.tmppath)
        ws = wb.sheet()
        ws.use(self.df)
        ws.write_data(number_format="#,##0.00")
        for r in [2, 3, 4]:
            for c in range(1, 5):
                self.assertEqual(ws._ws.cell(row=r, column=c).number_format, "#,##0.00")
        for c in range(1, 5):
            self.assertNotEqual(ws._ws.cell(row=1, column=c).number_format, "#,##0.00")

    def test_number_format_dict(self):
        wb = ExcelWriter(self.tmppath)
        ws = wb.sheet()
        ws.use(self.df)
        ws.write_data(number_format={"金额": "#,##0.00", "比例": "0.00%"})
        for r in [2, 3, 4]:
            self.assertEqual(ws._ws.cell(row=r, column=3).number_format, "#,##0.00")
            self.assertEqual(ws._ws.cell(row=r, column=4).number_format, "0.00%")
            self.assertEqual(ws._ws.cell(row=r, column=1).number_format, "General")
            self.assertEqual(ws._ws.cell(row=r, column=2).number_format, "General")

    def test_number_format_invalid_column(self):
        wb = ExcelWriter(self.tmppath)
        ws = wb.sheet()
        ws.use(self.df)
        with self.assertRaises(KeyError):
            ws.write_data(number_format={"nonexistent": "0.00"})


class TestWriteSummary(_Base):
    def test_raises_before_use(self):
        wb = ExcelWriter(self.tmppath)
        ws = wb.sheet()
        with self.assertRaises(ValueError):
            ws.write_summary()

    def test_agg_cols(self):
        wb = ExcelWriter(self.tmppath)
        ws = wb.sheet()
        ws.use(self.df)
        ws.write_summary(agg_cols=["数量", "金额"])
        self.assertEqual(ws._ws.cell(row=1, column=2).value, self.df["数量"].sum())
        self.assertEqual(ws._ws.cell(row=1, column=3).value, self.df["金额"].sum())

    def test_pass_cols(self):
        wb = ExcelWriter(self.tmppath)
        ws = wb.sheet()
        ws.use(self.df)
        ws.write_summary(pass_cols=["比例"], pass_seq="--")
        self.assertEqual(ws._ws.cell(row=1, column=4).value, "--")

    def test_merge_cols(self):
        wb = ExcelWriter(self.tmppath)
        ws = wb.sheet()
        df2 = pd.DataFrame({
            "产品": ["A", "B", "C"],
            "区域": ["X", "Y", "Z"],
            "数量": [10, 20, 30],
            "金额": [100.5, 200.5, 300.5],
        })
        ws.use(df2)
        ws.write_summary(merge_cols=["产品", "区域"], row_name="合计")
        self.assertEqual(ws._ws["A1"].value, "合计")
        merged = [str(r) for r in ws._ws.merged_cells.ranges]
        self.assertIn("A1:B1", merged)

    def test_non_numeric_fallback(self):
        wb = ExcelWriter(self.tmppath)
        ws = wb.sheet()
        ws.use(self.df)
        ws.write_summary(agg_cols=["数量", "金额"], pass_cols=["比例"])
        self.assertEqual(ws._ws.cell(row=1, column=1).value, "A")

    def test_agg_fun_mean(self):
        wb = ExcelWriter(self.tmppath)
        ws = wb.sheet()
        ws.use(self.df)
        ws.write_summary(agg_cols=["数量"], agg_fun="mean")
        self.assertEqual(ws._ws.cell(row=1, column=2).value, self.df["数量"].mean())

    def test_merge_cols_not_leading_raises(self):
        wb = ExcelWriter(self.tmppath)
        ws = wb.sheet()
        ws.use(self.df)
        with self.assertRaises(ValueError):
            ws.write_summary(merge_cols=["金额"])

    def test_number_format(self):
        wb = ExcelWriter(self.tmppath)
        ws = wb.sheet()
        ws.use(self.df)
        ws.write_summary(agg_cols=["金额"], number_format={"金额": "#,##0.00"})
        self.assertEqual(ws._ws.cell(row=1, column=3).number_format, "#,##0.00")


class TestWriteCell(_Base):
    def test_single_cell(self):
        wb = ExcelWriter(self.tmppath)
        ws = wb.sheet()
        ws.write_cell("B2", "note", style=CellStyle(font=Font(bold=True)))
        self.assertEqual(ws._ws["B2"].value, "note")
        self.assertTrue(ws._ws["B2"].font.bold)
        self.assertIsNotNone(ws._ws.row_dimensions[2].height)

    def test_merged_range(self):
        wb = ExcelWriter(self.tmppath)
        ws = wb.sheet()
        ws.write_cell("B4:D4", "merged", style=CellStyle(font=Font(italic=True)))
        merged = [str(r) for r in ws._ws.merged_cells.ranges]
        self.assertIn("B4:D4", merged)
        self.assertEqual(ws._ws["B4"].value, "merged")
        self.assertTrue(ws._ws["B4"].font.italic)


class TestSetColumnWidth(_Base):
    def test_raises_before_use(self):
        wb = ExcelWriter(self.tmppath)
        ws = wb.sheet()
        with self.assertRaises(ValueError):
            ws.set_column_width(25)

    def test_all_columns(self):
        wb = ExcelWriter(self.tmppath)
        ws = wb.sheet()
        ws.use(self.df)
        ws.set_column_width(25)
        for j in range(len(self.df.columns)):
            letter = get_column_letter(1 + j)
            self.assertEqual(ws._ws.column_dimensions[letter].width, 25)

    def test_by_column_name(self):
        wb = ExcelWriter(self.tmppath)
        ws = wb.sheet()
        ws.use(self.df)
        ws.set_column_width(30, columns="金额")
        self.assertEqual(ws._ws.column_dimensions["C"].width, 30)
        for letter in ["A", "B", "D"]:
            self.assertNotEqual(ws._ws.column_dimensions[letter].width, 30)

    def test_by_letter(self):
        wb = ExcelWriter(self.tmppath)
        ws = wb.sheet()
        ws.use(self.df)
        ws.set_column_width(15, columns="A")
        self.assertEqual(ws._ws.column_dimensions["A"].width, 15)

    def test_by_list(self):
        wb = ExcelWriter(self.tmppath)
        ws = wb.sheet()
        ws.use(self.df)
        ws.set_column_width(20, columns=["数量", "金额"])
        self.assertEqual(ws._ws.column_dimensions["B"].width, 20)
        self.assertEqual(ws._ws.column_dimensions["C"].width, 20)


if __name__ == "__main__":
    unittest.main()
