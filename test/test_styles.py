"""样式对象单元测试。"""
import unittest
from dataclasses import FrozenInstanceError

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from datraxlsx import CellStyle, RowBorder, TableTheme


class TestCellStyle(unittest.TestCase):
    def test_defaults_all_none(self):
        cs = CellStyle()
        self.assertIsNone(cs.font)
        self.assertIsNone(cs.fill)
        self.assertIsNone(cs.alignment)
        self.assertIsNone(cs.border)
        self.assertIsNone(cs.number_format)

    def test_apply_only_sets_non_none(self):
        wb = Workbook()
        ws = wb.active
        cell = ws.cell(row=1, column=1)
        cs = CellStyle(number_format="#,##0.00")
        cs.apply(cell)
        self.assertEqual(cell.number_format, "#,##0.00")
        self.assertEqual(cell.font.name, "Calibri")
        self.assertFalse(cell.font.bold)

    def test_apply_font(self):
        wb = Workbook()
        ws = wb.active
        cell = ws.cell(row=1, column=1)
        cs = CellStyle(font=Font(bold=True))
        cs.apply(cell)
        self.assertTrue(cell.font.bold)

    def test_apply_full(self):
        wb = Workbook()
        ws = wb.active
        cell = ws.cell(row=1, column=1)
        cs = CellStyle(
            font=Font(bold=True),
            fill=PatternFill(fill_type="solid", fgColor="FF0000"),
            alignment=Alignment(horizontal="center"),
            border=Border(top=Side(border_style="thin")),
            number_format="0.00",
        )
        cs.apply(cell)
        self.assertTrue(cell.font.bold)
        self.assertEqual(cell.fill.fill_type, "solid")
        self.assertEqual(cell.alignment.horizontal, "center")
        self.assertEqual(cell.border.top.border_style, "thin")
        self.assertEqual(cell.number_format, "0.00")

    def test_apply_all_none_no_change(self):
        wb = Workbook()
        ws = wb.active
        cell = ws.cell(row=1, column=1)
        orig_name = cell.font.name
        orig_nf = cell.number_format
        CellStyle().apply(cell)
        self.assertEqual(cell.font.name, orig_name)
        self.assertEqual(cell.number_format, orig_nf)

    def test_frozen(self):
        cs = CellStyle()
        with self.assertRaises(FrozenInstanceError):
            cs.font = Font()

    def test_reuse(self):
        wb = Workbook()
        ws = wb.active
        c1 = ws.cell(row=1, column=1)
        c2 = ws.cell(row=2, column=1)
        cs = CellStyle(font=Font(bold=True), number_format="0.00")
        cs.apply(c1)
        cs.apply(c2)
        self.assertEqual(c1.font.bold, c2.font.bold)
        self.assertEqual(c1.number_format, c2.number_format)


class TestRowBorder(unittest.TestCase):
    def test_defaults_all_none(self):
        rb = RowBorder()
        self.assertIsNone(rb.top)
        self.assertIsNone(rb.bottom)
        self.assertIsNone(rb.left_edge)
        self.assertIsNone(rb.right_edge)
        self.assertIsNone(rb.inner_vertical)

    def test_single_row_with_inner_vertical(self):
        wb = Workbook()
        ws = wb.active
        rb = RowBorder(
            top=Side(border_style="thick"),
            bottom=Side(border_style="double"),
            left_edge=Side(border_style="thin"),
            right_edge=Side(border_style="thin"),
            inner_vertical=Side(border_style="dotted"),
        )
        rb.apply_to_range(ws, 1, 1, 3, 1)
        for c in range(1, 4):
            self.assertEqual(ws.cell(row=1, column=c).border.top.border_style, "thick")
            self.assertEqual(ws.cell(row=1, column=c).border.bottom.border_style, "double")
        self.assertEqual(ws.cell(row=1, column=1).border.left.border_style, "thin")
        self.assertEqual(ws.cell(row=1, column=1).border.right.border_style, "dotted")
        self.assertEqual(ws.cell(row=1, column=2).border.left.border_style, "dotted")
        self.assertEqual(ws.cell(row=1, column=2).border.right.border_style, "dotted")
        self.assertEqual(ws.cell(row=1, column=3).border.left.border_style, "dotted")
        self.assertEqual(ws.cell(row=1, column=3).border.right.border_style, "thin")

    def test_multi_row(self):
        wb = Workbook()
        ws = wb.active
        rb2 = RowBorder(
            top=Side(border_style="thick"),
            bottom=Side(border_style="double"),
            left_edge=Side(border_style="thin"),
            right_edge=Side(border_style="thin"),
        )
        rb2.apply_to_range(ws, 1, 1, 3, 3)
        for c in range(1, 4):
            self.assertEqual(ws.cell(row=1, column=c).border.top.border_style, "thick")
        for r in [2, 3]:
            for c in range(1, 4):
                self.assertIsNone(ws.cell(row=r, column=c).border.top)
        for c in range(1, 4):
            self.assertEqual(ws.cell(row=3, column=c).border.bottom.border_style, "double")
        for r in [1, 2]:
            for c in range(1, 4):
                self.assertIsNone(ws.cell(row=r, column=c).border.bottom)
        for r in range(1, 4):
            self.assertEqual(ws.cell(row=r, column=1).border.left.border_style, "thin")
            self.assertEqual(ws.cell(row=r, column=3).border.right.border_style, "thin")
        self.assertIsNone(ws.cell(row=2, column=2).border.left)
        self.assertIsNone(ws.cell(row=2, column=2).border.right)

    def test_inner_vertical_none_default(self):
        wb = Workbook()
        ws = wb.active
        rb3 = RowBorder(
            top=Side(border_style="thick"),
            bottom=Side(border_style="double"),
            left_edge=Side(border_style="thin"),
            right_edge=Side(border_style="thin"),
        )
        rb3.apply_to_range(ws, 1, 1, 3, 1)
        self.assertIsNone(ws.cell(row=1, column=2).border.left)
        self.assertIsNone(ws.cell(row=1, column=2).border.right)

    def test_frozen(self):
        rb = RowBorder()
        with self.assertRaises(FrozenInstanceError):
            rb.top = Side(border_style="thin")


class TestTableTheme(unittest.TestCase):
    def test_default(self):
        t = TableTheme.default()
        self.assertEqual(t.title.font.name, "微软雅黑")
        self.assertEqual(t.title.font.size, 23)
        self.assertTrue(t.title.font.bold)
        self.assertEqual(t.header.font.size, 11.5)
        self.assertTrue(t.header.font.bold)
        self.assertEqual(t.body.font.size, 11.5)
        self.assertFalse(t.body.font.bold)
        self.assertTrue(t.summary.font.bold)
        self.assertEqual(t.title_height, 75)
        self.assertEqual(t.row_height, 33)
        self.assertEqual(t.column_width, 17.5)
        self.assertIsNone(t.title_border)
        self.assertIsNone(t.header_border)
        self.assertIsNone(t.body_border)
        self.assertIsNone(t.summary_border)

    def test_replace(self):
        t = TableTheme.default()
        t2 = t.replace(title_height=99)
        self.assertEqual(t.title_height, 75)
        self.assertEqual(t2.title_height, 99)
        self.assertIsNot(t, t2)

    def test_replace_header(self):
        t = TableTheme.default()
        t3 = t.replace(header=CellStyle(font=Font(size=20)))
        self.assertEqual(t3.header.font.size, 20)
        self.assertEqual(t3.body.font.size, 11.5)
        self.assertEqual(t.body.font.size, 11.5)
        self.assertIsNot(t, t3)

    def test_frozen(self):
        t = TableTheme.default()
        with self.assertRaises(FrozenInstanceError):
            t.title_height = 99


if __name__ == "__main__":
    unittest.main()
