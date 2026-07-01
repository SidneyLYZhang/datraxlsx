"""Verification script for the datraxlsx library."""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(r"l:\gitcoding\datraxlsx\src")))

import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Side

from datraxlsx import CellStyle, RowBorder, TableTheme, ExcelWriter, Sheet, transColname2Letter

OUT = Path(__file__).parent
results = []


def report(name, ok, detail=""):
    results.append((name, ok))
    print(f"{'PASS' if ok else 'FAIL'}  {name}{(': ' + detail) if detail and not ok else ''}")


# Sample dataframe shared across flows.
df = pd.DataFrame({
    "产品": ["苹果", "香蕉", "橙子", "葡萄", "梨"],
    "数量": [10, 20, 15, 30, 25],
    "金额": [100.50, 200.75, 150.25, 300.00, 250.50],
    "比例": [0.10, 0.20, 0.15, 0.30, 0.25],
})


# Flow 1 — zero-config write.
try:
    out1 = OUT / "out1.xlsx"
    with ExcelWriter(out1) as wb:
        ws = wb.sheet("销售")
        ws.use(df)
        ws.write_title("销售报表")
        ws.write_data()
        ws.write_summary(agg_cols=["数量", "金额"], merge_cols=["产品"], pass_cols=["比例"])
    report("Flow 1 zero-config", out1.exists() and out1.stat().st_size > 0)
except Exception as e:
    report("Flow 1 zero-config", False, repr(e))


# Flow 2 — theme reuse + multi-sheet.
try:
    out2 = OUT / "out2.xlsx"
    theme = TableTheme.default().replace(
        header=CellStyle(
            font=Font(bold=True, color="FFFFFF"),
            fill=PatternFill(patternType="solid", fgColor="0066CC"),
        ),
        header_border=RowBorder(
            top=Side(border_style="thick"),
            bottom=Side(border_style="double"),
        ),
    )
    with ExcelWriter(out2, theme=theme) as wb:
        ws1 = wb.sheet("北区")
        ws1.use(df)
        ws1.write_title("北区销售")
        ws1.write_data()
        ws2 = wb.sheet("南区")
        ws2.use(df)
        ws2.write_title("南区销售")
        ws2.write_data()
    report("Flow 2 theme + multi-sheet", out2.exists() and out2.stat().st_size > 0)
except Exception as e:
    report("Flow 2 theme + multi-sheet", False, repr(e))


# Flow 3 — number_format by column name.
try:
    out3 = OUT / "out3.xlsx"
    with ExcelWriter(out3) as wb:
        ws = wb.sheet("fmt")
        ws.use(df)
        ws.write_title("格式测试")
        ws.write_data(number_format={"金额": "#,##0.00", "比例": "0.00%"})
    # Re-open and verify data-cell number formats by locating header row.
    wb2 = openpyxl.load_workbook(out3)
    sh = wb2["fmt"]
    # Locate the header row containing 金额 / 比例.
    hdr_row = None
    col_idx = {}
    for r in range(1, sh.max_row + 1):
        vals = {sh.cell(row=r, column=c).value: c for c in range(1, sh.max_column + 1)}
        if "金额" in vals and "比例" in vals:
            hdr_row = r
            col_idx = vals
            break
    ok = hdr_row is not None
    if ok:
        money_ok = all(
            sh.cell(row=r, column=col_idx["金额"]).number_format == "#,##0.00"
            for r in range(hdr_row + 1, sh.max_row + 1)
        )
        ratio_ok = all(
            sh.cell(row=r, column=col_idx["比例"]).number_format == "0.00%"
            for r in range(hdr_row + 1, sh.max_row + 1)
        )
        ok = money_ok and ratio_ok
    report("Flow 3 number_format by name", ok)
except Exception as e:
    report("Flow 3 number_format by name", False, repr(e))


# Flow 4 — per-call override + write_cell + set_column_width.
try:
    out4 = OUT / "out4.xlsx"
    with ExcelWriter(out4) as wb:
        ws = wb.sheet("override")
        ws.use(df)
        ws.write_title("覆盖测试")
        ws.write_data(body_style=CellStyle(font=Font(italic=True)))
        # data ends at row 7 (title=1, header=2, data=3..7); B10 sits below.
        ws.write_cell("B10", "备注：测试数据")
        ws.set_column_width(25, columns="产品")
    report("Flow 4 override + write_cell + width", out4.exists() and out4.stat().st_size > 0)
except Exception as e:
    report("Flow 4 override + write_cell + width", False, repr(e))


# Flow 5 — transColname2Letter.
try:
    got = transColname2Letter(["a", "b", "c"], "A1:C1")
    ok = got == {"a": "A", "b": "B", "c": "C"}
    try:
        transColname2Letter(["a", "b"], "A1:C1")
        raised = False
    except ValueError:
        raised = True
    ok = ok and raised
    report("Flow 5 transColname2Letter", ok)
except Exception as e:
    report("Flow 5 transColname2Letter", False, repr(e))


print("\n=== Summary ===")
total = len(results)
passed = sum(1 for _, ok in results if ok)
print(f"{passed}/{total} flows passed")
sys.exit(0 if passed == total else 1)
