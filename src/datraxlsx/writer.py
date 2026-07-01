"""DataFrame-to-Excel writer with style-based configuration."""
from pathlib import Path

import pandas as pd
import polars as pl
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils.cell import cols_from_range, coordinate_from_string, get_column_letter
from openpyxl.worksheet import cell_range
from typing import Self

from .styles import CellStyle, RowBorder, TableTheme

# `range` is shadowed by the `write_cell` parameter; keep a builtin reference.
_range = range


def transColname2Letter(colnames: list[str], xlsDataRange: str) -> dict[str, str]:
    colLetter = [i[0][0] for i in cols_from_range(xlsDataRange)]
    if len(colnames) != len(colLetter):
        raise ValueError("colnames must be equal to xlsDataRange")
    return dict(zip(colnames, colLetter))


class ExcelWriter:
    def __init__(
        self,
        filename: str | Path,
        *,
        theme: TableTheme | None = None,
        start_row: int = 1,
        start_col: int = 1,
    ) -> None:
        self._filename = filename
        self._wb = Workbook()
        self._theme = theme or TableTheme.default()
        self._start_row = start_row
        self._start_col = start_col
        self._first_sheet_used = False

    def sheet(self, name: str | None = None, *, show_gridlines: bool = False) -> "Sheet":
        if not self._first_sheet_used:
            ws = self._wb.active
            self._first_sheet_used = True
        else:
            ws = self._wb.create_sheet()
        ws.sheet_view.showGridLines = show_gridlines
        if name:
            ws.title = name
        return Sheet(ws, self._theme, self._start_row, self._start_col)

    def save(self) -> None:
        self._wb.save(self._filename)

    def __enter__(self) -> Self:
        return self

    def __exit__(self, exc_type, exc_value, traceback) -> None:
        if exc_type is None:
            self.save()


class Sheet:
    def __init__(self, ws, theme: TableTheme, start_row: int = 1, start_col: int = 1) -> None:
        self._ws = ws
        self._theme = theme
        self._start_row = start_row
        self._start_col = start_col
        self._cursor = start_row
        self._df = None
        self._columns = None

    def use(self, df, *, columns: list[str] | None = None) -> None:
        if isinstance(df, pl.DataFrame):
            df = df.to_pandas()
        self._df = df
        self._columns = columns if columns is not None else df.columns.tolist()

    def _ncols(self) -> int:
        return len(self._columns)

    def write_title(
        self,
        text: str,
        *,
        crossline: int = 0,
        style: CellStyle | None = None,
        border: RowBorder | None = None,
        height: int | None = None,
    ) -> None:
        if self._df is None:
            raise ValueError("call use(df) before write_title()")
        st = style or self._theme.title
        bd = border if border is not None else self._theme.title_border
        h = height if height is not None else self._theme.title_height
        n = self._ncols()
        start_row = self._cursor
        end_row = start_row + crossline
        start_cell = f"{get_column_letter(self._start_col)}{start_row}"
        end_cell = f"{get_column_letter(self._start_col + n - 1)}{end_row}"
        if end_cell != start_cell:
            self._ws.merge_cells(f"{start_cell}:{end_cell}")
        self._ws[start_cell].value = text
        st.apply(self._ws[start_cell])
        for r in range(start_row, end_row + 1):
            self._ws.row_dimensions[r].height = h
        if bd is not None:
            bd.apply_to_range(self._ws, self._start_col, start_row, self._start_col + n - 1, end_row)
        self._cursor = end_row + 1

    def write_data(
        self,
        *,
        header_style: CellStyle | None = None,
        body_style: CellStyle | None = None,
        header_border: RowBorder | None = None,
        body_border: RowBorder | None = None,
        number_format: str | dict | None = None,
        height: int | None = None,
    ) -> None:
        if self._df is None:
            raise ValueError("call use(df) before write_data()")
        hs = header_style or self._theme.header
        bs = body_style or self._theme.body
        hb = header_border if header_border is not None else self._theme.header_border
        bb = body_border if body_border is not None else self._theme.body_border
        h = height if height is not None else self._theme.row_height
        n = self._ncols()
        df = self._df[self._columns]

        hr = self._cursor
        for j, col in enumerate(self._columns):
            cell = self._ws.cell(row=hr, column=self._start_col + j, value=col)
            hs.apply(cell)
        self._ws.row_dimensions[hr].height = h
        if hb is not None:
            hb.apply_to_range(self._ws, self._start_col, hr, self._start_col + n - 1, hr)
        self._cursor = hr + 1

        for row_values in df.to_numpy().tolist():
            r = self._cursor
            for j, val in enumerate(row_values):
                cell = self._ws.cell(row=r, column=self._start_col + j, value=val)
                bs.apply(cell)
            self._ws.row_dimensions[r].height = h
            if bb is not None:
                bb.apply_to_range(self._ws, self._start_col, r, self._start_col + n - 1, r)
            self._cursor = r + 1

        if number_format is not None:
            self._apply_number_format(number_format, hr + 1, self._cursor - 1)

    def write_summary(
        self,
        *,
        agg_cols: list[str] | None = None,
        pass_cols: list[str] | None = None,
        agg_fun: str = "sum",
        row_name: str = "总计",
        merge_cols: list[str] | None = None,
        pass_seq: str = "--",
        style: CellStyle | None = None,
        border: RowBorder | None = None,
        number_format: str | dict | None = None,
        height: int | None = None,
    ) -> None:
        if self._df is None:
            raise ValueError("call use(df) before write_summary()")
        st = style or self._theme.summary
        bd = border if border is not None else self._theme.summary_border
        h = height if height is not None else self._theme.row_height
        n = self._ncols()
        df = self._df[self._columns]
        if merge_cols:
            if merge_cols != self._columns[: len(merge_cols)]:
                raise ValueError("merge_cols must be the leading columns")
            nm = len(merge_cols)
        else:
            nm = 0

        values = [row_name] * nm
        for col in self._columns[nm:]:
            if agg_cols and col in agg_cols:
                values.append(df[col].agg(agg_fun))
            elif pass_cols and col in pass_cols:
                values.append(pass_seq)
            elif pd.api.types.is_numeric_dtype(df[col].dtype):
                values.append(df[col].agg(agg_fun))
            else:
                values.append(df[col].iloc[0])

        r = self._cursor
        for j, val in enumerate(values):
            cell = self._ws.cell(row=r, column=self._start_col + j, value=val)
            st.apply(cell)
        if nm > 0:
            sc = f"{get_column_letter(self._start_col)}{r}"
            ec = f"{get_column_letter(self._start_col + nm - 1)}{r}"
            if ec != sc:
                self._ws.merge_cells(f"{sc}:{ec}")
            self._ws[sc].value = row_name
            st.apply(self._ws[sc])
        self._ws.row_dimensions[r].height = h
        if bd is not None:
            bd.apply_to_range(self._ws, self._start_col, r, self._start_col + n - 1, r)
        self._cursor = r + 1
        if number_format is not None:
            self._apply_number_format(number_format, r, r)

    def write_cell(
        self,
        range: str,
        value=None,
        *,
        style: CellStyle | None = None,
        height: int | None = None,
    ) -> None:
        h = height if height is not None else self._theme.row_height
        if ":" in range:
            self._ws.merge_cells(range)
            top_left = range.split(":")[0]
            cell = self._ws[top_left]
            if value is not None:
                cell.value = value
            if style is not None:
                style.apply(cell)
            bounds = cell_range.CellRange(range_string=range).bounds
            for r in _range(bounds[1], bounds[3] + 1):
                self._ws.row_dimensions[r].height = h
        else:
            cell = self._ws[range]
            if value is not None:
                cell.value = value
            if style is not None:
                style.apply(cell)
            bounds = cell_range.CellRange(range_string=range).bounds
            self._ws.row_dimensions[bounds[1]].height = h

    def set_column_width(self, width: float, *, columns: str | list[str] | None = None) -> None:
        if self._df is None:
            raise ValueError("call use(df) before set_column_width()")
        if columns is None:
            for j in range(self._ncols()):
                self._ws.column_dimensions[get_column_letter(self._start_col + j)].width = width
        elif isinstance(columns, str):
            if columns in self._columns:
                j = self._columns.index(columns)
                letter = get_column_letter(self._start_col + j)
            else:
                letter = columns
            self._ws.column_dimensions[letter].width = width
        else:
            for c in columns:
                j = self._columns.index(c)
                self._ws.column_dimensions[get_column_letter(self._start_col + j)].width = width

    def _apply_number_format(self, number_format, first_row: int, last_row: int) -> None:
        if isinstance(number_format, str):
            for r in range(first_row, last_row + 1):
                for j in range(self._ncols()):
                    self._ws.cell(row=r, column=self._start_col + j).number_format = number_format
        elif isinstance(number_format, dict):
            col_to_idx = {name: i for i, name in enumerate(self._columns)}
            for name, fmt in number_format.items():
                if name not in col_to_idx:
                    raise KeyError(name)
                j = col_to_idx[name]
                for r in range(first_row, last_row + 1):
                    self._ws.cell(row=r, column=self._start_col + j).number_format = fmt
        else:
            raise TypeError("number_format must be str or dict")
