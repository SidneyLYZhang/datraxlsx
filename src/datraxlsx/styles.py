"""Reusable style objects for Excel writing."""
from dataclasses import dataclass, replace

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side


@dataclass(frozen=True)
class CellStyle:
    font: Font | None = None
    fill: PatternFill | None = None
    alignment: Alignment | None = None
    border: Border | None = None
    number_format: str | None = None

    def apply(self, cell) -> None:
        if self.font is not None:
            cell.font = self.font
        if self.fill is not None:
            cell.fill = self.fill
        if self.alignment is not None:
            cell.alignment = self.alignment
        if self.border is not None:
            cell.border = self.border
        if self.number_format is not None:
            cell.number_format = self.number_format


@dataclass(frozen=True)
class RowBorder:
    top: Side | None = None
    bottom: Side | None = None
    left_edge: Side | None = None
    right_edge: Side | None = None
    inner_vertical: Side | None = None

    def apply_to_range(self, ws, start_col: int, start_row: int, end_col: int, end_row: int) -> None:
        for r in range(start_row, end_row + 1):
            for c in range(start_col, end_col + 1):
                top = self.top if r == start_row else None
                bottom = self.bottom if r == end_row else None
                left = self.left_edge if c == start_col else self.inner_vertical
                right = self.right_edge if c == end_col else self.inner_vertical
                ws.cell(row=r, column=c).border = Border(top=top, bottom=bottom, left=left, right=right)


@dataclass(frozen=True)
class TableTheme:
    title: CellStyle
    header: CellStyle
    body: CellStyle
    summary: CellStyle
    title_border: RowBorder | None = None
    header_border: RowBorder | None = None
    body_border: RowBorder | None = None
    summary_border: RowBorder | None = None
    title_height: int = 75
    row_height: int = 33
    column_width: float = 17.5

    @classmethod
    def default(cls) -> "TableTheme":
        return cls(
            title=CellStyle(
                font=Font(name="微软雅黑", size=23, bold=True),
                alignment=Alignment(horizontal="center", vertical="center"),
            ),
            header=CellStyle(
                font=Font(name="微软雅黑", size=11.5, bold=True),
                alignment=Alignment(horizontal="center", vertical="center", wrapText=True),
            ),
            body=CellStyle(
                font=Font(name="微软雅黑", size=11.5),
                alignment=Alignment(horizontal="center", vertical="center"),
            ),
            summary=CellStyle(
                font=Font(name="微软雅黑", size=11.5, bold=True),
                alignment=Alignment(horizontal="center", vertical="center"),
            ),
        )

    def replace(self, **fields) -> "TableTheme":
        return replace(self, **fields)
