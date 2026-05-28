from __future__ import annotations

import re
from dataclasses import dataclass

from openpyxl.utils import column_index_from_string


CELL_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)$")


@dataclass(frozen=True)
class ExcelRange:
    sheet_name: str
    min_col: int
    min_row: int
    max_col: int
    max_row: int

    @property
    def width_cells(self) -> int:
        return self.max_col - self.min_col + 1

    @property
    def height_cells(self) -> int:
        return self.max_row - self.min_row + 1


def parse_excel_range(raw: str) -> ExcelRange:
    text = (raw or "").strip()
    if not text:
        raise ValueError("请输入范围，例如 Sheet2!A1:D52。")

    if "!" not in text:
        raise ValueError("范围需要包含工作表名，例如 Sheet2!A1:D52。")

    sheet_part, range_part = text.rsplit("!", 1)
    sheet_name = _unquote_sheet_name(sheet_part.strip())
    if not sheet_name:
        raise ValueError("工作表名不能为空。")

    cells = range_part.split(":")
    if len(cells) == 1:
        start = end = cells[0]
    elif len(cells) == 2:
        start, end = cells
    else:
        raise ValueError("单元格范围格式不正确，请使用 A1:D52。")

    start_col, start_row = _parse_cell(start.strip())
    end_col, end_row = _parse_cell(end.strip())

    return ExcelRange(
        sheet_name=sheet_name,
        min_col=min(start_col, end_col),
        min_row=min(start_row, end_row),
        max_col=max(start_col, end_col),
        max_row=max(start_row, end_row),
    )


def _unquote_sheet_name(sheet_name: str) -> str:
    if len(sheet_name) >= 2 and sheet_name[0] == "'" and sheet_name[-1] == "'":
        return sheet_name[1:-1].replace("''", "'")
    return sheet_name


def _parse_cell(cell_ref: str) -> tuple[int, int]:
    match = CELL_RE.match(cell_ref)
    if not match:
        raise ValueError(f"单元格地址无效：{cell_ref}")

    col_letters, row_text = match.groups()
    return column_index_from_string(col_letters.upper()), int(row_text)
