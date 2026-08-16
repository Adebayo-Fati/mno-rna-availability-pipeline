"""
excel_writer.py
Writes a pandas DataFrame to a styled .xlsx report — bold colored header,
borders, banded rows, autosized columns, frozen header row, optional title
row. Output is designed to look good both as a workbook and when converted
to an HTML email fragment via xlsx_to_email_html.py (which reproduces fills,
fonts, borders, and merges as inline CSS).

Usage:
    from excel_writer import build_excel
    build_excel(df, "reports/worst_20_sites.xlsx", title="Worst 20 Sites — Jun 2026")
"""
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HEADER_FILL = PatternFill("solid", fgColor="1B7840")
HEADER_FONT = Font(color="FFFFFF", bold=True, size=11)
TITLE_FILL = PatternFill("solid", fgColor="0D4620")
TITLE_FONT = Font(color="FFFFFF", bold=True, size=14)
BAND_FILL = PatternFill("solid", fgColor="F2F7F4")
THIN_BORDER = Border(*(Side(style="thin", color="D5D8DC"),) * 4)

MAX_COL_WIDTH = 40
MIN_COL_WIDTH = 10


def build_excel(
    df: pd.DataFrame,
    output_path: str | Path,
    title: str | None = None,
    sheet_name: str = "Report",
) -> Path:
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name

    n_cols = len(df.columns)
    header_row = 1

    if title:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(n_cols, 1))
        cell = ws.cell(row=1, column=1, value=title)
        cell.font = TITLE_FONT
        cell.fill = TITLE_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 28
        header_row = 2

    # Header row
    for c, col_name in enumerate(df.columns, start=1):
        cell = ws.cell(row=header_row, column=c, value=str(col_name))
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER

    # Data rows
    for r, (_, row) in enumerate(df.iterrows(), start=header_row + 1):
        banded = (r - header_row) % 2 == 0
        for c, value in enumerate(row, start=1):
            if isinstance(value, float):
                value = round(value, 2)
            cell = ws.cell(row=r, column=c, value=value)
            cell.border = THIN_BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center")
            if banded:
                cell.fill = BAND_FILL

    # Autosize columns from content length
    for c, col_name in enumerate(df.columns, start=1):
        longest = max(
            [len(str(col_name))] + [len(str(v)) for v in df.iloc[:, c - 1]]
        ) if len(df) else len(str(col_name))
        width = min(max(longest + 2, MIN_COL_WIDTH), MAX_COL_WIDTH)
        ws.column_dimensions[get_column_letter(c)].width = width

    ws.freeze_panes = ws.cell(row=header_row + 1, column=1)

    wb.save(output_path)
    return output_path
