"""Write a TOC Excel file from RTF-to-PDF conversion results."""

import os

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

from utils.models import ConversionResult

DEFAULT_TOC_FILENAME = "TOC.xlsx"

WRAP_ALIGNMENT = Alignment(wrap_text=True, vertical="top")


def write_toc_excel(
    folder_path: str,
    results: list[ConversionResult],
    output_filename: str = DEFAULT_TOC_FILENAME,
) -> str:
    output_path = os.path.join(folder_path, output_filename)

    wb = Workbook()
    ws = wb.active
    ws.title = "TOC"
    ws.append(["FILENAME", "FINAL_TITLE"])

    for cell in ws[1]:
        cell.font = Font(bold=True)

    for result in results:
        base_name = os.path.splitext(os.path.basename(result.rtf_path))[0]
        ws.append([base_name, result.title])

    _apply_wrap_to_title_column(ws)
    _autosize_columns(ws)
    _autosize_row_heights(ws)
    wb.save(output_path)
    return output_path


def _apply_wrap_to_title_column(ws) -> None:
    # Column B is FINAL_TITLE; enable wrap_text so embedded "\n" is rendered
    # as actual line breaks instead of small boxes.
    for row in ws.iter_rows(min_row=2, min_col=2, max_col=2):
        for cell in row:
            cell.alignment = WRAP_ALIGNMENT


def _autosize_columns(ws) -> None:
    for column_cells in ws.columns:
        max_length = 0
        column_letter = get_column_letter(column_cells[0].column)
        for cell in column_cells:
            value = "" if cell.value is None else str(cell.value)
            # When titles contain line breaks, size by the longest single line
            # so the column does not become unreasonably wide.
            for line in value.split("\n"):
                max_length = max(max_length, len(line))
        ws.column_dimensions[column_letter].width = min(max_length + 2, 100)


def _autosize_row_heights(ws) -> None:
    # Give each data row enough vertical space when the title is multi-line.
    for row_idx in range(2, ws.max_row + 1):
        title_value = ws.cell(row=row_idx, column=2).value
        if not title_value:
            continue
        line_count = str(title_value).count("\n") + 1
        if line_count > 1:
            ws.row_dimensions[row_idx].height = max(15, line_count * 15)
