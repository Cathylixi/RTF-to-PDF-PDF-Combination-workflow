"""Read the SAS TOC Excel file and produce FILENAME -> FINAL_TITLE mapping."""

import os
import tempfile
import zipfile
from typing import Optional

from openpyxl import load_workbook

from utils.logger import get_logger
from utils.models import ExcelMappingResult, ExcelRow

logger = get_logger(__name__)

REQUIRED_COLUMNS = ["FILENAME", "FINAL_TITLE"]

MINIMAL_CORE_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"'
    ' xmlns:dc="http://purl.org/dc/elements/1.1/"'
    ' xmlns:dcterms="http://purl.org/dc/terms/"'
    ' xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
    "</cp:coreProperties>"
)


def _rebuild_xlsx_with_clean_core(src_path: str) -> str:
    """Work around openpyxl choking on a malformed ``docProps/core.xml``.

    Some xlsx files (e.g. exported by certain tools) carry an invalid ISO date
    in their core properties, which makes openpyxl raise a ValueError before it
    ever reads the data. An .xlsx is just a zip, so we copy it to a temp file
    verbatim EXCEPT for that one broken part, which we replace with a minimal
    valid core.xml. Returns the temp path (the caller removes it afterwards).
    """
    fd, tmp_path = tempfile.mkstemp(suffix=".xlsx", prefix="toc_sanitized_")
    os.close(fd)
    try:
        with zipfile.ZipFile(src_path, "r") as src_zip, zipfile.ZipFile(
            tmp_path, "w", zipfile.ZIP_DEFLATED
        ) as dst_zip:
            for item in src_zip.infolist():
                if item.filename == "docProps/core.xml":
                    dst_zip.writestr(item, MINIMAL_CORE_XML)
                else:
                    dst_zip.writestr(item, src_zip.read(item.filename))
        return tmp_path
    except Exception:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass
        raise


def _safe_load_workbook(excel_path: str):
    """Load a workbook, retrying via a sanitized copy only for the known
    malformed-core-properties failure. Any other error is re-raised as-is.

    Returns (workbook, sanitized_tmp_path_or_None); the caller deletes the temp
    file when it is not None.
    """
    try:
        return load_workbook(excel_path, data_only=True, read_only=True), None
    except ValueError as exc:
        msg = str(exc)
        # Only handle the specific "bad core.xml date" case; rebuild and retry.
        if "could not read properties" in msg or "ISO datetime" in msg:
            logger.warning("Workbook has malformed core properties, rebuilding: %s", msg)
            tmp_path = _rebuild_xlsx_with_clean_core(excel_path)
            wb = load_workbook(tmp_path, data_only=True, read_only=True)
            return wb, tmp_path
        raise


def _normalize_header(value) -> str:
    if value is None:
        return ""
    return str(value).strip().upper()


def _locate_header_row(ws) -> tuple[Optional[int], dict[str, int]]:
    """Find the row that holds both required column headers.

    Scans only the first 10 rows so a title/blank row above the real header
    doesn't break parsing. Returns (row_index, {COLUMN_NAME: col_index}) or
    (None, {}) if a row containing all REQUIRED_COLUMNS is never found.
    """
    max_scan = min(10, ws.max_row or 0)
    for row_idx in range(1, max_scan + 1):
        header_map: dict[str, int] = {}
        for col_idx, cell in enumerate(ws[row_idx], start=1):
            name = _normalize_header(cell.value)
            if name in REQUIRED_COLUMNS and name not in header_map:
                header_map[name] = col_idx
        if all(col in header_map for col in REQUIRED_COLUMNS):
            return row_idx, header_map
    return None, {}


def _cell_text(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def read_excel_mapping(excel_path: str) -> ExcelMappingResult:
    result = ExcelMappingResult()
    logger.info("Reading Excel: %s", excel_path)

    wb, sanitized_tmp = _safe_load_workbook(excel_path)
    try:
        ws = wb[wb.sheetnames[0]]
        header_row, header_map = _locate_header_row(ws)

        if header_row is None:
            result.missing_columns = [
                col for col in REQUIRED_COLUMNS if col not in header_map
            ] or REQUIRED_COLUMNS[:]
            logger.warning("Missing required columns: %s", result.missing_columns)
            return result

        filename_col = header_map["FILENAME"]
        title_col = header_map["FINAL_TITLE"]

        seen_filenames: dict[str, str] = {}
        duplicates: list[str] = []

        for row_idx, row in enumerate(
            ws.iter_rows(min_row=header_row + 1, values_only=True),
            start=header_row + 1,
        ):
            if row is None:
                continue

            filename = _cell_text(row[filename_col - 1]) if len(row) >= filename_col else ""
            title = _cell_text(row[title_col - 1]) if len(row) >= title_col else ""

            # Row triage:
            #   - both cells blank     -> spacer row, ignore entirely.
            #   - exactly one blank    -> incomplete; record as empty_title_rows
            #     (surfaced as a warning) but keep it OUT of the mapping.
            #   - duplicate FILENAME   -> keep the first, record the dupe.
            #   - both present, unique -> the usable FILENAME -> TITLE mapping.
            if not filename and not title:
                continue

            result.total_rows += 1

            if not filename or not title:
                result.empty_title_rows.append(
                    ExcelRow(row_number=row_idx, filename=filename, title=title)
                )
                continue

            if filename in seen_filenames:
                if filename not in duplicates:
                    duplicates.append(filename)
                continue

            seen_filenames[filename] = title
            result.mapping[filename] = title

        result.duplicate_filenames = duplicates
        logger.info(
            "Excel parsed: %d usable rows, %d duplicates, %d empty-title rows",
            len(result.mapping),
            len(duplicates),
            len(result.empty_title_rows),
        )
        return result
    finally:
        wb.close()
        if sanitized_tmp and os.path.exists(sanitized_tmp):
            try:
                os.remove(sanitized_tmp)
            except OSError:
                pass
