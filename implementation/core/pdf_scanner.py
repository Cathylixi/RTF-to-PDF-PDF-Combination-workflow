"""Scan and sort PDF files in a selected folder."""

import os
import re

from pypdf import PdfReader
from pypdf.errors import PdfReadError

from utils.logger import get_logger
from utils.models import (
    DEFAULT_OUTPUT_FILENAME,
    SPLIT_OUTPUT_FILENAMES,
    STATUS_PENDING,
    PdfFileInfo,
)

logger = get_logger(__name__)


def _partial_of(filename: str) -> str:
    root, ext = os.path.splitext(filename)
    return f"{root}_partial{ext}"


def natural_sort_key(path_or_name: str) -> list[object]:
    name = os.path.basename(path_or_name).lower()
    parts = re.split(r"(\d+)", name)
    return [int(part) if part.isdigit() else part for part in parts]


def scan_pdf_folder(
    folder: str,
    output_filename: str = DEFAULT_OUTPUT_FILENAME,
) -> list[PdfFileInfo]:
    if not os.path.isdir(folder):
        raise FileNotFoundError(f"Folder does not exist: {folder}")

    # Exclude every file the tool itself generates: the main output, the split
    # per-category outputs, and the "_partial" rescue variant of each.
    generated = {output_filename, *SPLIT_OUTPUT_FILENAMES.values()}
    generated |= {_partial_of(name) for name in list(generated)}
    excluded_names = {name.lower() for name in generated}
    files: list[PdfFileInfo] = []

    for name in sorted(os.listdir(folder), key=natural_sort_key):
        lower_name = name.lower()
        if not lower_name.endswith(".pdf"):
            continue
        if lower_name in excluded_names:
            continue
        if lower_name.endswith(".tmp.pdf"):
            continue

        full_path = os.path.join(folder, name)
        if not os.path.isfile(full_path):
            continue

        info = PdfFileInfo(name=name, path=full_path, status=STATUS_PENDING)

        try:
            info.size = os.path.getsize(full_path)
        except OSError as exc:
            info.error = f"Cannot read file size: {exc}"

        try:
            reader = PdfReader(full_path)
            if reader.is_encrypted:
                info.error = "PDF is encrypted"
            info.pages = len(reader.pages)
        except PdfReadError as exc:
            info.error = f"Invalid PDF: {exc}"
        except Exception as exc:
            info.error = f"Cannot open PDF: {exc}"

        files.append(info)

    logger.info("Scanned %d PDF file(s) in %s", len(files), folder)
    return files
