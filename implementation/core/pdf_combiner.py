"""Combine PDF files and optionally create a TOC page from bookmarks."""

import os
from collections.abc import Callable

from pypdf import PdfReader, PdfWriter

from core.pdf_scanner import scan_pdf_folder
from core.toc_generator import add_toc_from_bookmarks
from utils.models import DEFAULT_OUTPUT_FILENAME, CombineResult, PdfFileInfo

ProgressCallback = Callable[[str], None]


def combine_pdfs(
    folder_path: str,
    output_filename: str = DEFAULT_OUTPUT_FILENAME,
    overwrite: bool = False,
    preserve_bookmarks: bool = True,
    create_toc: bool = True,
    input_files: list[str] | None = None,
    on_progress: ProgressCallback | None = None,
) -> CombineResult:
    def progress(message: str) -> None:
        if on_progress:
            on_progress(message)

    if not folder_path:
        raise ValueError("Please select a PDF folder first.")
    if not os.path.isdir(folder_path):
        raise FileNotFoundError(f"Folder does not exist: {folder_path}")

    pdf_paths = _resolve_input_files(folder_path, output_filename, input_files)
    if not pdf_paths:
        raise ValueError("No PDF files were found for the combine step.")

    output_path = os.path.join(folder_path, output_filename)
    if os.path.exists(output_path) and not overwrite:
        raise FileExistsError(f"Output file already exists: {output_path}")

    root, ext = os.path.splitext(output_filename)
    partial_filename = f"{root}_partial{ext}"
    partial_path = os.path.join(folder_path, partial_filename)

    temp_path = os.path.join(folder_path, f".{output_filename}.tmp.pdf")
    partial_tmp = os.path.join(folder_path, f".{partial_filename}.tmp.pdf")
    for stale in (temp_path, partial_tmp):
        if os.path.exists(stale):
            os.remove(stale)

    writer = PdfWriter()
    total_pages = 0
    toc_pages = 0
    appended = 0
    failed_info: tuple[int, str, str] | None = None

    progress(f"Combining {len(pdf_paths)} PDF file(s).")
    progress("Combine order:")
    for index, pdf_path in enumerate(pdf_paths, start=1):
        progress(f"  {index}. {os.path.basename(pdf_path)}")

    try:
        for index, pdf_path in enumerate(pdf_paths, start=1):
            file_name = os.path.basename(pdf_path)
            progress(f"Reading {index}/{len(pdf_paths)}: {file_name}")

            try:
                reader = PdfReader(pdf_path)
                if reader.is_encrypted:
                    raise RuntimeError(f"Cannot combine encrypted PDF: {file_name}")
                page_count = len(reader.pages)
                writer.append(pdf_path, import_outline=preserve_bookmarks)
            except Exception as exc:
                # Stop at the first bad file, keep everything combined so far.
                failed_info = (index, file_name, str(exc))
                progress(
                    f"[ERROR] Combine stopped at file {index}/{len(pdf_paths)}: "
                    f"{file_name}: {exc}"
                )
                break

            total_pages += page_count
            appended += 1
            progress(f"Added {page_count} page(s) from {file_name}.")

        if appended == 0:
            if failed_info is not None:
                _, name, err = failed_info
                raise RuntimeError(f"Combine failed on the first file ({name}): {err}")
            raise ValueError("No PDF pages were available to combine.")

        if failed_info is not None:
            # Rescue the successfully-combined files into a partial PDF, then
            # report the failure so the caller knows it did not fully succeed.
            progress(
                f"Saving the first {appended} successful file(s) to {partial_filename}..."
            )
            with open(partial_tmp, "wb") as partial_file:
                writer.write(partial_file)
            os.replace(partial_tmp, partial_path)
            idx, name, err = failed_info
            raise RuntimeError(
                f"Combine stopped at file {idx}/{len(pdf_paths)} ({name}): {err}. "
                f"The first {appended} file(s) were saved to {partial_filename}."
            )

        progress(f"Writing output: {output_path}")
        with open(temp_path, "wb") as output_file:
            writer.write(output_file)

        os.replace(temp_path, output_path)
        progress("Combine completed successfully.")

        if create_toc:
            toc_pages = add_toc_from_bookmarks(output_path, on_progress=on_progress)
    except Exception:
        for stale in (temp_path, partial_tmp):
            if os.path.exists(stale):
                try:
                    os.remove(stale)
                except OSError:
                    pass
        raise

    return CombineResult(
        folder_path=folder_path,
        output_path=output_path,
        input_files=pdf_paths,
        total_pages=total_pages,
        toc_pages=toc_pages,
    )


def _resolve_input_files(
    folder_path: str,
    output_filename: str,
    input_files: list[str] | None,
) -> list[str]:
    """Return the PDF paths to combine in their final order.

    When ``input_files`` is provided we trust the caller's order (the
    GUI sort dialog produces it) and only filter out non-PDFs and the
    output file itself. When ``input_files`` is ``None`` we fall back to
    scanning the folder, which already applies a natural sort.
    """
    if input_files is not None:
        return [
            path
            for path in input_files
            if os.path.isfile(path)
            and path.lower().endswith(".pdf")
            and os.path.basename(path).lower() != output_filename.lower()
        ]

    scanned: list[PdfFileInfo] = scan_pdf_folder(folder_path, output_filename)
    return [pdf.path for pdf in scanned]
