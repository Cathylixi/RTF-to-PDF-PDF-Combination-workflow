"""Combine PDF files and optionally create a TOC page from bookmarks."""

import os
from collections.abc import Callable

from pypdf import PdfReader, PdfWriter

from core.pdf_scanner import scan_pdf_folder
from core.toc_generator import add_toc_from_bookmarks
from utils.models import (
    DEFAULT_OUTPUT_FILENAME,
    CombineCancelledError,
    CombineResult,
    CombineStoppedError,
    PdfFileInfo,
)

ProgressCallback = Callable[[str], None]
# Called with (combined_count, total) right before the final write; return False
# to cancel writing the combined file. None means "always write" (no prompt).
ConfirmWriteCallback = Callable[[int, int], bool]


def combine_pdfs(
    folder_path: str,
    output_filename: str = DEFAULT_OUTPUT_FILENAME,
    overwrite: bool = False,
    preserve_bookmarks: bool = True,
    create_toc: bool = True,
    input_files: list[str] | None = None,
    skip_bad_files: bool = False,
    confirm_write: ConfirmWriteCallback | None = None,
    on_progress: ProgressCallback | None = None,
) -> CombineResult:
    """Combine the given PDFs into one file, optionally adding a clickable TOC.

    Inputs come either from ``input_files`` (the GUI's chosen order, trusted
    as-is) or from scanning the folder. Behavior on a PDF that can't be read:
      - ``skip_bad_files=True``  -> skip it, keep going, list it in
        ``skipped_files``; only error if EVERY file fails.
      - ``skip_bad_files=False`` -> stop at that file, rescue the ones already
        appended into a ``_partial`` PDF plus a manifest, then raise.
    The final file is written atomically (temp file + ``os.replace``) so a crash
    never leaves a half-written output in place.
    """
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
    manifest_path = os.path.join(folder_path, f"{root}_partial.filelist.txt")

    # Resume detection: if the partial file itself is among the inputs, this is a
    # continued combine (the partial holds everything done so far). The manifest
    # must then ACCUMULATE real source names across stops - we seed it from the
    # old manifest and never record the partial's own name - so a later resume
    # can tell what's already done and won't re-combine it. `total` (Y) counts
    # the real target files: previously-done (seed) + this run's non-partial ones.
    def _is_partial(path: str) -> bool:
        return os.path.basename(path).lower() == partial_filename.lower()

    resuming = any(_is_partial(p) for p in pdf_paths)
    seed_names = _read_manifest(manifest_path) if resuming else []
    total_target = len(seed_names) + sum(1 for p in pdf_paths if not _is_partial(p))

    # Hidden temp files we write to before atomically swapping into place.
    # Remove any left over from a previously interrupted run so they can't be
    # mistaken for good output or block this write.
    temp_path = os.path.join(folder_path, f".{output_filename}.tmp.pdf")
    partial_tmp = os.path.join(folder_path, f".{partial_filename}.tmp.pdf")
    for stale in (temp_path, partial_tmp):
        if os.path.exists(stale):
            os.remove(stale)

    writer = PdfWriter()
    total_pages = 0
    toc_pages = 0
    appended_paths: list[str] = []
    skipped_files: list[str] = []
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
                if skip_bad_files:
                    # Skip mode: drop the bad file and keep combining the rest.
                    skipped_files.append(file_name)
                    progress(
                        f"[WARNING] Skipped file {index}/{len(pdf_paths)} "
                        f"({file_name}): {exc}"
                    )
                    continue
                # Stop mode: stop at the bad file, keep everything so far.
                failed_info = (index, file_name, str(exc))
                progress(
                    f"[ERROR] Combine stopped at file {index}/{len(pdf_paths)}: "
                    f"{file_name}: {exc}"
                )
                break

            total_pages += page_count
            appended_paths.append(pdf_path)
            progress(f"Added {page_count} page(s) from {file_name}.")

        appended = len(appended_paths)
        # Real source names combined so far, counting across resumes and never
        # listing the partial itself: previously-done (seed) + this run's new,
        # non-partial files. This is what the manifest and the X/Y count use.
        new_real = [
            os.path.basename(p) for p in appended_paths if not _is_partial(p)
        ]
        combined_names = seed_names + new_real
        combined_count = len(combined_names)  # X (real files done)

        if appended == 0:
            if failed_info is not None:
                _, name, err = failed_info
                raise RuntimeError(f"Combine failed on the first file ({name}): {err}")
            if skipped_files:
                raise RuntimeError(
                    "Every selected PDF failed to combine: " + ", ".join(skipped_files)
                )
            raise ValueError("No PDF pages were available to combine.")

        if failed_info is not None:
            # Stop mode: rescue the combined files into a partial PDF and write a
            # manifest of the REAL source names (accumulated) so a later run can
            # resume and de-duplicate. Then raise CombineStoppedError carrying the
            # X/Y progress so the GUI can offer to continue.
            progress(
                f"Saving the {combined_count} completed file(s) to {partial_filename}..."
            )
            with open(partial_tmp, "wb") as partial_file:
                writer.write(partial_file)
            os.replace(partial_tmp, partial_path)
            try:
                with open(manifest_path, "w", encoding="utf-8") as manifest_file:
                    manifest_file.write("\n".join(combined_names))
            except OSError:
                pass
            idx, name, err = failed_info
            progress(
                f"Combined {combined_count} of {total_target} file(s) so far."
            )
            raise CombineStoppedError(
                combined=combined_count,
                total=total_target,
                partial_path=partial_path,
                stopped_file=name,
                message=(
                    f"Combine stopped at {name} ({combined_count} of "
                    f"{total_target} done): {err}. The completed file(s) were "
                    f"saved to {partial_filename}."
                ),
            )

        # Confirm-before-write: let the caller (GUI) show "Combined X of Y -
        # create the final file?" and cancel if the user declines. Nothing has
        # been written yet, so cancelling leaves the individual PDFs / TOC / any
        # partial untouched.
        if confirm_write is not None and not confirm_write(combined_count, total_target):
            progress("Write cancelled by user - no combined file was created.")
            raise CombineCancelledError(
                f"User declined to write the combined file ({combined_count} "
                f"of {total_target})."
            )

        # Atomic write: fully write the temp file first, then swap it into the
        # real output path in one step so readers never see a partial file.
        progress(f"Writing output: {output_path}")
        with open(temp_path, "wb") as output_file:
            writer.write(output_file)

        os.replace(temp_path, output_path)
        progress(f"Combined {combined_count} of {total_target} file(s).")
        if skipped_files:
            progress(
                f"Combine completed with {len(skipped_files)} file(s) skipped: "
                + ", ".join(skipped_files)
            )
        else:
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
        input_files=appended_paths,
        total_pages=total_pages,
        toc_pages=toc_pages,
        skipped_files=skipped_files,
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


def _read_manifest(manifest_path: str) -> list[str]:
    """Return the source names listed in an existing ``_partial`` manifest.

    Used to seed the manifest when resuming so already-combined files are
    accumulated (not lost) across repeated stops. Missing/unreadable -> [].
    """
    if not os.path.isfile(manifest_path):
        return []
    try:
        with open(manifest_path, encoding="utf-8") as manifest_file:
            return [line.strip() for line in manifest_file if line.strip()]
    except OSError:
        return []
