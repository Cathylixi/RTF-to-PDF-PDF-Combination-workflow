"""End-to-end SAS-TOC workflow orchestration.

Three orchestrators are exposed here:

- ``run_sas_toc_workflow``: legacy workflow that accepts an existing
  Excel mapping plus a PDF folder, writes bookmarks and combines PDFs.
- ``run_rtf_conversion_phase`` / ``run_combine_phase``: the new two-step
  pipeline. Phase 1 converts RTF files to PDFs and extracts titles; the
  GUI then pops a sorting dialog so the user can adjust the combine
  order; Phase 2 writes ``TOC.xlsx`` from the ordered results, applies
  bookmarks, and combines PDFs with a clickable TOC.
- ``run_rtf_sas_toc_workflow``: convenience wrapper that runs both
  phases back-to-back using the default (auto-detected) combine order.
  Kept for backward compatibility and for headless usage.
"""

import os
import shutil
from collections.abc import Callable

from core.bookmark_writer import write_bookmark
from core.excel_reader import read_excel_mapping
from core.matcher import match
from core.pdf_combiner import combine_pdfs
from core.pdf_scanner import scan_pdf_folder
from core.rtf_scanner import scan_rtf_files
from core.sorter import (
    DEFAULT_CATEGORY_ORDER,
    detect_category,
    flatten_grouped_results,
    group_results_by_category,
)
from core.toc_excel_writer import DEFAULT_TOC_FILENAME, write_toc_excel
from core.word_converter import convert_rtf_files
from utils.models import (
    DEFAULT_OUTPUT_FILENAME,
    SPLIT_OUTPUT_FILENAMES,
    STATUS_CONVERTED,
    STATUS_FAILED,
    STATUS_NO_PDF,
    STATUS_PENDING,
    STATUS_WRITTEN,
    ConversionResult,
    FileResult,
    PdfFileInfo,
    Phase1Result,
    WorkflowResult,
)

ProgressCallback = Callable[[str], None]


def run_sas_toc_workflow(
    excel_path: str,
    folder_path: str,
    output_filename: str = DEFAULT_OUTPUT_FILENAME,
    overwrite_output: bool = False,
    create_toc: bool = True,
    on_progress: ProgressCallback | None = None,
) -> WorkflowResult:
    def progress(message: str) -> None:
        if on_progress:
            on_progress(message)

    result = WorkflowResult(excel_path=excel_path, folder_path=folder_path)

    progress("Step 1/5: Reading Excel mapping...")
    excel_result = read_excel_mapping(excel_path)
    result.total_excel_rows = excel_result.total_rows
    result.empty_titles = len(excel_result.empty_title_rows)

    if not excel_result.is_valid:
        missing = ", ".join(excel_result.missing_columns)
        raise ValueError(f"Excel file is missing required column(s): {missing}")

    if excel_result.duplicate_filenames:
        progress(
            "[WARNING] Duplicate Excel FILENAME values skipped: "
            + ", ".join(excel_result.duplicate_filenames)
        )

    if excel_result.empty_title_rows:
        progress(
            f"[WARNING] {len(excel_result.empty_title_rows)} row(s) skipped due to empty FILENAME or FINAL_TITLE."
        )

    progress("Step 2/5: Scanning PDF folder...")
    pdf_files = scan_pdf_folder(folder_path, output_filename=output_filename)
    result.scanned_pdfs = len(pdf_files)

    progress("Step 3/5: Matching Excel rows to PDFs...")
    match_result = match(excel_result.mapping, pdf_files)
    result.matched = len(match_result.matched)
    result.missing_pdfs = len(match_result.missing_pdfs)
    result.unmatched_pdfs = len(match_result.unmatched_pdfs)
    result.conflicts = len(match_result.conflicts)

    for excel_filename in match_result.missing_pdfs:
        result.file_results.append(
            FileResult(
                pdf_name="",
                excel_filename=excel_filename,
                title=excel_result.mapping.get(excel_filename, ""),
                status=STATUS_NO_PDF,
                error="PDF not found",
            )
        )

    if match_result.conflicts:
        progress("[WARNING] Conflicts detected: " + ", ".join(match_result.conflicts))
    if match_result.unmatched_pdfs:
        progress(
            f"[WARNING] {len(match_result.unmatched_pdfs)} PDF file(s) are not listed in Excel."
        )

    # The Excel mapping is authoritative: every file it names must have a PDF.
    if match_result.missing_pdfs:
        missing = ", ".join(match_result.missing_pdfs)
        progress(
            f"[ERROR] {len(match_result.missing_pdfs)} file(s) listed in the Excel "
            f"have no PDF in the folder: {missing}"
        )
        raise FileNotFoundError(
            f"{len(match_result.missing_pdfs)} file(s) listed in the Excel have no "
            f"PDF in the folder: {missing}. Every listed file must have a matching "
            "PDF. Add the missing PDF(s) or remove those rows, then retry."
        )

    progress("Step 4/5: Writing bookmarks into matched PDFs...")
    for index, pair in enumerate(match_result.matched, start=1):
        progress(f"Bookmark {index}/{len(match_result.matched)}: {pair.pdf.name}")
        write_result = write_bookmark(pair.pdf.path, pair.title)
        if write_result.success:
            result.bookmarks_written += 1
            result.file_results.append(
                FileResult(
                    pdf_name=pair.pdf.name,
                    excel_filename=pair.excel_filename,
                    title=pair.title,
                    status=STATUS_WRITTEN,
                )
            )
        else:
            result.bookmark_failures += 1
            result.file_results.append(
                FileResult(
                    pdf_name=pair.pdf.name,
                    excel_filename=pair.excel_filename,
                    title=pair.title,
                    status=STATUS_FAILED,
                    error=write_result.error,
                )
            )
            progress(f"[ERROR] Failed to write bookmark for {pair.pdf.name}: {write_result.error}")

    if result.bookmarks_written == 0:
        raise RuntimeError("No bookmarks were written. Aborting combine step.")

    progress("Step 5/5: Combining PDFs and creating TOC...")
    combine_result = combine_pdfs(
        folder_path,
        output_filename=output_filename,
        overwrite=overwrite_output,
        preserve_bookmarks=True,
        create_toc=create_toc,
        on_progress=on_progress,
    )

    result.output_path = combine_result.output_path
    result.combined_files = combine_result.total_files
    result.total_pages = combine_result.total_pages
    result.toc_pages = combine_result.toc_pages

    progress("SAS-TOC workflow completed successfully.")
    return result


def run_rtf_conversion_phase(
    folder_path: str,
    recursive: bool = False,
    overwrite_pdfs: bool = True,
    output_filename: str = DEFAULT_OUTPUT_FILENAME,
    overwrite_output: bool = False,
    create_toc: bool = True,
    split_by_tfl: bool = False,
    skip_bad_files: bool = False,
    rtf_files: list[str] | None = None,
    on_progress: ProgressCallback | None = None,
) -> Phase1Result:
    """Phase 1: convert the RTF files to PDF, return what's needed by the
    combine phase (and by the GUI sort dialog).

    When ``rtf_files`` is provided (e.g. a user-selected subset from the GUI),
    exactly those files are converted. When it is ``None`` the folder is scanned
    and every RTF is converted (the original behavior)."""

    def progress(message: str) -> None:
        if on_progress:
            on_progress(message)

    if rtf_files is None:
        progress("Step 1/2: Scanning RTF files...")
        rtf_files = scan_rtf_files(folder_path, recursive=recursive)
    else:
        progress("Step 1/2: Using selected RTF files...")
    if not rtf_files:
        raise ValueError(f"No RTF files found in {folder_path}.")
    progress(f"Found {len(rtf_files)} RTF file(s).")

    progress("Step 2/2: Converting RTF files to PDF and extracting titles...")
    conversion = convert_rtf_files(
        rtf_files,
        folder_path=folder_path,
        overwrite=overwrite_pdfs,
        on_progress=on_progress,
    )

    successful_results = [r for r in conversion.results if r.success]
    if not successful_results:
        raise RuntimeError(
            "No PDF files were generated from the RTF folder. Aborting workflow."
        )

    progress(
        f"RTF-to-PDF complete: converted={conversion.converted} "
        f"skipped={conversion.skipped} failed={conversion.failed}."
    )

    return Phase1Result(
        folder_path=folder_path,
        recursive=recursive,
        overwrite_pdfs=overwrite_pdfs,
        overwrite_output=overwrite_output,
        create_toc=create_toc,
        split_by_tfl=split_by_tfl,
        skip_bad_files=skip_bad_files,
        from_conversion=True,  # RTF flow -> enables the "converted X/Y" prompt
        output_filename=output_filename,
        rtf_total=len(rtf_files),
        rtf_converted=conversion.converted,
        rtf_skipped=conversion.skipped,
        rtf_failed=conversion.failed,
        successful_results=successful_results,
    )


def build_pdf_phase1(
    folder_path: str,
    excel_path: str,
    overwrite_output: bool = False,
    create_toc: bool = True,
    split_by_tfl: bool = False,
    skip_bad_files: bool = False,
    base_pdf: str = "",
    output_filename: str = DEFAULT_OUTPUT_FILENAME,
    selected_pdf_paths: set[str] | None = None,
    on_progress: ProgressCallback | None = None,
) -> Phase1Result:
    """Build a ``Phase1Result`` from existing PDFs + an Excel title mapping,
    skipping RTF-to-PDF conversion entirely.

    Titles come from the Excel (``FILENAME`` -> ``FINAL_TITLE``); each existing
    PDF is wrapped in a ``ConversionResult`` (with ``rtf_path`` set to the PDF
    path so downstream naming/matching keeps working) so the rest of the
    workflow - the sort dialog, ``TOC.xlsx`` rewrite, bookmarks and combine -
    can be reused unchanged.
    """

    def progress(message: str) -> None:
        if on_progress:
            on_progress(message)

    progress("Step 1/2: Reading title Excel...")
    excel_result = read_excel_mapping(excel_path)
    if not excel_result.is_valid:
        missing = ", ".join(excel_result.missing_columns)
        raise ValueError(f"Excel file is missing required column(s): {missing}")
    progress(f"Loaded {len(excel_result.mapping)} title row(s) from Excel.")

    progress("Step 2/2: Scanning existing PDF files...")
    pdf_files = scan_pdf_folder(folder_path, output_filename=output_filename)
    if selected_pdf_paths is not None:
        pdf_files = [pdf for pdf in pdf_files if pdf.path in selected_pdf_paths]
    if not pdf_files:
        raise ValueError(f"No PDF files found in {folder_path}.")
    progress(f"Found {len(pdf_files)} PDF file(s).")

    results: list[ConversionResult] = []
    matched_keys: set[str] = set()
    missing_titles: list[str] = []

    for pdf in pdf_files:
        base_name = os.path.splitext(pdf.name)[0]
        # Tolerate Excel FILENAME values written with or without a .pdf suffix.
        title = excel_result.mapping.get(base_name) or excel_result.mapping.get(pdf.name) or ""
        if title:
            matched_keys.add(base_name)
            matched_keys.add(pdf.name)
        else:
            missing_titles.append(pdf.name)
        results.append(
            ConversionResult(
                rtf_path=pdf.path,
                pdf_path=pdf.path,
                status=STATUS_CONVERTED,
                title=title,
            )
        )

    if missing_titles:
        progress(
            f"[WARNING] {len(missing_titles)} PDF(s) had no matching title in the "
            "Excel and will be grouped under 'Other': " + ", ".join(missing_titles)
        )

    unused_excel = [name for name in excel_result.mapping if name not in matched_keys]
    if unused_excel:
        progress(
            f"[WARNING] {len(unused_excel)} Excel row(s) had no matching PDF: "
            + ", ".join(unused_excel)
        )

    return Phase1Result(
        folder_path=folder_path,
        recursive=False,
        overwrite_pdfs=False,
        overwrite_output=overwrite_output,
        create_toc=create_toc,
        split_by_tfl=split_by_tfl,
        skip_bad_files=skip_bad_files,
        base_pdf=base_pdf,
        output_filename=output_filename,
        rtf_total=len(pdf_files),
        rtf_converted=len(pdf_files),
        rtf_skipped=0,
        rtf_failed=0,
        successful_results=results,
    )


def run_combine_phase(
    phase1: Phase1Result,
    ordered_results: list[ConversionResult],
    reuse_existing_toc: bool = False,
    confirm_write: Callable[[int, int], bool] | None = None,
    on_progress: ProgressCallback | None = None,
) -> WorkflowResult:
    """Phase 2: take the user-ordered ConversionResult list, write TOC.xlsx,
    apply bookmarks, and combine the PDFs.

    When ``reuse_existing_toc`` is True and a ``TOC.xlsx`` already exists in the
    folder (the GUI wrote it and paused so the user could hand-edit titles), the
    write step is skipped and the edited file is read as-is. Titles for the
    bookmarks and clickable TOC then come from the user's edits."""

    def progress(message: str) -> None:
        if on_progress:
            on_progress(message)

    if not ordered_results:
        raise ValueError("Combine phase received an empty ordered list.")

    folder_path = phase1.folder_path
    output_filename = phase1.output_filename

    result = WorkflowResult(folder_path=folder_path)
    result.rtf_total = phase1.rtf_total
    result.rtf_converted = phase1.rtf_converted
    result.rtf_skipped = phase1.rtf_skipped
    result.rtf_failed = phase1.rtf_failed

    # --- Step 1/6: obtain the TOC.xlsx that drives titles and matching ---------
    # Two ways to get here:
    #   (a) reuse_existing_toc=True  -> the GUI already wrote TOC.xlsx before this
    #       phase and paused so the user could hand-edit titles that couldn't be
    #       read from the report header. We must NOT overwrite those edits, so we
    #       read the existing file as-is. The user's titles then flow through into
    #       the bookmarks (step 5) and the clickable TOC page (step 6).
    #   (b) otherwise -> generate TOC.xlsx fresh from the ordered results (the
    #       original behavior, used when no title-review pause happened).
    # The `os.path.isfile` guard makes (a) fall back to (b) if the file is gone
    # (e.g. the user deleted it after the pause) so the run never crashes here.
    existing_toc = os.path.join(folder_path, DEFAULT_TOC_FILENAME)
    if reuse_existing_toc and os.path.isfile(existing_toc):
        toc_path = existing_toc
        progress("Step 1/6: Using edited TOC.xlsx (titles from your review)...")
    else:
        progress("Step 1/6: Writing TOC.xlsx with user-defined order...")
        toc_path = write_toc_excel(folder_path, ordered_results)
        progress(f"TOC Excel written: {toc_path}")
    result.toc_excel_path = toc_path
    result.excel_path = toc_path

    progress("Step 2/6: Reading generated TOC.xlsx...")
    excel_result = read_excel_mapping(toc_path)
    result.total_excel_rows = excel_result.total_rows
    result.empty_titles = len(excel_result.empty_title_rows)

    if not excel_result.is_valid:
        missing = ", ".join(excel_result.missing_columns)
        raise ValueError(f"Generated TOC.xlsx is missing required column(s): {missing}")

    if excel_result.empty_title_rows:
        progress(
            f"[WARNING] {len(excel_result.empty_title_rows)} row(s) skipped due to empty FINAL_TITLE."
        )

    progress("Step 3/6: Collecting generated PDFs in user-defined order...")
    ordered_pdf_paths = [r.pdf_path for r in ordered_results if os.path.exists(r.pdf_path)]
    pdf_infos = _pdf_infos_from_paths(ordered_pdf_paths)
    result.scanned_pdfs = len(pdf_infos)
    progress(f"Collected {len(pdf_infos)} generated PDF(s) for matching.")

    progress("Step 4/6: Matching TOC rows to PDFs...")
    match_result = match(excel_result.mapping, pdf_infos)
    result.matched = len(match_result.matched)
    result.missing_pdfs = len(match_result.missing_pdfs)
    result.unmatched_pdfs = len(match_result.unmatched_pdfs)
    result.conflicts = len(match_result.conflicts)

    for excel_filename in match_result.missing_pdfs:
        result.file_results.append(
            FileResult(
                pdf_name="",
                excel_filename=excel_filename,
                title=excel_result.mapping.get(excel_filename, ""),
                status=STATUS_NO_PDF,
                error="PDF not found",
            )
        )

    if match_result.conflicts:
        progress("[WARNING] Conflicts detected: " + ", ".join(match_result.conflicts))
    if match_result.unmatched_pdfs:
        progress(
            f"[WARNING] {len(match_result.unmatched_pdfs)} PDF file(s) are not listed in Excel."
        )

    # TOC.xlsx is the authoritative list: every file it names must have a PDF in
    # the folder. If any is missing, stop with a clear error instead of silently
    # combining a subset.
    if match_result.missing_pdfs:
        missing = ", ".join(match_result.missing_pdfs)
        progress(
            f"[ERROR] {len(match_result.missing_pdfs)} file(s) listed in TOC.xlsx "
            f"have no PDF in the folder: {missing}"
        )
        raise FileNotFoundError(
            f"{len(match_result.missing_pdfs)} file(s) listed in TOC.xlsx have no "
            f"PDF in the folder: {missing}. Every file in TOC.xlsx must have a "
            "matching PDF. Add the missing PDF(s) or remove those rows from "
            "TOC.xlsx, then retry."
        )

    progress("Step 5/6: Writing bookmarks into matched PDFs...")
    for index, pair in enumerate(match_result.matched, start=1):
        progress(f"Bookmark {index}/{len(match_result.matched)}: {pair.pdf.name}")
        write_result = write_bookmark(pair.pdf.path, pair.title)
        if write_result.success:
            result.bookmarks_written += 1
            result.file_results.append(
                FileResult(
                    pdf_name=pair.pdf.name,
                    excel_filename=pair.excel_filename,
                    title=pair.title,
                    status=STATUS_WRITTEN,
                )
            )
        else:
            result.bookmark_failures += 1
            result.file_results.append(
                FileResult(
                    pdf_name=pair.pdf.name,
                    excel_filename=pair.excel_filename,
                    title=pair.title,
                    status=STATUS_FAILED,
                    error=write_result.error,
                )
            )
            progress(
                f"[ERROR] Failed to write bookmark for {pair.pdf.name}: {write_result.error}"
            )

    if result.bookmarks_written == 0:
        raise RuntimeError("No bookmarks were written. Aborting combine step.")

    progress("Step 6/6: Combining PDFs and creating clickable TOC...")
    # Combine in TOC.xlsx ROW order. The Excel read back in step 2 is the final
    # say on order: the sort dialog only seeds the initial rows, but the user can
    # reorder rows during the title-review pause, and the saved TOC is what we
    # read here. `excel_result.mapping` preserves the TOC's top-to-bottom row
    # order, so ordering by each matched row's position in it makes the combined
    # PDF follow exactly what the user saved. (When no review happened, the TOC
    # was written straight from the sort-dialog order, so this is identical to it.)
    toc_row_index = {fname: i for i, fname in enumerate(excel_result.mapping.keys())}
    ordered_pairs = sorted(
        match_result.matched,
        key=lambda pair: toc_row_index.get(pair.excel_filename, len(toc_row_index)),
    )
    bookmarked_paths = [pair.pdf.path for pair in ordered_pairs]

    if phase1.split_by_tfl:
        _combine_split_by_tfl(
            result,
            match_result.matched,
            bookmarked_paths,
            folder_path,
            phase1,
            progress,
            on_progress,
        )
    else:
        # Resume: if a partial base PDF is provided, put it first so the
        # already-combined files lead and the newly-selected ones follow.
        combine_inputs = list(bookmarked_paths)
        resuming = bool(phase1.base_pdf) and os.path.exists(phase1.base_pdf)
        if resuming:
            progress(f"Resuming from {os.path.basename(phase1.base_pdf)}...")
            combine_inputs = [phase1.base_pdf] + combine_inputs

        combine_result = combine_pdfs(
            folder_path,
            output_filename=output_filename,
            overwrite=phase1.overwrite_output,
            preserve_bookmarks=True,
            create_toc=phase1.create_toc,
            input_files=combine_inputs,
            skip_bad_files=phase1.skip_bad_files,
            confirm_write=confirm_write,  # ask "create the final file?" before writing
            on_progress=on_progress,
        )
        result.output_path = combine_result.output_path
        result.output_paths = [combine_result.output_path]
        result.combined_files = combine_result.total_files
        result.total_pages = combine_result.total_pages
        result.toc_pages = combine_result.toc_pages
        result.skipped_files = list(combine_result.skipped_files)

        if resuming:
            # The partial has been folded into the complete output; remove it
            # and its manifest so they are not left behind or re-used.
            base_root = os.path.splitext(phase1.base_pdf)[0]
            for leftover in (phase1.base_pdf, f"{base_root}.filelist.txt"):
                if os.path.exists(leftover):
                    try:
                        os.remove(leftover)
                    except OSError:
                        pass
            progress("Removed the partial file after resuming.")

    progress("Full RTF-to-SAS-TOC workflow completed successfully.")
    return result


def run_rtf_sas_toc_workflow(
    folder_path: str,
    recursive: bool = False,
    overwrite_pdfs: bool = True,
    output_filename: str = DEFAULT_OUTPUT_FILENAME,
    overwrite_output: bool = False,
    create_toc: bool = True,
    on_progress: ProgressCallback | None = None,
) -> WorkflowResult:
    """Convenience wrapper that runs phase 1 and phase 2 back-to-back
    using the default (auto-detected) combine order."""

    phase1 = run_rtf_conversion_phase(
        folder_path,
        recursive=recursive,
        overwrite_pdfs=overwrite_pdfs,
        output_filename=output_filename,
        overwrite_output=overwrite_output,
        create_toc=create_toc,
        on_progress=on_progress,
    )

    grouped = group_results_by_category(phase1.successful_results)
    ordered = flatten_grouped_results(grouped, list(DEFAULT_CATEGORY_ORDER))

    return run_combine_phase(phase1, ordered, on_progress=on_progress)


def find_partial_resume(
    folder_path: str,
    output_filename: str = DEFAULT_OUTPUT_FILENAME,
) -> tuple[str, set[str]] | None:
    """If a previous stopped run left a partial PDF plus its manifest, return
    ``(partial_path, already_combined_names)``; otherwise ``None``.

    ``already_combined_names`` are the source PDF file names already folded into
    the partial, used to pre-uncheck them in the file-selection dialog.
    """
    root, ext = os.path.splitext(output_filename)
    partial_path = os.path.join(folder_path, f"{root}_partial{ext}")
    manifest_path = os.path.join(folder_path, f"{root}_partial.filelist.txt")
    if not (os.path.isfile(partial_path) and os.path.isfile(manifest_path)):
        return None
    try:
        with open(manifest_path, encoding="utf-8") as manifest_file:
            names = {line.strip() for line in manifest_file if line.strip()}
    except OSError:
        return None
    return partial_path, names


def add_external_pdfs(
    folder_path: str,
    source_paths: list[str],
    on_progress: ProgressCallback | None = None,
) -> list[ConversionResult]:
    """Copy already-existing PDFs into the working folder and wrap them as
    ``ConversionResult`` items so they can be combined alongside converted RTFs.

    The originals are never modified: each source is copied into ``folder_path``
    under a collision-safe name, and the bookmark title is the source file's
    base name. Returns one ``ConversionResult`` per successfully copied file.
    """

    def progress(message: str) -> None:
        if on_progress:
            on_progress(message)

    results: list[ConversionResult] = []
    for source in source_paths:
        base = os.path.basename(source)
        title = os.path.splitext(base)[0]
        dest = _unique_destination(folder_path, base)
        try:
            shutil.copy2(source, dest)
        except Exception as exc:
            progress(f"[WARNING] Could not add {base}: {exc}")
            continue
        results.append(
            ConversionResult(
                rtf_path=dest,
                pdf_path=dest,
                status=STATUS_CONVERTED,
                title=title,
            )
        )
        progress(f"Added existing PDF: {os.path.basename(dest)}")
    return results


def _unique_destination(folder_path: str, base_name: str) -> str:
    """Return a path in ``folder_path`` for ``base_name`` that does not collide
    with an existing file (appending ``_added``, ``_added2``, ... as needed)."""
    dest = os.path.join(folder_path, base_name)
    if not os.path.exists(dest):
        return dest
    root, ext = os.path.splitext(base_name)
    counter = 1
    while True:
        suffix = "_added" if counter == 1 else f"_added{counter}"
        candidate = os.path.join(folder_path, f"{root}{suffix}{ext}")
        if not os.path.exists(candidate):
            return candidate
        counter += 1


def _pdf_infos_from_paths(pdf_paths: list[str]) -> list[PdfFileInfo]:
    infos: list[PdfFileInfo] = []
    for path in pdf_paths:
        name = os.path.basename(path)
        info = PdfFileInfo(name=name, path=path, status=STATUS_PENDING)
        try:
            info.size = os.path.getsize(path)
        except OSError:
            pass
        infos.append(info)
    return infos


def _combine_split_by_tfl(
    result: WorkflowResult,
    matched_pairs: list,
    bookmarked_paths: list[str],
    folder_path: str,
    phase1: Phase1Result,
    progress: Callable[[str], None],
    on_progress: ProgressCallback | None,
) -> None:
    """Combine into one file per TFL category instead of a single big PDF.

    ``bookmarked_paths`` is already in the user-defined order; we bucket those
    paths by the category of their matched title and combine each non-empty
    category into its own ``combined_<category>.pdf`` (each with its own
    bookmarks + clickable TOC). One category failing does not stop the others.
    """
    title_by_path = {pair.pdf.path: pair.title for pair in matched_pairs}

    groups: dict[str, list[str]] = {}
    for path in bookmarked_paths:
        category = detect_category(title_by_path.get(path, ""))
        groups.setdefault(category, []).append(path)

    produced = 0
    for category in DEFAULT_CATEGORY_ORDER:
        paths = groups.get(category)
        if not paths:
            continue
        out_name = SPLIT_OUTPUT_FILENAMES[category]
        progress(f"Combining {len(paths)} {category} file(s) into {out_name}...")
        try:
            combine_result = combine_pdfs(
                folder_path,
                output_filename=out_name,
                overwrite=phase1.overwrite_output,
                preserve_bookmarks=True,
                create_toc=phase1.create_toc,
                input_files=paths,
                skip_bad_files=phase1.skip_bad_files,
                on_progress=on_progress,
            )
        except Exception as exc:
            progress(f"[ERROR] Failed to combine {category} into {out_name}: {exc}")
            continue

        produced += 1
        result.output_paths.append(combine_result.output_path)
        if not result.output_path:
            result.output_path = combine_result.output_path
        result.combined_files += combine_result.total_files
        result.total_pages += combine_result.total_pages
        result.toc_pages += combine_result.toc_pages
        result.skipped_files.extend(combine_result.skipped_files)
        progress(f"Wrote {out_name} ({combine_result.total_pages} page(s)).")

    if produced == 0:
        raise RuntimeError("No split PDF files were produced.")

