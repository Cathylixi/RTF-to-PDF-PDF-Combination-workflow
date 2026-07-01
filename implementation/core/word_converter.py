"""Convert RTF files to PDF through Microsoft Word COM automation."""

import os
from collections.abc import Callable
from typing import Any

import pythoncom
import win32com.client

from core.title_extractor import extract_final_title_from_doc
from utils.logger import get_logger
from utils.models import (
    STATUS_CONVERTED,
    STATUS_FAILED,
    STATUS_SKIPPED,
    BatchConversionResult,
    ConversionResult,
)

logger = get_logger(__name__)

ProgressCallback = Callable[[str], None]

WD_EXPORT_FORMAT_PDF = 17
WD_EXPORT_OPTIMIZE_FOR_PRINT = 0
WD_EXPORT_ALL_DOCUMENT = 0
WD_EXPORT_DOCUMENT_CONTENT = 0
WD_DO_NOT_SAVE_CHANGES = 0
WD_ALERTS_NONE = 0


def convert_rtf_files(
    rtf_files: list[str],
    folder_path: str,
    overwrite: bool = True,
    on_progress: ProgressCallback | None = None,
) -> BatchConversionResult:
    def progress(message: str) -> None:
        if on_progress:
            on_progress(message)

    result = BatchConversionResult(folder_path=folder_path, total_files=len(rtf_files))
    if not rtf_files:
        progress("No RTF files found.")
        return result

    progress(f"Found {len(rtf_files)} RTF file(s).")
    pythoncom.CoInitialize()
    word = None
    try:
        progress("Starting Microsoft Word in background...")
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = WD_ALERTS_NONE
        
        # Disable background spelling and grammar checks to prevent popups that block automation
        try:
            word.Options.CheckSpellingAsYouType = False
            word.Options.CheckGrammarAsYouType = False
        except Exception:
            pass

        for index, rtf_path in enumerate(rtf_files, start=1):
            progress(f"Converting {index}/{len(rtf_files)}: {os.path.basename(rtf_path)}")
            conversion = convert_rtf_to_pdf(
                rtf_path,
                overwrite=overwrite,
                word_app=word,
            )
            result.results.append(conversion)
            if conversion.status == STATUS_CONVERTED:
                result.converted += 1
                progress(f"  OK: {conversion.pdf_path}")
            elif conversion.status == STATUS_SKIPPED:
                result.skipped += 1
                progress(f"  Skipped existing PDF: {conversion.pdf_path}")
            else:
                result.failed += 1
                progress(f"  [ERROR] {conversion.error}")
    finally:
        if word is not None:
            try:
                word.Quit()
                progress("Microsoft Word closed.")
            except Exception as exc:
                logger.warning("Failed to quit Word cleanly: %s", exc)
        pythoncom.CoUninitialize()

    return result


def convert_rtf_to_pdf(
    rtf_path: str,
    overwrite: bool = True,
    word_app: Any | None = None,
) -> ConversionResult:
    input_path = os.path.abspath(rtf_path)
    output_path = _pdf_path_for_rtf(input_path)

    if not os.path.isfile(input_path):
        return ConversionResult(
            rtf_path=input_path,
            pdf_path=output_path,
            status=STATUS_FAILED,
            title="",
            error="RTF file not found",
        )

    doc = None
    try:
        doc = word_app.Documents.Open(
            input_path,
            ConfirmConversions=False,
            ReadOnly=True,
            AddToRecentFiles=False,
            Visible=False,
        )
        
        # Mark document as checked and hide errors to prevent spelling/grammar prompts during conversion
        try:
            doc.ShowSpellingErrors = False
            doc.ShowGrammaticalErrors = False
            doc.SpellingChecked = True
            doc.GrammarChecked = True
        except Exception:
            pass

        title = extract_final_title_from_doc(doc)

        if os.path.exists(output_path) and not overwrite:
            return ConversionResult(
                rtf_path=input_path,
                pdf_path=output_path,
                status=STATUS_SKIPPED,
                title=title,
            )

        doc.ExportAsFixedFormat(
            OutputFileName=output_path,
            ExportFormat=WD_EXPORT_FORMAT_PDF,
            OpenAfterExport=False,
            OptimizeFor=WD_EXPORT_OPTIMIZE_FOR_PRINT,
            Range=WD_EXPORT_ALL_DOCUMENT,
            Item=WD_EXPORT_DOCUMENT_CONTENT,
            IncludeDocProps=True,
            KeepIRM=True,
            CreateBookmarks=0,
            DocStructureTags=True,
            BitmapMissingFonts=True,
            UseISO19005_1=False,
        )
        return ConversionResult(
            rtf_path=input_path,
            pdf_path=output_path,
            status=STATUS_CONVERTED,
            title=title,
        )
    except Exception as exc:
        return ConversionResult(
            rtf_path=input_path,
            pdf_path=output_path,
            status=STATUS_FAILED,
            title="",
            error=str(exc),
        )
    finally:
        if doc is not None:
            try:
                doc.Close(SaveChanges=WD_DO_NOT_SAVE_CHANGES)
            except Exception as exc:
                logger.warning("Failed to close document %s: %s", input_path, exc)


def _pdf_path_for_rtf(rtf_path: str) -> str:
    root, _ = os.path.splitext(rtf_path)
    return root + ".pdf"
