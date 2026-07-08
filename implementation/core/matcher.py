"""Match Excel rows with PDF files."""

from utils.logger import get_logger
from utils.models import MatchedPair, MatchResult, PdfFileInfo

logger = get_logger(__name__)


def _to_pdf_name(excel_filename: str) -> str:
    """Normalize an Excel FILENAME to a PDF file name.

    Tolerates values written with or without a ``.pdf`` suffix so both
    ``t-14-01`` and ``t-14-01.pdf`` match the file ``t-14-01.pdf``.
    """
    name = excel_filename.strip()
    if name.lower().endswith(".pdf"):
        return name
    return name + ".pdf"


def match(mapping: dict[str, str], pdf_files: list[PdfFileInfo]) -> MatchResult:
    """Match an Excel FILENAME->TITLE mapping against the PDFs on disk.

    Produces four buckets:
      - ``matched``       - an Excel row that found its PDF (drives bookmarking
        and the combine order).
      - ``missing_pdfs``  - an Excel row whose PDF is NOT in the folder. The
        caller treats this as a hard error (TOC.xlsx is authoritative).
      - ``unmatched_pdfs``- a PDF present in the folder that no Excel row names;
        simply left out of the combine.
      - ``conflicts``     - duplicate names on either side (Excel or folder).
    """
    result = MatchResult()

    expected_by_pdf_name: dict[str, str] = {}
    duplicate_excel_keys: list[str] = []
    for excel_filename in mapping.keys():
        pdf_name = _to_pdf_name(excel_filename)
        if pdf_name in expected_by_pdf_name:
            if pdf_name not in duplicate_excel_keys:
                duplicate_excel_keys.append(pdf_name)
            continue
        expected_by_pdf_name[pdf_name] = excel_filename

    pdf_name_to_info: dict[str, PdfFileInfo] = {}
    duplicate_pdf_names: list[str] = []
    for pdf in pdf_files:
        if pdf.name in pdf_name_to_info:
            if pdf.name not in duplicate_pdf_names:
                duplicate_pdf_names.append(pdf.name)
            continue
        pdf_name_to_info[pdf.name] = pdf

    for pdf_name, excel_filename in expected_by_pdf_name.items():
        pdf_info = pdf_name_to_info.get(pdf_name)
        if pdf_info is None:
            result.missing_pdfs.append(excel_filename)
            continue
        title = mapping[excel_filename]
        result.matched.append(
            MatchedPair(pdf=pdf_info, excel_filename=excel_filename, title=title)
        )

    matched_pdf_names = {pair.pdf.name for pair in result.matched}
    for pdf in pdf_files:
        if pdf.name not in matched_pdf_names and pdf.name not in duplicate_pdf_names:
            if pdf.name not in expected_by_pdf_name:
                result.unmatched_pdfs.append(pdf)

    result.conflicts = duplicate_excel_keys + duplicate_pdf_names

    logger.info(
        "Match done: matched=%d unmatched_pdfs=%d missing_pdfs=%d conflicts=%d",
        len(result.matched),
        len(result.unmatched_pdfs),
        len(result.missing_pdfs),
        len(result.conflicts),
    )
    return result
