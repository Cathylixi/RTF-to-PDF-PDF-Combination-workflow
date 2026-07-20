"""Shared data structures for the SAS-TOC workflow."""

from dataclasses import dataclass, field

DEFAULT_OUTPUT_FILENAME = "combined_pdf.pdf"


class CombineCancelledError(Exception):
    """Raised when the user declines the "create the final file?" confirmation.

    The merge succeeded in memory but the user chose not to write it out, so no
    combined PDF is produced (individual PDFs, TOC.xlsx and any partial are kept).
    """


class CombineStoppedError(Exception):
    """Raised by ``combine_pdfs`` (stop mode) when a PDF can't be added.

    Unlike a plain error, this carries the progress so the GUI can show an
    "X of Y" prompt and offer to resume: the already-combined files are saved
    to a ``_partial`` PDF, and ``combined``/``total`` count REAL source files
    (across resumes), not the partial itself.
    """

    def __init__(
        self,
        combined: int,
        total: int,
        partial_path: str,
        stopped_file: str,
        message: str = "",
    ) -> None:
        self.combined = combined
        self.total = total
        self.partial_path = partial_path
        self.stopped_file = stopped_file
        super().__init__(
            message
            or f"Combine stopped at {stopped_file} ({combined} of {total} done)."
        )

# When "Split by TFL" is enabled, each category is combined into its own file.
SPLIT_OUTPUT_FILENAMES = {
    "Table": "combined_table.pdf",
    "Figure": "combined_figure.pdf",
    "Listing": "combined_listing.pdf",
    "Other": "combined_other.pdf",
}

STATUS_PENDING = "pending"
STATUS_WRITTEN = "written"
STATUS_FAILED = "failed"
STATUS_NO_TITLE = "no_title"
STATUS_NO_PDF = "no_pdf"
STATUS_CONFLICT = "conflict"
STATUS_CONVERTED = "converted"
STATUS_SKIPPED = "skipped"


@dataclass
class ExcelRow:
    row_number: int
    filename: str
    title: str


@dataclass
class ExcelMappingResult:
    mapping: dict[str, str] = field(default_factory=dict)
    duplicate_filenames: list[str] = field(default_factory=list)
    empty_title_rows: list[ExcelRow] = field(default_factory=list)
    missing_columns: list[str] = field(default_factory=list)
    total_rows: int = 0

    @property
    def is_valid(self) -> bool:
        return not self.missing_columns


@dataclass
class PdfFileInfo:
    name: str
    path: str
    size: int = 0
    pages: int = 0
    status: str = STATUS_PENDING
    error: str = ""


@dataclass
class MatchedPair:
    pdf: PdfFileInfo
    excel_filename: str
    title: str


@dataclass
class MatchResult:
    matched: list[MatchedPair] = field(default_factory=list)
    unmatched_pdfs: list[PdfFileInfo] = field(default_factory=list)
    missing_pdfs: list[str] = field(default_factory=list)
    conflicts: list[str] = field(default_factory=list)


@dataclass
class WriteResult:
    success: bool
    error: str = ""


@dataclass
class FileResult:
    pdf_name: str
    excel_filename: str
    title: str
    status: str
    error: str = ""


@dataclass
class ConversionResult:
    rtf_path: str
    pdf_path: str
    status: str
    title: str = ""
    error: str = ""

    @property
    def success(self) -> bool:
        return self.status in {STATUS_CONVERTED, STATUS_SKIPPED}


@dataclass
class BatchConversionResult:
    folder_path: str
    toc_path: str = ""
    total_files: int = 0
    converted: int = 0
    skipped: int = 0
    failed: int = 0
    results: list[ConversionResult] = field(default_factory=list)


@dataclass
class Phase1Result:
    """Bundle produced by the RTF-to-PDF stage and consumed by the combine stage.

    Captures the user-selected options so the combine stage can be run later
    (after the user finishes adjusting the combine order in the GUI dialog).
    """

    folder_path: str
    recursive: bool = False
    overwrite_pdfs: bool = True        # overwrite per-file PDFs during RTF conversion
    overwrite_output: bool = False     # overwrite the final combined_pdf.pdf
    create_toc: bool = True            # draw the clickable TOC page in the output
    split_by_tfl: bool = False         # one file per T/F/L category instead of one combined
    skip_bad_files: bool = False       # skip unreadable PDFs vs stop-and-keep-a-partial
    base_pdf: str = ""                 # a "_partial" PDF to resume/build on top of (de-dup)
    from_conversion: bool = False      # True only for the RTF flow (gates the "converted X/Y" prompt)
    output_filename: str = DEFAULT_OUTPUT_FILENAME
    rtf_total: int = 0
    rtf_converted: int = 0
    rtf_skipped: int = 0
    rtf_failed: int = 0
    successful_results: list[ConversionResult] = field(default_factory=list)


@dataclass
class CombineResult:
    folder_path: str
    output_path: str
    input_files: list[str] = field(default_factory=list)
    total_pages: int = 0
    toc_pages: int = 0
    skipped_files: list[str] = field(default_factory=list)  # bad files dropped in skip mode

    @property
    def total_files(self) -> int:
        return len(self.input_files)


@dataclass
class WorkflowResult:
    excel_path: str = ""
    folder_path: str = ""
    output_path: str = ""        # the single combined file (first one, if split)
    output_paths: list[str] = field(default_factory=list)  # all outputs (split mode -> many)
    toc_excel_path: str = ""
    rtf_total: int = 0
    rtf_converted: int = 0
    rtf_skipped: int = 0
    rtf_failed: int = 0
    total_excel_rows: int = 0
    scanned_pdfs: int = 0
    matched: int = 0
    bookmarks_written: int = 0
    bookmark_failures: int = 0
    missing_pdfs: int = 0        # TOC rows with no PDF in the folder (hard error upstream)
    unmatched_pdfs: int = 0      # PDFs in the folder not listed in TOC (left out)
    conflicts: int = 0
    empty_titles: int = 0
    combined_files: int = 0
    total_pages: int = 0
    toc_pages: int = 0
    skipped_files: list[str] = field(default_factory=list)
    file_results: list[FileResult] = field(default_factory=list)
