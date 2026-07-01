"""Generate a clickable table of contents page from PDF bookmarks.

The TOC page is rendered with the following design:

- The "Table of Contents" header is drawn in black, so it visually
  reads as a heading rather than a link.
- Each TOC entry (title and page number) is drawn in hyperlink-blue and
  is clickable.
- Long titles wrap onto multiple lines instead of being truncated, so the
  full title is always visible on the TOC page.
- A "Table of Contents" bookmark is prepended to the document outline so
  that the TOC page itself can be reached from the bookmarks panel.
"""

import os
from collections.abc import Callable
from dataclasses import dataclass, field

import fitz

ProgressCallback = Callable[[str], None]

TITLE = "Table of Contents"
FONT_NAME = "helv"
TITLE_FONT_SIZE = 18
BODY_FONT_SIZE = 10
LINE_HEIGHT = 14
ENTRY_GAP = 4
MARGIN_LEFT = 54
MARGIN_RIGHT = 54
MARGIN_TOP = 54
MARGIN_BOTTOM = 54
TITLE_GAP = 30
INDENT_PER_LEVEL = 18
PAGE_NUMBER_WIDTH = 42
PAGE_NUMBER_GAP = 12
MIN_TITLE_WIDTH = 120
HYPERLINK_BLUE = (0.0, 0.0, 0.93)
TITLE_COLOR = (0.0, 0.0, 0.0)


@dataclass
class _LayoutEntry:
    level: int
    title: str
    original_page: int
    lines: list[str] = field(default_factory=list)
    x: float = 0.0
    page_number_x: float = 0.0


def add_toc_from_bookmarks(
    pdf_path: str,
    title: str = TITLE,
    max_depth: int | None = None,
    on_progress: ProgressCallback | None = None,
) -> int:
    def progress(message: str) -> None:
        if on_progress:
            on_progress(message)

    if not os.path.isfile(pdf_path):
        raise FileNotFoundError(f"PDF file not found: {pdf_path}")

    temp_path = f"{pdf_path}.toc.tmp.pdf"
    if os.path.exists(temp_path):
        os.remove(temp_path)

    doc = fitz.open(pdf_path)
    try:
        source_toc = doc.get_toc(simple=True)
        if max_depth is not None:
            source_toc = [entry for entry in source_toc if entry[0] <= max_depth]
        source_toc = [entry for entry in source_toc if entry[2] > 0]

        if not source_toc:
            progress("No bookmarks found. Skipping TOC generation.")
            return 0

        page_rect = doc[0].rect if doc.page_count else fitz.Rect(0, 0, 612, 792)
        layout_entries = _build_layout_entries(source_toc, page_rect)
        pages = _paginate(layout_entries, page_rect)
        toc_page_count = len(pages)

        progress(
            f"Creating {toc_page_count} TOC page(s) from {len(layout_entries)} bookmark(s)."
        )

        for insert_index in range(toc_page_count):
            doc.new_page(
                pno=insert_index,
                width=page_rect.width,
                height=page_rect.height,
            )

        shifted_toc: list[list] = [[1, title, 1]]
        for level, bookmark_title, page_number in source_toc:
            shifted_toc.append(
                [level, bookmark_title, page_number + toc_page_count]
            )
        doc.set_toc(shifted_toc)

        _draw_toc_pages(doc, pages, toc_page_count, title)

        doc.save(temp_path, garbage=4, deflate=True)
    except Exception:
        if os.path.exists(temp_path):
            try:
                os.remove(temp_path)
            except OSError:
                pass
        raise
    finally:
        doc.close()

    os.replace(temp_path, pdf_path)
    progress("TOC generation completed successfully.")
    return toc_page_count


def _build_layout_entries(
    source_toc: list[list],
    page_rect: fitz.Rect,
) -> list[_LayoutEntry]:
    layout_entries: list[_LayoutEntry] = []
    for level, bookmark_title, original_page in source_toc:
        x = MARGIN_LEFT + max(0, int(level) - 1) * INDENT_PER_LEVEL
        page_number_x = page_rect.width - MARGIN_RIGHT - PAGE_NUMBER_WIDTH
        title_width = max(MIN_TITLE_WIDTH, page_number_x - x - PAGE_NUMBER_GAP)
        lines = _wrap_text_into_lines(str(bookmark_title), title_width)
        layout_entries.append(
            _LayoutEntry(
                level=int(level),
                title=str(bookmark_title),
                original_page=int(original_page),
                lines=lines,
                x=x,
                page_number_x=page_number_x,
            )
        )
    return layout_entries


def _paginate(
    layout_entries: list[_LayoutEntry],
    page_rect: fitz.Rect,
) -> list[list[_LayoutEntry]]:
    usable_height = page_rect.height - MARGIN_TOP - MARGIN_BOTTOM - TITLE_GAP
    pages: list[list[_LayoutEntry]] = []
    current_page: list[_LayoutEntry] = []
    current_height = 0.0
    for entry in layout_entries:
        entry_height = len(entry.lines) * LINE_HEIGHT + ENTRY_GAP
        if current_page and current_height + entry_height > usable_height:
            pages.append(current_page)
            current_page = []
            current_height = 0.0
        current_page.append(entry)
        current_height += entry_height
    if current_page:
        pages.append(current_page)
    return pages


def _draw_toc_pages(
    doc: fitz.Document,
    pages: list[list[_LayoutEntry]],
    toc_page_count: int,
    title: str,
) -> None:
    for page_index, page_entries in enumerate(pages):
        page = doc[page_index]
        page_rect = page.rect
        y = MARGIN_TOP + TITLE_FONT_SIZE

        page.insert_text(
            (MARGIN_LEFT, y),
            title,
            fontsize=TITLE_FONT_SIZE,
            fontname=FONT_NAME,
            color=TITLE_COLOR,
        )
        y += TITLE_GAP

        for entry in page_entries:
            _draw_entry(page, page_rect, entry, y, toc_page_count)
            y += len(entry.lines) * LINE_HEIGHT + ENTRY_GAP


def _draw_entry(
    page: fitz.Page,
    page_rect: fitz.Rect,
    entry: _LayoutEntry,
    y: float,
    toc_page_count: int,
) -> None:
    final_page = entry.original_page + toc_page_count
    page_number_text = str(final_page)

    line_y = y
    for line in entry.lines:
        page.insert_text(
            (entry.x, line_y),
            line,
            fontsize=BODY_FONT_SIZE,
            fontname=FONT_NAME,
            color=HYPERLINK_BLUE,
        )
        line_y += LINE_HEIGHT

    page.insert_text(
        (entry.page_number_x, y),
        page_number_text,
        fontsize=BODY_FONT_SIZE,
        fontname=FONT_NAME,
        color=HYPERLINK_BLUE,
    )

    bottom_y = y + (len(entry.lines) - 1) * LINE_HEIGHT
    link_rect = fitz.Rect(
        entry.x,
        y - BODY_FONT_SIZE,
        page_rect.width - MARGIN_RIGHT,
        bottom_y + 4,
    )
    page.insert_link(
        {
            "kind": fitz.LINK_GOTO,
            "from": link_rect,
            "page": final_page - 1,
        }
    )


def _wrap_text_into_lines(text: str, max_width: float) -> list[str]:
    """Greedy word-wrap a string into lines that fit max_width.

    Existing newlines in ``text`` are treated as plain whitespace because the
    TOC page is laid out on its own. The original line breaks are still
    preserved in the PDF bookmark itself, just not in the rendered TOC row.
    """
    clean_text = " ".join(text.split())
    if not clean_text:
        return [""]

    words = clean_text.split(" ")
    lines: list[str] = []
    current = ""
    for word in words:
        candidate = word if not current else current + " " + word
        width = fitz.get_text_length(
            candidate, fontname=FONT_NAME, fontsize=BODY_FONT_SIZE
        )
        if width <= max_width or not current:
            current = candidate
        else:
            lines.append(current)
            current = word
    if current:
        lines.append(current)
    return lines
