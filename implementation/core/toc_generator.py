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
# Whitespace kept between the (wrapped) title column and the page-number column.
# Deliberately generous: long titles wrap well before they can reach the page
# number, so the title text never crowds or overlaps the number on the right.
PAGE_NUMBER_GAP = 48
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
    """Insert clickable Table-of-Contents page(s) at the front of ``pdf_path``.

    The TOC is built from the PDF's existing bookmarks (outline). We measure and
    paginate the entries first, insert that many blank pages at the front, redraw
    the outline and page numbers to account for the shift, then draw the entries.
    The file is rewritten in place (atomically). Returns the number of TOC pages
    added (0 when the PDF has no usable bookmarks).
    """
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
        # Read the current outline as (level, title, page) rows. Keep only rows
        # within max_depth (if given) and those pointing at a real page (>0).
        source_toc = doc.get_toc(simple=True)
        if max_depth is not None:
            source_toc = [entry for entry in source_toc if entry[0] <= max_depth]
        source_toc = [entry for entry in source_toc if entry[2] > 0]

        if not source_toc:
            progress("No bookmarks found. Skipping TOC generation.")
            return 0

        # Lay the entries out and split them across as many TOC pages as needed,
        # using the first page's size (falling back to US Letter) as the canvas.
        page_rect = doc[0].rect if doc.page_count else fitz.Rect(0, 0, 612, 792)
        layout_entries = _build_layout_entries(source_toc, page_rect)
        pages = _paginate(layout_entries, page_rect)
        toc_page_count = len(pages)

        progress(
            f"Creating {toc_page_count} TOC page(s) from {len(layout_entries)} bookmark(s)."
        )

        # Insert the blank TOC pages at the very front of the document.
        for insert_index in range(toc_page_count):
            doc.new_page(
                pno=insert_index,
                width=page_rect.width,
                height=page_rect.height,
            )

        # Inserting pages at the front pushes every original page back by
        # `toc_page_count`, so the outline must be rebuilt with each bookmark's
        # target page shifted by that amount. We also prepend a "Table of
        # Contents" bookmark ([1, title, 1]) so the TOC page itself is reachable
        # from the bookmarks panel. (The printed page numbers are shifted the
        # same way in _draw_entry.)
        shifted_toc: list[list] = [[1, title, 1]]
        for level, bookmark_title, page_number in source_toc:
            shifted_toc.append(
                [level, bookmark_title, page_number + toc_page_count]
            )
        doc.set_toc(shifted_toc)

        _draw_toc_pages(doc, pages, toc_page_count, title)

        # garbage=4 drops unused objects, deflate=True compresses streams.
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

    # Atomic swap: only replace the real file once the new one is fully written.
    os.replace(temp_path, pdf_path)
    progress("TOC generation completed successfully.")
    return toc_page_count


def _build_layout_entries(
    source_toc: list[list],
    page_rect: fitz.Rect,
) -> list[_LayoutEntry]:
    """Turn raw (level, title, page) rows into positioned, word-wrapped entries.

    For each entry we compute: the left x (indented by outline level), the fixed
    x of the right-hand page-number column, and the title's available width in
    between (never below MIN_TITLE_WIDTH). The title is then wrapped to that
    width so long titles span multiple lines instead of being clipped.
    """
    layout_entries: list[_LayoutEntry] = []
    for level, bookmark_title, original_page in source_toc:
        # Deeper outline levels are indented further from the left margin.
        x = MARGIN_LEFT + max(0, int(level) - 1) * INDENT_PER_LEVEL
        # Page numbers sit in a fixed-width column pinned to the right margin;
        # the title gets whatever horizontal space is left before it.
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
    """Greedily pack entries into pages by height.

    We add entries to the current page until the next one would overflow the
    usable height (page height minus margins and the heading gap), then start a
    fresh page. An entry's height depends on how many wrapped lines it has.
    """
    usable_height = page_rect.height - MARGIN_TOP - MARGIN_BOTTOM - TITLE_GAP
    pages: list[list[_LayoutEntry]] = []
    current_page: list[_LayoutEntry] = []
    current_height = 0.0
    for entry in layout_entries:
        entry_height = len(entry.lines) * LINE_HEIGHT + ENTRY_GAP
        # Overflow -> flush the current page and begin a new one. The leading
        # `current_page` check keeps a single oversized entry from looping.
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
    """Render the paginated entries onto the blank TOC pages already inserted.

    Each page gets the "Table of Contents" heading in black, then its entries
    drawn top-down; `y` accumulates down the page as entries are placed.
    """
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
    """Draw one TOC row: wrapped title, right-aligned page number, click link."""
    # Same front-insertion shift as the outline: the number we PRINT must point
    # at the page's new position (original page + number of inserted TOC pages).
    final_page = entry.original_page + toc_page_count
    page_number_text = str(final_page)

    # Title lines, drawn top-down in hyperlink blue so they read as links.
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

    # Page number, aligned in the right-hand column on the entry's first line.
    page.insert_text(
        (entry.page_number_x, y),
        page_number_text,
        fontsize=BODY_FONT_SIZE,
        fontname=FONT_NAME,
        color=HYPERLINK_BLUE,
    )

    # One clickable rectangle covering the whole entry (all wrapped lines). The
    # top is nudged up by one font size to cover the baseline-drawn first line,
    # and the bottom gets a small +4 pad. `page` is 0-based, hence final_page-1.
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
