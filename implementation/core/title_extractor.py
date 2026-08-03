"""Extract TFL titles from Word-rendered RTF documents.

Strategy:
- Only scan the headers of each section (we never look at the main body).
- Inside each header, only keep paragraphs whose alignment is "centered".
  Boilerplate such as company name, "Protocol: ...", and "Page X of Y"
  is left/right/tab aligned in TFL templates, so this filter cleanly
  removes it without needing keyword blacklists.
- Inside each centered group, find the first paragraph that starts with
  "Table " / "Figure " / "Listing " and concatenate ALL following centered
  paragraphs (subtitles) as continuation lines, stopping only at the next
  numbered TFL heading. There is no fixed cap on the number of subtitle lines.
"""

import re
from typing import Any

TITLE_PREFIXES = ("Table ", "Figure ", "Listing ")
WD_ALIGN_CENTER = 1
HEADER_TYPES = (1, 2, 3)


def extract_final_title_from_doc(doc: Any) -> str:
    """Extract the first Table/Figure/Listing title from an opened Word document.

    Returns the concatenated, normalized title, or an empty string when no
    centered Table/Figure/Listing line is found in any header.
    """
    try:
        sections = doc.Sections
    except Exception:
        return ""

    for section in sections:
        for header_type in HEADER_TYPES:
            try:
                header = section.Headers(header_type)
            except Exception:
                continue
            try:
                if not header.Exists:
                    continue
            except Exception:
                continue

            try:
                header_range = header.Range
            except Exception:
                continue

            centered = _collect_centered_paragraphs(header_range)
            title = _find_title_in_group(centered)
            if title:
                return title

    return ""


def _collect_centered_paragraphs(range_obj: Any) -> list[str]:
    """Return cleaned, deduplicated centered paragraph texts from a Range."""
    results: list[str] = []
    seen: set[str] = set()

    try:
        paragraphs = range_obj.Paragraphs
        count = int(paragraphs.Count)
    except Exception:
        return results

    for index in range(1, count + 1):
        try:
            para = paragraphs(index)
        except Exception:
            continue

        try:
            alignment = int(para.Format.Alignment)
        except Exception:
            continue
        if alignment != WD_ALIGN_CENTER:
            continue

        try:
            raw_text = para.Range.Text
        except Exception:
            continue

        text = _clean_word_text(raw_text)
        if not text:
            continue
        if text in seen:
            continue
        seen.add(text)
        results.append(text)

    return results


def _find_title_in_group(centered_paragraphs: list[str]) -> str:
    for index, text in enumerate(centered_paragraphs):
        if not _starts_with_title_prefix(text):
            continue

        title_parts = [text]
        # Keep ALL following centered subtitle lines (no fixed cap), stopping
        # only at a real NEW numbered heading ("Listing 16.2.8.7"). A descriptive
        # line that merely starts with the prefix - e.g. "Listing of Death" - is
        # part of THIS title and must be kept, not mistaken for a second title.
        for next_text in centered_paragraphs[index + 1 :]:
            if _is_numbered_tfl_heading(next_text):
                break
            title_parts.append(next_text)

        # Preserve the line breaks that the Word header used so that PDF
        # bookmarks and the TOC Excel mirror the original title layout.
        return "\n".join(title_parts)

    return ""


def _clean_word_text(text: str) -> str:
    cleaned = text.replace("\r", " ").replace("\x07", " ").replace("\t", " ")
    return _normalize_spaces(cleaned)


def _normalize_spaces(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


def _starts_with_title_prefix(text: str) -> bool:
    return text.startswith(TITLE_PREFIXES)


# A real Table/Figure/Listing heading is the prefix followed by a NUMBER
# (e.g. "Listing 16.2.8.7", "Table 14.1", "Figure 2"). Text comes in already
# whitespace-normalized (_clean_word_text), so a single "\s+" is enough. This
# deliberately does NOT match descriptive lines like "Listing of Death" (prefix
# followed by a word), so those stay part of the current title.
_NUMBERED_TFL_RE = re.compile(r"^(?:Table|Figure|Listing)\s+\d")


def _is_numbered_tfl_heading(text: str) -> bool:
    return bool(_NUMBERED_TFL_RE.match(text))
