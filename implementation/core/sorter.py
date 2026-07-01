"""Group and sort ConversionResult items for the combine order dialog."""

from core.rtf_scanner import natural_sort_key
from utils.models import ConversionResult

CATEGORY_TABLE = "Table"
CATEGORY_FIGURE = "Figure"
CATEGORY_LISTING = "Listing"
CATEGORY_OTHER = "Other"

DEFAULT_CATEGORY_ORDER: tuple[str, ...] = (
    CATEGORY_TABLE,
    CATEGORY_FIGURE,
    CATEGORY_LISTING,
    CATEGORY_OTHER,
)


def detect_category(title: str) -> str:
    """Infer the TFL category from a FINAL_TITLE string.

    Returns one of ``CATEGORY_TABLE`` / ``CATEGORY_FIGURE`` / ``CATEGORY_LISTING``
    / ``CATEGORY_OTHER``. The match is case-insensitive and tolerant of a
    trailing ``s`` (``Tables``, ``Figures``, ``Listings``).
    """
    if not title:
        return CATEGORY_OTHER
    first_token = title.strip().split()[0] if title.strip() else ""
    normalized = first_token.lower().rstrip("s")
    if normalized == "table":
        return CATEGORY_TABLE
    if normalized == "figure":
        return CATEGORY_FIGURE
    if normalized == "listing":
        return CATEGORY_LISTING
    return CATEGORY_OTHER


def group_results_by_category(
    results: list[ConversionResult],
) -> dict[str, list[ConversionResult]]:
    """Group ConversionResult items by category.

    Each group is sorted by natural-sort of the underlying RTF basename so
    that ``t-14-1-1-1`` comes before ``t-14-1-1-10``.
    """
    grouped: dict[str, list[ConversionResult]] = {
        category: [] for category in DEFAULT_CATEGORY_ORDER
    }
    for result in results:
        category = detect_category(result.title)
        grouped.setdefault(category, []).append(result)

    for items in grouped.values():
        items.sort(key=lambda r: natural_sort_key(r.rtf_path))

    return grouped


def flatten_grouped_results(
    grouped: dict[str, list[ConversionResult]],
    category_order: list[str],
) -> list[ConversionResult]:
    """Flatten the grouped dict using ``category_order`` as the outer order.

    Any category that is present in ``grouped`` but missing from
    ``category_order`` is appended at the end in dictionary order.
    """
    ordered: list[ConversionResult] = []
    seen: set[str] = set()
    for category in category_order:
        items = grouped.get(category)
        if items:
            ordered.extend(items)
        seen.add(category)
    for category, items in grouped.items():
        if category in seen:
            continue
        if items:
            ordered.extend(items)
    return ordered
