"""Buyer-related utilities."""
import re


def extract_buyer_number(buyer_str):
    """Extract numeric part from buyer string for sorting."""
    m = re.match(r"(\d+)", str(buyer_str))
    return int(m.group(1)) if m else 0


def is_retail_buyer(buyer_val) -> bool:
    """Return True only for Retail buyers whose Buyer Code starts with '1'.

    Excludes:
    - Blank / None values
    - '2...' (SSDC — separate channel, non-Retail)
    - 'Z...' / 'z...' (non-sales products)
    - Any other non-'1' prefix
    - '117 - Marketing' / Marketing / SSDC / Dummy / DotCom
    """
    if buyer_val is None:
        return False
    s = str(buyer_val).strip()
    if not s or not s.startswith("1"):
        return False
    low = s.lower()
    if any(tok in low for tok in ("marketing", "ssdc", "dummy", "dotcom")):
        return False
    return True


def get_col_idx(raw_headers):
    """Build column name to index mapping for O(1) lookups."""
    return {name: i for i, name in enumerate(raw_headers)}


def normalize_row(row, width):
    """Pad a worksheet row to ``width`` values.

    openpyxl's read-only mode yields short tuples when a row has fewer cells
    than the sheet's widest row (trailing empty cells are not included), so
    indexing by header position can raise IndexError. Padding with None keeps
    positional access safe.
    """
    if row is None:
        return (None,) * width
    row = tuple(row)
    if len(row) >= width:
        return row
    return row + (None,) * (width - len(row))
