"""Resolve parsed locator specs against openpyxl worksheets.

Six addressing strategies:
  1. Label-anchored relative
  2. Header + entry block (repeating rows)
  3. Named ranges (German Excel defined names)
  4. Absolute address
  5. Column + row-offset within a block
  6. Fixed result rows/cols

Improvement over phpp_tool.locators: resolve_block() filters out header
rows (column labels, abbreviation rows, unit rows) that precede actual
data in PHPP repeating blocks.
"""

from __future__ import annotations

import logging
import re
import unicodedata
from typing import Any

from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

logger = logging.getLogger(__name__)

_CELL_REF_RE = re.compile(r"^[A-Z]{1,3}\d+$")
_NAMED_RANGE_RE = re.compile(r"^[A-Z][A-Za-z0-9]*(_[A-Za-z0-9]+)+$")


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _norm(value: Any) -> str:
    """Normalize a label for comparison: NFKC, NBSP→space, strip, casefold."""
    if value is None:
        return ""
    s = str(value)
    s = unicodedata.normalize("NFKC", s)
    s = s.replace("\xa0", " ")
    s = " ".join(s.split())
    return s.strip().casefold()


def _find_row_in_col(
    ws: Worksheet, col: str, needle: str, *, contains: bool = True
) -> int | None:
    """Return the first row number where ``col``'s cell text matches *needle*.

    If *contains* is True, matches when the normalized cell text contains the
    normalized needle.  Otherwise requires exact match.
    """
    needle_n = _norm(needle)
    if not needle_n:
        return None
    col_idx = _col_to_idx(col)
    for row in range(1, ws.max_row + 1):
        cell_val = ws.cell(row=row, column=col_idx).value
        cell_n = _norm(cell_val)
        if not cell_n:
            continue
        if contains:
            if needle_n in cell_n:
                return row
        else:
            if cell_n == needle_n:
                return row
    return None


def _cell_value(ws: Worksheet, col: str, row: int) -> Any:
    """Read a single cell by column letter(s) and row number."""
    return ws.cell(row=row, column=_col_to_idx(col)).value


def _col_to_idx(col: str) -> int:
    """Convert a column letter string (A, B, ..., Z, AA, ...) to a 1-based index."""
    result = 0
    for ch in col.upper():
        result = result * 26 + (ord(ch) - ord("A") + 1)
    return result


def _named_range_value(wb: Workbook, name: str) -> Any | None:
    """Resolve a workbook-level defined name to its value(s).

    Returns a single value for a single-cell range, a list for multi-cell,
    or None if the name doesn't exist.
    """
    defn = wb.defined_names.get(name)
    if defn is None:
        logger.warning("Named range %r not found in workbook", name)
        return None

    destinations = list(defn.destinations)
    if not destinations:
        return None

    values: list[Any] = []
    for sheet_title, coord in destinations:
        if sheet_title not in wb.sheetnames:
            logger.warning(
                "Named range %r references missing sheet %r", name, sheet_title
            )
            continue
        ws = wb[sheet_title]
        cell_or_range = ws[coord]
        if hasattr(cell_or_range, "value"):
            values.append(cell_or_range.value)
        elif hasattr(cell_or_range, "__iter__"):
            for row_tuple in cell_or_range:
                if hasattr(row_tuple, "__iter__"):
                    for c in row_tuple:
                        values.append(c.value)
                else:
                    values.append(row_tuple.value)

    if len(values) == 1:
        return values[0]
    return values if values else None


def _is_cell_ref(s: str) -> bool:
    return bool(_CELL_REF_RE.match(s))


def _is_named_range(s: str) -> bool:
    return bool(_NAMED_RANGE_RE.match(s))


def _parse_cell_ref(ref: str) -> tuple[str, int]:
    """Split 'AB123' into ('AB', 123)."""
    m = re.match(r"^([A-Z]+)(\d+)$", ref)
    if not m:
        raise ValueError(f"Invalid cell reference: {ref!r}")
    return m.group(1), int(m.group(2))


def _is_header_row(row_data: dict[str, Any]) -> bool:
    """Return True if a block row looks like a header rather than data.

    Header rows (column labels, abbreviation rows, unit rows) have all
    non-None values as strings.  Real data rows have at least one numeric
    value — a quantity, area, measurement, or selection index.
    """
    values = [v for k, v in row_data.items() if k != "_row" and v is not None]
    if not values:
        return False
    return all(isinstance(v, str) for v in values)


# ---------------------------------------------------------------------------
# Strategy 1: Label-anchored relative
# ---------------------------------------------------------------------------

def resolve_label_anchored(
    ws: Worksheet,
    locator_col: str,
    locator_string: str,
    input_col: str,
    row_offset: int = 0,
) -> Any:
    """Find *locator_string* in *locator_col*, return value at *input_col* + *row_offset*."""
    row = _find_row_in_col(ws, locator_col, locator_string)
    if row is None:
        logger.warning(
            "Label %r not found in column %s of sheet %r",
            locator_string, locator_col, ws.title,
        )
        return None
    return _cell_value(ws, input_col, row + row_offset)


# ---------------------------------------------------------------------------
# Strategy 2: Header + entry block (repeating rows)
# ---------------------------------------------------------------------------

_DEFAULT_END_MARKER = "Unhide additional rows"


def resolve_block(
    ws: Worksheet,
    header_locator: dict,
    entry_locator: dict,
    column_fields: dict[str, dict],
    *,
    end_marker: str = _DEFAULT_END_MARKER,
    entry_row_start: int | None = None,
) -> list[dict[str, Any]]:
    """Iterate a repeating block, returning one dict per data row.

    Filters out header rows — rows where every non-None value is a string
    (column labels, abbreviation rows, unit rows).

    Stops when *end_marker* is found in the entry locator column, or when
    the worksheet runs out of rows.
    """
    entry_col = entry_locator.get("col", header_locator.get("col", "A"))

    if entry_row_start is not None:
        start_row = entry_row_start
    else:
        entry_string = entry_locator.get("string", "")
        if not entry_string:
            return []
        hdr_row = _find_row_in_col(
            ws, header_locator["col"], header_locator["string"]
        )
        if hdr_row is None:
            logger.warning(
                "Block header %r not found in column %s",
                header_locator["string"], header_locator["col"],
            )
            return []
        start_row_found = _find_row_in_col(ws, entry_col, entry_string)
        if start_row_found is None:
            return []
        # The entry locator row is the block's column header — data starts
        # on the next row.
        start_row = max(start_row_found + 1, hdr_row)

    end_marker_n = _norm(end_marker)
    results: list[dict[str, Any]] = []

    for row in range(start_row, ws.max_row + 1):
        marker_val = _norm(_cell_value(ws, entry_col, row))
        if end_marker_n and end_marker_n in marker_val:
            break

        row_data: dict[str, Any] = {"_row": row}
        all_none = True
        for field_name, field_spec in column_fields.items():
            col = field_spec if isinstance(field_spec, str) else field_spec.get("column", "A")
            val = _cell_value(ws, col, row)
            row_data[field_name] = val
            if val is not None:
                all_none = False

        if all_none:
            continue

        if _is_header_row(row_data):
            logger.debug("Skipping header row %d in sheet %r", row, ws.title)
            continue

        results.append(row_data)

    return results


# ---------------------------------------------------------------------------
# Strategy 3: Named range
# ---------------------------------------------------------------------------

def resolve_named_range(wb: Workbook, name: str) -> Any:
    """Resolve a German Excel defined name to its value(s)."""
    return _named_range_value(wb, name)


# ---------------------------------------------------------------------------
# Strategy 4: Absolute address
# ---------------------------------------------------------------------------

def resolve_absolute(ws: Worksheet, address: str) -> Any:
    """Return the value at a fixed cell reference like 'C11'."""
    col, row = _parse_cell_ref(address)
    return _cell_value(ws, col, row)


# ---------------------------------------------------------------------------
# Strategy 5: Column + row-offset within a block
# ---------------------------------------------------------------------------

def resolve_row_offset(
    ws: Worksheet,
    anchor_row: int,
    col: str,
    row_offset: int = 0,
) -> Any:
    """Return value at *col*, *anchor_row* + *row_offset*."""
    return _cell_value(ws, col, anchor_row + row_offset)


# ---------------------------------------------------------------------------
# Strategy 6: Fixed result rows/cols
# ---------------------------------------------------------------------------

def resolve_fixed(ws: Worksheet, *, row: int, col: str) -> Any:
    """Read a fixed result location (typically formula outputs)."""
    return _cell_value(ws, col, row)


# ---------------------------------------------------------------------------
# Item classifier
# ---------------------------------------------------------------------------

def classify_item(key: str, value: Any) -> str:
    """Classify an item from section['items'] as 'address', 'named_range', or 'config'.

    Heuristics:
    - Cell reference: matches ^[A-Z]{1,3}\\d+$ (e.g. D13, X32, AN176)
    - Named range: contains _ and starts with uppercase (e.g. Klima_Region)
    - Config: everything else
    """
    if isinstance(value, str):
        if _is_cell_ref(value):
            return "address"
        if _is_named_range(value):
            return "named_range"
    return "config"


# ---------------------------------------------------------------------------
# High-level dispatcher
# ---------------------------------------------------------------------------

def resolve_field(
    field_spec: dict,
    ws: Worksheet,
    wb: Workbook,
) -> Any:
    """Route a parsed field spec to the appropriate resolver.

    Examines which keys are present in *field_spec* to determine the strategy.
    """
    if "locator_string" in field_spec and field_spec["locator_string"]:
        return resolve_label_anchored(
            ws,
            locator_col=field_spec["locator_col"],
            locator_string=field_spec["locator_string"],
            input_col=field_spec["input_col"],
            row_offset=field_spec.get("row_offset", 0),
        )

    if "header_locator" in field_spec and "column_fields" in field_spec:
        return resolve_block(
            ws,
            header_locator=field_spec["header_locator"],
            entry_locator=field_spec.get("entry_locator", {}),
            column_fields=field_spec["column_fields"],
            entry_row_start=field_spec.get("entry_row_start"),
        )

    return None


def resolve_item(
    key: str,
    value: Any,
    ws: Worksheet,
    wb: Workbook,
) -> Any:
    """Resolve a single item from section['items'] based on its classification."""
    kind = classify_item(key, value)

    if kind == "address":
        return resolve_absolute(ws, value)
    if kind == "named_range":
        return resolve_named_range(wb, value)
    return value
