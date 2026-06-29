"""Read a filled PHPP workbook into a nested dict using the field map.

Orchestrates map_parser (locator specs) and locators (cell resolution)
to extract all designer-entered input data from a PHPP .xlsx file.
"""

from __future__ import annotations

import logging
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from phpp_tool.locators import (
    _find_row_in_col,
    classify_item,
    resolve_absolute,
    resolve_block,
    resolve_fixed,
    resolve_label_anchored,
    resolve_named_range,
    resolve_row_offset,
)
from phpp_tool.map_parser import parse_field_map

logger = logging.getLogger(__name__)


def read_phpp(
    workbook_path: str | Path,
    field_map_path: str | Path = "phpp-field-mapping.md",
) -> dict[str, Any]:
    """Read a filled PHPP workbook and return a nested dict of all mapped values.

    The returned dict is keyed by worksheet key (e.g. ``"VERIFICATION"``).
    Each value is a dict of resolved field values organized by section.
    """
    wb = load_workbook(str(workbook_path), data_only=True)
    field_map = parse_field_map(field_map_path)

    sheet_lookup = {name: name for name in wb.sheetnames}

    result: dict[str, Any] = {}

    for ws_key, ws_spec in field_map.items():
        sheet_name = ws_spec["sheet_name"]

        if sheet_name not in sheet_lookup:
            logger.info("Sheet %r not found in workbook, skipping %s", sheet_name, ws_key)
            continue

        ws = wb[sheet_name]
        ws_result = _read_worksheet(ws, wb, ws_spec)
        if ws_result:
            result[ws_key] = ws_result

    wb.close()
    return result


def _read_worksheet(
    ws: Worksheet, wb: Workbook, ws_spec: dict[str, Any]
) -> dict[str, Any]:
    """Extract all mapped values from a single worksheet."""
    ws_result: dict[str, Any] = {}

    if ws_spec.get("fields"):
        resolved = _read_label_anchored_fields(ws, ws_spec["fields"])
        if resolved:
            ws_result.update(resolved)

    if ws_spec.get("config"):
        config_resolved = _read_config(ws, wb, ws_spec["config"])
        if config_resolved:
            ws_result["_config"] = config_resolved

    for sec_name, sec_spec in ws_spec.get("sections", {}).items():
        sec_result = _read_section(ws, wb, sec_spec, ws_spec.get("config", {}))
        if sec_result:
            ws_result[sec_name] = sec_result

    return ws_result


# ---------------------------------------------------------------------------
# Top-level fields (Strategy 1: label-anchored)
# ---------------------------------------------------------------------------

def _read_label_anchored_fields(
    ws: Worksheet, fields: dict[str, dict]
) -> dict[str, Any]:
    result: dict[str, Any] = {}
    for field_name, spec in fields.items():
        if not spec.get("locator_string"):
            continue
        val = resolve_label_anchored(
            ws,
            locator_col=spec["locator_col"],
            locator_string=spec["locator_string"],
            input_col=spec["input_col"],
            row_offset=spec.get("row_offset", 0),
        )
        result[field_name] = val
    return result


# ---------------------------------------------------------------------------
# Config values (may contain addresses or fixed row/col constants)
# ---------------------------------------------------------------------------

def _read_config(
    ws: Worksheet, wb: Workbook, config: dict[str, Any]
) -> dict[str, Any]:
    result: dict[str, Any] = {}
    for key, value in config.items():
        kind = classify_item(key, value)
        if kind == "address":
            result[key] = resolve_absolute(ws, value)
        elif kind == "named_range":
            result[key] = resolve_named_range(wb, value)
        else:
            result[key] = value
    return result


# ---------------------------------------------------------------------------
# Section dispatch
# ---------------------------------------------------------------------------

def _read_section(
    ws: Worksheet,
    wb: Workbook,
    sec_spec: dict[str, Any],
    ws_config: dict[str, Any],
) -> dict[str, Any] | list[dict[str, Any]] | None:
    """Read a single section, dispatching based on what keys are present."""

    has_header = "header_locator" in sec_spec
    has_entry = "entry_locator" in sec_spec
    has_col_fields = "column_fields" in sec_spec
    has_row_fields = "row_fields" in sec_spec
    has_items = "items" in sec_spec
    has_fields = "fields" in sec_spec
    has_appliance = "appliance_rows" in sec_spec

    items = sec_spec.get("items", {})
    entry_row_start = items.get("entry_row_start") or items.get("entry_start_row")

    # --- Pattern: block with row_fields (DHW recirc/branch piping) ---
    # Entry locator anchors the block, row_fields are offsets from that anchor.
    if has_header and has_entry and has_row_fields and not has_col_fields:
        return _read_row_offset_section(ws, sec_spec)

    # --- Pattern: block with column_fields AND row_fields (DHW tanks) ---
    # Each column is a separate entity, row_fields give per-entity data.
    if has_col_fields and has_row_fields:
        return _read_column_row_section(ws, sec_spec, entry_row_start)

    # --- Pattern: repeating block (windows, shading, areas, components) ---
    if has_header and has_entry and has_col_fields:
        return _read_block_section(ws, sec_spec, entry_row_start)

    # --- Pattern: column_fields without locators (climate active_dataset, components glazings) ---
    if has_col_fields and not has_header:
        return _read_static_column_section(ws, sec_spec, entry_row_start)

    # --- Pattern: appliance rows (Electricity) ---
    if has_appliance:
        return _read_appliance_section(ws, sec_spec)

    # --- Pattern: items only (Overview, CoolingUnits, PER, SolarDHW) ---
    if has_items:
        return _read_items_section(ws, wb, items)

    # --- Pattern: section-level label-anchored fields ---
    if has_fields:
        return _read_label_anchored_fields(ws, sec_spec["fields"])

    # --- Pattern: header only (Variants results/input headers, Data version) ---
    if has_header and not has_entry and not has_col_fields:
        return _read_header_only(ws, sec_spec)

    # --- Pattern: header + entry but no fields (window_rows_end, shading_rows_end) ---
    if has_header and has_entry and not has_col_fields and not has_row_fields:
        return None

    return None


# ---------------------------------------------------------------------------
# Block patterns
# ---------------------------------------------------------------------------

def _read_block_section(
    ws: Worksheet,
    sec_spec: dict[str, Any],
    entry_row_start: int | None,
) -> list[dict[str, Any]]:
    """Strategy 2: repeating block with header/entry locators + column fields."""
    return resolve_block(
        ws,
        header_locator=sec_spec["header_locator"],
        entry_locator=sec_spec.get("entry_locator", {}),
        column_fields=sec_spec["column_fields"],
        entry_row_start=entry_row_start,
    )


def _read_row_offset_section(
    ws: Worksheet, sec_spec: dict[str, Any]
) -> dict[str, Any]:
    """Row-offset section (DHW recirc/branch piping).

    Find the anchor row via the entry locator, then read each row_field
    at anchor + offset.
    """
    entry_loc = sec_spec["entry_locator"]
    anchor_row = _find_row_in_col(ws, entry_loc["col"], entry_loc["string"])
    if anchor_row is None:
        logger.warning("Entry locator %r not found", entry_loc["string"])
        return {}

    input_col = sec_spec.get("items", {}).get("input_col_start", "J")
    result: dict[str, Any] = {}

    for field_name, field_spec in sec_spec["row_fields"].items():
        offset = field_spec.get("row_offset", field_spec.get("row", 0))
        val = resolve_row_offset(ws, anchor_row, input_col, offset)
        result[field_name] = val

    return result


def _read_column_row_section(
    ws: Worksheet,
    sec_spec: dict[str, Any],
    entry_row_start: int | None,
) -> dict[str, Any]:
    """Column + row section (DHW tanks).

    Each column_field is a separate entity. Row_fields give per-entity
    data at row offsets from the entry_row_start.
    """
    if entry_row_start is None:
        entry_loc = sec_spec.get("entry_locator", {})
        if entry_loc:
            anchor = _find_row_in_col(
                ws, entry_loc["col"], entry_loc["string"]
            )
            entry_row_start = anchor
        if entry_row_start is None:
            return {}

    result: dict[str, Any] = {}

    for col_name, col_spec in sec_spec["column_fields"].items():
        col_letter = col_spec if isinstance(col_spec, str) else col_spec.get("column", "A")
        entity: dict[str, Any] = {}
        for field_name, field_spec in sec_spec["row_fields"].items():
            offset = field_spec.get("row_offset", field_spec.get("row", 0))
            entity[field_name] = resolve_row_offset(ws, entry_row_start, col_letter, offset)
        result[col_name] = entity

    return result


def _read_static_column_section(
    ws: Worksheet,
    sec_spec: dict[str, Any],
    entry_row_start: int | None,
) -> dict[str, Any] | list[dict[str, Any]]:
    """Column fields without block locators (climate active_dataset, components glazings).

    If entry_start_row is given, iterate rows from there. Otherwise return
    the column mapping as config.
    """
    items = sec_spec.get("items", {})
    start_row = entry_row_start or items.get("entry_start_row")

    if start_row is not None:
        rows: list[dict[str, Any]] = []
        for row in range(start_row, ws.max_row + 1):
            row_data: dict[str, Any] = {"_row": row}
            all_none = True
            for field_name, field_spec in sec_spec["column_fields"].items():
                col = field_spec if isinstance(field_spec, str) else field_spec.get("column", "A")
                val = resolve_row_offset(ws, row, col, 0)
                row_data[field_name] = val
                if val is not None:
                    all_none = False
            if all_none:
                break
            rows.append(row_data)
        return rows

    return {"_columns": sec_spec["column_fields"]}


# ---------------------------------------------------------------------------
# Items-only sections
# ---------------------------------------------------------------------------

def _read_items_section(
    ws: Worksheet, wb: Workbook, items: dict[str, Any]
) -> dict[str, Any]:
    """Resolve items: addresses → cell values, named ranges → values, rest → passthrough."""
    result: dict[str, Any] = {}
    for key, value in items.items():
        if isinstance(value, dict):
            if "col" in value and "row" in value:
                result[key] = resolve_fixed(ws, row=value["row"], col=value["col"])
            else:
                result[key] = value
        else:
            kind = classify_item(key, value)
            if kind == "address":
                result[key] = resolve_absolute(ws, value)
            elif kind == "named_range":
                result[key] = resolve_named_range(wb, value)
            else:
                result[key] = value
    return result


# ---------------------------------------------------------------------------
# Appliance rows (Electricity)
# ---------------------------------------------------------------------------

def _read_appliance_section(
    ws: Worksheet, sec_spec: dict[str, Any]
) -> dict[str, Any]:
    """Read appliance rows from the Electricity sheet.

    Each appliance has a data_row and optional selection_row. The input_columns
    section (stored at the worksheet level) defines which columns to read.
    """
    result: dict[str, Any] = {}
    for app_name, app_spec in sec_spec["appliance_rows"].items():
        data_row = app_spec.get("data_row")
        if data_row is None:
            continue
        entry: dict[str, Any] = {"data_row": data_row}
        if "selection_row" in app_spec:
            entry["selection_row"] = app_spec["selection_row"]
        if "options" in app_spec:
            entry["options"] = app_spec["options"]
        result[app_name] = entry
    return result


# ---------------------------------------------------------------------------
# Header-only sections
# ---------------------------------------------------------------------------

def _read_header_only(
    ws: Worksheet, sec_spec: dict[str, Any]
) -> dict[str, Any] | None:
    """Sections with only a header locator (Variants, Data version)."""
    header = sec_spec["header_locator"]
    row = _find_row_in_col(ws, header["col"], header["string"])
    if row is None:
        return None
    return {"_header_row": row}
