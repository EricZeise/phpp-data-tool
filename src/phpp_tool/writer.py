"""Write a building record back into a PHPP workbook — surgical ZIP/XML approach.

Instead of openpyxl's load→modify→save cycle (which corrupts charts, data
validation extensions, drawings, and printer settings), this module:

  1. Opens the template **read-only** with openpyxl to resolve locator
     addresses (label searches, named ranges, etc.).
  2. Collects all target writes as (col_letter, row, value) tuples.
  3. Closes openpyxl **without saving**.
  4. Copies the template .xlsx byte-for-byte.
  5. Opens the copy as a ZIP and edits **only** the sheet XML files that
     contain cells we need to update — everything else (charts, drawings,
     data validations, printer settings, VBA, custom XML) passes through
     untouched.
"""

from __future__ import annotations

import logging
import re
import shutil
import zipfile
from io import BytesIO
from pathlib import Path
from typing import Any

from lxml import etree
from openpyxl import load_workbook
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from phpp_tool.locators import (
    _col_to_idx,
    _find_row_in_col,
    _parse_cell_ref,
    classify_item,
)
from phpp_tool.map_parser import parse_field_map

logger = logging.getLogger(__name__)

CellWrite = tuple[str, int, Any]  # (col_letter, row_num, value)
SheetWrites = dict[str, list[CellWrite]]  # sheet_name → list of writes

SHEET_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


# ======================================================================
# Public entry point
# ======================================================================

def write_phpp(
    record: dict[str, Any],
    template_path: str | Path,
    output_path: str | Path,
    field_map_path: str | Path = "phpp-field-mapping.md",
) -> None:
    """Write a building record into a PHPP workbook template.

    Phase 1 — resolve addresses with openpyxl (read-only, never saved).
    Phase 2 — apply cell values via surgical XML edits on a ZIP copy.
    """
    template_path = Path(template_path)
    output_path = Path(output_path)

    # --- Phase 1: resolve all target cell addresses ---
    wb = load_workbook(str(template_path), data_only=True)
    field_map = parse_field_map(field_map_path)

    writes: SheetWrites = {}

    for ws_key, ws_data in record.items():
        if ws_data is None:
            continue
        ws_spec = field_map.get(ws_key)
        if ws_spec is None:
            logger.info("No field map entry for %r, skipping", ws_key)
            continue
        sheet_name = ws_spec["sheet_name"]
        if sheet_name not in wb.sheetnames:
            logger.info("Sheet %r not in template, skipping %s", sheet_name, ws_key)
            continue

        ws = wb[sheet_name]
        _collect_worksheet_writes(ws, wb, ws_spec, ws_data, sheet_name, writes)

    wb.close()

    # --- Phase 2: surgical ZIP/XML writes ---
    _apply_surgical(template_path, output_path, writes)


# ======================================================================
# Phase 1 — Collect target writes (openpyxl read-only)
# ======================================================================

def _collect(
    writes: SheetWrites, sheet_name: str, col: str, row: int, value: Any
) -> None:
    """Append a single cell write to the collection (skip None and non-scalar values)."""
    if value is None:
        return
    if isinstance(value, (dict, list)):
        logger.debug("Skipping non-scalar value at %s!%s%d: %r", sheet_name, col, row, type(value).__name__)
        return
    writes.setdefault(sheet_name, []).append((col, row, value))


def _collect_worksheet_writes(
    ws: Worksheet,
    wb: Workbook,
    ws_spec: dict[str, Any],
    ws_data: dict[str, Any],
    sheet_name: str,
    writes: SheetWrites,
) -> None:
    if ws_spec.get("fields"):
        _collect_label_anchored(ws, ws_spec["fields"], ws_data, sheet_name, writes)

    for sec_name, sec_spec in ws_spec.get("sections", {}).items():
        sec_data = ws_data.get(sec_name)
        if sec_data is None:
            continue
        _collect_section(ws, wb, sec_spec, sec_data, sheet_name, writes)


# --- Strategy 1: label-anchored fields ---

def _collect_label_anchored(
    ws: Worksheet,
    fields: dict[str, dict],
    data: dict[str, Any],
    sheet_name: str,
    writes: SheetWrites,
) -> None:
    for field_name, spec in fields.items():
        value = data.get(field_name)
        if value is None or not spec.get("locator_string"):
            continue
        row = _find_row_in_col(ws, spec["locator_col"], spec["locator_string"])
        if row is None:
            logger.warning(
                "Label %r not found in column %s for write",
                spec["locator_string"], spec["locator_col"],
            )
            continue
        _collect(writes, sheet_name, spec["input_col"], row + spec.get("row_offset", 0), value)


# --- Section dispatch ---

def _collect_section(
    ws: Worksheet,
    wb: Workbook,
    sec_spec: dict[str, Any],
    sec_data: Any,
    sheet_name: str,
    writes: SheetWrites,
) -> None:
    has_header = "header_locator" in sec_spec
    has_entry = "entry_locator" in sec_spec
    has_col_fields = "column_fields" in sec_spec
    has_row_fields = "row_fields" in sec_spec
    has_items = "items" in sec_spec
    has_fields = "fields" in sec_spec

    items = sec_spec.get("items", {})
    entry_row_start = items.get("entry_row_start") or items.get("entry_start_row")

    if has_header and has_entry and has_row_fields and not has_col_fields:
        _collect_row_offset(ws, sec_spec, sec_data, sheet_name, writes)
    elif has_col_fields and has_row_fields:
        _collect_column_row(ws, sec_spec, sec_data, entry_row_start, sheet_name, writes)
    elif has_header and has_entry and has_col_fields:
        _collect_block(ws, sec_spec, sec_data, entry_row_start, sheet_name, writes)
    elif has_col_fields and not has_header:
        _collect_static_column(ws, sec_spec, sec_data, entry_row_start, sheet_name, writes)
    elif has_items:
        _collect_items(ws, wb, items, sec_data, sheet_name, writes)
    elif has_fields:
        _collect_label_anchored(ws, sec_spec["fields"], sec_data, sheet_name, writes)


# --- Strategy 2: repeating block ---

def _collect_block(
    ws: Worksheet,
    sec_spec: dict[str, Any],
    rows_data: list[dict[str, Any]],
    entry_row_start: int | None,
    sheet_name: str,
    writes: SheetWrites,
) -> None:
    if not isinstance(rows_data, list):
        return

    if entry_row_start is None:
        entry_locator = sec_spec.get("entry_locator", {})
        entry_string = entry_locator.get("string", "")
        if entry_string:
            entry_col = entry_locator.get(
                "col", sec_spec.get("header_locator", {}).get("col", "A")
            )
            found = _find_row_in_col(ws, entry_col, entry_string)
            if found is not None:
                entry_row_start = found + 1

    if entry_row_start is None:
        logger.warning("Cannot determine block start row for write")
        return

    column_fields = sec_spec["column_fields"]
    for i, row_data in enumerate(rows_data):
        target_row = row_data.get("_row", entry_row_start + i)
        for field_name, field_spec in column_fields.items():
            col = field_spec if isinstance(field_spec, str) else field_spec.get("column", "A")
            _collect(writes, sheet_name, col, target_row, row_data.get(field_name))


# --- Row-offset section (DHW recirc/branch piping) ---

def _collect_row_offset(
    ws: Worksheet,
    sec_spec: dict[str, Any],
    data: dict[str, Any],
    sheet_name: str,
    writes: SheetWrites,
) -> None:
    if not isinstance(data, dict):
        return
    entry_loc = sec_spec["entry_locator"]
    anchor_row = _find_row_in_col(ws, entry_loc["col"], entry_loc["string"])
    if anchor_row is None:
        logger.warning("Entry locator %r not found for write", entry_loc["string"])
        return
    input_col = sec_spec.get("items", {}).get("input_col_start", "J")
    for field_name, field_spec in sec_spec["row_fields"].items():
        value = data.get(field_name)
        if value is None:
            continue
        offset = field_spec.get("row_offset", field_spec.get("row", 0))
        _collect(writes, sheet_name, input_col, anchor_row + offset, value)


# --- Column + row section (DHW tanks) ---

def _collect_column_row(
    ws: Worksheet,
    sec_spec: dict[str, Any],
    data: dict[str, Any],
    entry_row_start: int | None,
    sheet_name: str,
    writes: SheetWrites,
) -> None:
    if not isinstance(data, dict):
        return
    if entry_row_start is None:
        entry_loc = sec_spec.get("entry_locator", {})
        if entry_loc:
            anchor = _find_row_in_col(ws, entry_loc["col"], entry_loc["string"])
            entry_row_start = anchor
        if entry_row_start is None:
            return

    for col_name, col_spec in sec_spec["column_fields"].items():
        entity_data = data.get(col_name)
        if not isinstance(entity_data, dict):
            continue
        col_letter = col_spec if isinstance(col_spec, str) else col_spec.get("column", "A")
        for field_name, field_spec in sec_spec["row_fields"].items():
            value = entity_data.get(field_name)
            if value is None:
                continue
            offset = field_spec.get("row_offset", field_spec.get("row", 0))
            _collect(writes, sheet_name, col_letter, entry_row_start + offset, value)


# --- Static column section ---

def _collect_static_column(
    ws: Worksheet,
    sec_spec: dict[str, Any],
    data: list[dict[str, Any]] | dict[str, Any],
    entry_row_start: int | None,
    sheet_name: str,
    writes: SheetWrites,
) -> None:
    if not isinstance(data, list):
        return
    items = sec_spec.get("items", {})
    start_row = entry_row_start or items.get("entry_start_row")
    if start_row is None:
        return
    column_fields = sec_spec["column_fields"]
    for i, row_data in enumerate(data):
        target_row = row_data.get("_row", start_row + i)
        for field_name, field_spec in column_fields.items():
            col = field_spec if isinstance(field_spec, str) else field_spec.get("column", "A")
            _collect(writes, sheet_name, col, target_row, row_data.get(field_name))


# --- Items section (Overview, SolarDHW, CoolingUnits, PER) ---

def _collect_items(
    ws: Worksheet,
    wb: Workbook,
    items_spec: dict[str, Any],
    data: dict[str, Any],
    sheet_name: str,
    writes: SheetWrites,
) -> None:
    if not isinstance(data, dict):
        return
    for key, spec_value in items_spec.items():
        value = data.get(key)
        if value is None:
            continue

        if isinstance(spec_value, dict):
            if "col" in spec_value and "row" in spec_value:
                _collect(writes, sheet_name, spec_value["col"], spec_value["row"], value)
            continue

        kind = classify_item(key, spec_value)
        if kind == "address":
            col, row = _parse_cell_ref(spec_value)
            _collect(writes, sheet_name, col, row, value)
        elif kind == "named_range":
            _collect_named_range(wb, spec_value, value, writes)


def _collect_named_range(
    wb: Workbook, name: str, value: Any, writes: SheetWrites
) -> None:
    if value is None:
        return
    defn = wb.defined_names.get(name)
    if defn is None:
        logger.warning("Named range %r not found for write", name)
        return
    destinations = list(defn.destinations)
    if not destinations:
        return
    target_sheet, coord = destinations[0]
    if target_sheet not in wb.sheetnames:
        logger.warning("Named range %r targets missing sheet %r", name, target_sheet)
        return
    clean_coord = coord.replace("$", "")
    if ":" in clean_coord:
        clean_coord = clean_coord.split(":")[0]
    try:
        col, row = _parse_cell_ref(clean_coord)
    except ValueError:
        logger.warning("Cannot parse named range %r coord %r", name, coord)
        return
    _collect(writes, target_sheet, col, row, value)


# ======================================================================
# Phase 2 — Surgical XML edits on the ZIP copy
# ======================================================================

def _apply_surgical(
    template_path: Path, output_path: Path, writes: SheetWrites
) -> None:
    """Copy template and apply cell-level XML edits to specific sheets."""
    if not writes:
        shutil.copy2(template_path, output_path)
        return

    sheet_to_zip_path = _build_sheet_map(template_path)

    modified_zip_paths: dict[str, bytes] = {}
    with zipfile.ZipFile(template_path, "r") as zf_in:
        for target_sheet, cell_writes in writes.items():
            zip_path = sheet_to_zip_path.get(target_sheet)
            if zip_path is None:
                logger.warning("No ZIP path found for sheet %r", target_sheet)
                continue
            original_xml = zf_in.read(zip_path)
            modified_xml = _patch_sheet_xml(original_xml, cell_writes)
            modified_zip_paths[zip_path] = modified_xml

    _rebuild_zip(template_path, output_path, modified_zip_paths)

    total = sum(len(v) for v in writes.values())
    logger.info(
        "Wrote %d cell values across %d sheets (surgical XML)",
        total, len(writes),
    )


def _build_sheet_map(xlsx_path: Path) -> dict[str, str]:
    """Build a mapping from sheet display name → ZIP entry path.

    Reads workbook.xml for sheet names/rIds, then workbook.xml.rels
    for rId → file target.
    """
    with zipfile.ZipFile(xlsx_path, "r") as zf:
        wb_xml = zf.read("xl/workbook.xml")
        wb_root = etree.fromstring(wb_xml)

        rels_xml = zf.read("xl/_rels/workbook.xml.rels")
        rels_root = etree.fromstring(rels_xml)

    rid_to_target: dict[str, str] = {}
    for rel in rels_root:
        rid_to_target[rel.get("Id", "")] = rel.get("Target", "")

    sheet_map: dict[str, str] = {}
    for sheet_el in wb_root.iter(f"{{{SHEET_NS}}}sheet"):
        name = sheet_el.get("name", "")
        rid = sheet_el.get(f"{{{REL_NS}}}id", "")
        target = rid_to_target.get(rid, "")
        if target:
            if not target.startswith("/"):
                target = "xl/" + target
            else:
                target = target.lstrip("/")
            sheet_map[name] = target

    return sheet_map


def _col_letter_to_number(col: str) -> int:
    """Convert column letter(s) to 1-based number. 'A'→1, 'Z'→26, 'AA'→27."""
    result = 0
    for ch in col.upper():
        result = result * 26 + (ord(ch) - ord("A") + 1)
    return result


def _number_to_col_letter(n: int) -> str:
    """Convert 1-based column number to letter(s). 1→'A', 27→'AA'."""
    result = []
    while n > 0:
        n, remainder = divmod(n - 1, 26)
        result.append(chr(65 + remainder))
    return "".join(reversed(result))


def _cell_ref(col: str, row: int) -> str:
    """Build a cell reference string like 'C11'."""
    return f"{col.upper()}{row}"


def _parse_ref(ref: str) -> tuple[int, int]:
    """Parse 'AB123' → (col_number, row_number)."""
    m = re.match(r"^([A-Z]+)(\d+)$", ref)
    if not m:
        return (0, 0)
    return _col_letter_to_number(m.group(1)), int(m.group(2))


def _patch_sheet_xml(
    original_xml: bytes, cell_writes: list[CellWrite]
) -> bytes:
    """Modify cells in a sheet XML, preserving byte-fidelity outside <sheetData>.

    Strategy: parse the full document with lxml to modify cells, but only
    re-serialize the <sheetData> section.  The original bytes outside that
    section stay untouched, which preserves namespace attribute order on
    <worksheet>, \\r\\n in header/footer text, and all other formatting.
    Inside <sheetData>, \\r\\n in cached formula values is restored after
    serialization (lxml normalizes \\r\\n → \\n per the XML spec, but Excel
    expects its original \\r\\n back).
    """
    original_text = original_xml.decode("UTF-8")

    sd_open_pos = original_text.find("<sheetData")
    if sd_open_pos == -1:
        return original_xml

    sd_close_tag = "</sheetData>"
    sd_close_pos = original_text.find(sd_close_tag)
    if sd_close_pos == -1:
        return original_xml
    sd_end_pos = sd_close_pos + len(sd_close_tag)

    original_sd_text = original_text[sd_open_pos:sd_end_pos]
    has_crlf = "\r\n" in original_sd_text

    root = etree.fromstring(original_xml)
    ns = f"{{{SHEET_NS}}}"

    sheet_data = root.find(f"{ns}sheetData")
    if sheet_data is None:
        return original_xml

    row_elements: dict[int, etree._Element] = {}
    for row_el in sheet_data.findall(f"{ns}row"):
        r = row_el.get("r")
        if r and r.isdigit():
            row_elements[int(r)] = row_el

    for col_letter, row_num, value in cell_writes:
        ref = _cell_ref(col_letter, row_num)

        row_el = row_elements.get(row_num)
        if row_el is None:
            row_el = etree.SubElement(sheet_data, f"{ns}row")
            row_el.set("r", str(row_num))
            row_elements[row_num] = row_el

        cell_el = None
        for c in row_el.findall(f"{ns}c"):
            if c.get("r") == ref:
                cell_el = c
                break

        if cell_el is None:
            cell_el = etree.SubElement(row_el, f"{ns}c")
            cell_el.set("r", ref)

        f_el = cell_el.find(f"{ns}f")
        if f_el is not None:
            logger.debug("Skipping %s: cell has formula, not overwriting", ref)
            continue

        _set_cell_value(cell_el, value, ns)

    _sort_rows_and_cells(sheet_data, ns)

    new_sd = etree.tostring(sheet_data, encoding="unicode")
    if has_crlf:
        new_sd = new_sd.replace("\n", "\r\n")

    return (original_text[:sd_open_pos] + new_sd + original_text[sd_end_pos:]).encode("UTF-8")


def _set_cell_value(cell_el: etree._Element, value: Any, ns: str) -> None:
    """Set a cell element's value, choosing the correct XML type encoding.

    - Numbers (int/float): <v>value</v>, no type attribute
    - Booleans: <v>1/0</v>, t="b"
    - Strings: <is><t>value</t></is>, t="inlineStr"
    """
    for child in list(cell_el):
        local = etree.QName(child.tag).localname
        if local in ("v", "is"):
            cell_el.remove(child)

    f_el = cell_el.find(f"{ns}f")

    if isinstance(value, bool):
        cell_el.set("t", "b")
        if f_el is not None:
            cell_el.remove(f_el)
        v_el = etree.SubElement(cell_el, f"{ns}v")
        v_el.text = "1" if value else "0"

    elif isinstance(value, (int, float)):
        if "t" in cell_el.attrib:
            del cell_el.attrib["t"]
        if f_el is not None:
            cell_el.remove(f_el)
        v_el = etree.SubElement(cell_el, f"{ns}v")
        v_el.text = repr(value) if isinstance(value, float) else str(value)

    elif isinstance(value, str):
        cell_el.set("t", "inlineStr")
        if f_el is not None:
            cell_el.remove(f_el)
        is_el = etree.SubElement(cell_el, f"{ns}is")
        t_el = etree.SubElement(is_el, f"{ns}t")
        t_el.text = value

    else:
        if "t" in cell_el.attrib:
            del cell_el.attrib["t"]
        if f_el is not None:
            cell_el.remove(f_el)
        v_el = etree.SubElement(cell_el, f"{ns}v")
        v_el.text = str(value)


def _sort_rows_and_cells(sheet_data: etree._Element, ns: str) -> None:
    """Sort <row> elements by row number and <c> elements within each row.

    Excel requires rows and cells in ascending order.
    """
    rows = sheet_data.findall(f"{ns}row")
    for row_el in rows:
        sheet_data.remove(row_el)

    rows.sort(key=lambda r: int(r.get("r", "0")))

    for row_el in rows:
        cells = row_el.findall(f"{ns}c")
        for c in cells:
            row_el.remove(c)
        cells.sort(key=lambda c: _parse_ref(c.get("r", "A0")))
        for c in cells:
            row_el.append(c)
        sheet_data.append(row_el)


def _rebuild_zip(
    source_path: Path,
    output_path: Path,
    modified: dict[str, bytes],
) -> None:
    """Rebuild the ZIP, replacing only the entries in *modified*.

    Unmodified entries are copied as-is (decompressed/recompressed with
    the same method) to preserve fidelity.
    """
    buf = BytesIO()
    with zipfile.ZipFile(source_path, "r") as zf_in:
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf_out:
            for item in zf_in.infolist():
                if item.filename in modified:
                    zf_out.writestr(item, modified[item.filename])
                else:
                    zf_out.writestr(item, zf_in.read(item.filename))

    output_path.write_bytes(buf.getvalue())
