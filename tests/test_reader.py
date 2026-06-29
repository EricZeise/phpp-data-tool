"""Tests for phpp_tool.reader — the orchestrator module.

Uses small in-memory openpyxl workbooks and mini field maps to test
each reading pattern without the proprietary PHPP file.
"""

from __future__ import annotations

import json
import tempfile
from pathlib import Path
from unittest.mock import patch

import pytest
from openpyxl import Workbook

from phpp_tool.reader import (
    _read_column_row_section,
    _read_items_section,
    _read_label_anchored_fields,
    _read_row_offset_section,
    _read_worksheet,
    read_phpp,
)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------


def _save_wb(wb: Workbook, tmp_path: Path, name: str = "test.xlsx") -> Path:
    """Save a workbook to a temp file and return the path."""
    p = tmp_path / name
    wb.save(str(p))
    return p


def _write_mini_map(tmp_path: Path, content: str) -> Path:
    """Write a mini field map markdown file."""
    p = tmp_path / "mini_map.md"
    p.write_text(content, encoding="utf-8")
    return p


# ---------------------------------------------------------------------------
# Fixtures
# ---------------------------------------------------------------------------


@pytest.fixture
def verification_wb(tmp_path):
    """Verification sheet with label-anchored fields + matching mini field map."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Verification"

    ws["J28"] = "Interior temperature winter [°C]:"
    ws["K28"] = 20
    ws["M28"] = "Interior temp. summer [°C]:"
    ws["N28"] = 25
    ws["E29"] = "No. of dwelling units:"
    ws["F29"] = 1

    wb_path = _save_wb(wb, tmp_path)

    map_content = """\
# PHPP Field Mapping Reference

---

## Verification

Worksheet key: `VERIFICATION`

| Field Key | Label (`locator_string`) | Locator Col | Input Col | Row Offset | Unit | Options |
|-----------|-------------------------|-------------|-----------|------------|------|---------|
| `setpoint_winter` | Interior temperature winter [°C]: | J | K | 0 | C |  |
| `setpoint_summer` | Interior temp. summer [°C]: | M | N | 0 | C |  |
| `num_of_units` | No. of dwelling units: | E | F | 0 |  |  |

---
"""
    map_path = _write_mini_map(tmp_path, map_content)
    return wb_path, map_path


@pytest.fixture
def overview_wb(tmp_path):
    """Overview sheet with items-only sections (absolute addresses + col/row dicts)."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Overview"

    ws["C11"] = "End-of-terrace Passive House "
    ws["C27"] = 1
    ws["E27"] = 0
    ws["C28"] = 2.95
    ws["C105"] = 450.0  # area_envelope
    ws["E105"] = 120.5  # area_tfa

    wb_path = _save_wb(wb, tmp_path)

    map_content = """\
# PHPP Field Mapping Reference

---

## Overview

Worksheet key: `OVERVIEW`

### basic_data

- `address_project_name`: `C11`
- `address_number_dwellings_res`: `C27`
- `address_number_dwellings_nonres`: `E27`
- `address_number_occupants_res`: `C28`

### building_envelope

- `address_area_envelope`: col `C`, row `105` (M2)
- `address_area_tfa`: col `E`, row `105` (M2)

---
"""
    map_path = _write_mini_map(tmp_path, map_content)
    return wb_path, map_path


@pytest.fixture
def dhw_wb(tmp_path):
    """DHW sheet with row-offset and column+row sections."""
    wb = Workbook()
    ws = wb.active
    ws.title = "DHW+Distribution"

    # Recirc piping
    ws["D143"] = "DHW distribution"
    ws["E146"] = "DHW circulation pipes or, for heat interface units, forward and return flows"
    ws["J148"] = 13.5   # total_length (offset 2)
    ws["J149"] = 20     # diameter (offset 3)
    ws["J150"] = 40     # insul_thickness (offset 4)

    # Tanks
    ws["D185"] = "Storage heat losses"
    ws["J189"] = "Storage type 1"
    ws["J191"] = "1-DHW and heating"
    ws["M191"] = "0-No storage tank"
    ws["P191"] = "0-No storage tank"
    ws["J196"] = 1.2    # standby_losses (offset 5)
    ws["M196"] = 0      # standby_losses tank_2
    ws["P196"] = 0      # standby_losses buffer

    wb_path = _save_wb(wb, tmp_path)

    map_content = """\
# PHPP Field Mapping Reference

---

## DHW+Distribution

Worksheet key: `DHW`

### recirc_piping

- Header locator: col `D`, string `"DHW distribution"`
- Entry locator: col `E`, string `"DHW circulation pipes or, for heat interface units, forward and return flows"`
- `input_col_start`: `J`

| Field | Row Offset | Unit |
|-------|-----------|------|
| `total_length` | 2 | M |
| `diameter` | 3 | MM |
| `insul_thickness` | 4 | MM |

### tanks

- Header locator: col `D`, string `"Storage heat losses"`
- Entry locator: col `J`, string `"Storage type 1"`
- `entry_row_start`: `191`

| Field | Column |
|-------|--------|
| `tank_1` | J |
| `tank_2` | M |
| `tank_buffer` | P |

| Field | Row | Unit |
|-------|-----|------|
| `tank_type` | 0 | |
| `standby_losses` | 5 | W/K |

---
"""
    map_path = _write_mini_map(tmp_path, map_content)
    return wb_path, map_path


@pytest.fixture
def windows_wb(tmp_path):
    """Windows sheet with a repeating block."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Windows"

    ws["L5"] = "Windows and entrance doors"
    ws["L10"] = "Quan-"
    ws["L11"] = 2
    ws["N11"] = "Living room south"
    ws["R11"] = 1.5
    ws["L12"] = 1
    ws["N12"] = "Kitchen east"
    ws["R12"] = 1.2
    ws["L13"] = "Unhide additional rows"

    wb_path = _save_wb(wb, tmp_path)

    map_content = """\
# PHPP Field Mapping Reference

---

## Windows

Worksheet key: `WINDOWS`

### window_rows

- Header locator: col `L`, string `"Windows and entrance doors"`
- Entry locator: col `L`, string `"Quan-"`

| Field | Column | Unit |
|-------|--------|------|
| `quantity` | L |  |
| `description` | N |  |
| `width` | R | M |

---
"""
    map_path = _write_mini_map(tmp_path, map_content)
    return wb_path, map_path


@pytest.fixture
def named_range_wb(tmp_path):
    """Workbook with named ranges + matching field map."""
    wb = Workbook()
    ws = wb.active
    ws.title = "SolarDHW"
    ws["N22"] = 5.5
    ws["N34"] = 0.62

    from openpyxl.workbook.defined_name import DefinedName

    dn = DefinedName("SolarWW_Kollektorflaeche", attr_text="SolarDHW!$N$22")
    wb.defined_names.add(dn)

    wb_path = _save_wb(wb, tmp_path)

    map_content = """\
# PHPP Field Mapping Reference

---

## SolarDHW

Worksheet key: `SOLAR_DHW`

### ranges

- `footprint`: `SolarWW_Kollektorflaeche`
- `annual_dhw_contribution`: `N34`

---
"""
    map_path = _write_mini_map(tmp_path, map_content)
    return wb_path, map_path


# ---------------------------------------------------------------------------
# Integration tests via read_phpp
# ---------------------------------------------------------------------------


class TestReadPhppVerification:
    def test_reads_label_anchored_fields(self, verification_wb):
        wb_path, map_path = verification_wb
        data = read_phpp(wb_path, map_path)

        assert "VERIFICATION" in data
        v = data["VERIFICATION"]
        assert v["setpoint_winter"] == 20
        assert v["setpoint_summer"] == 25
        assert v["num_of_units"] == 1


class TestReadPhppOverview:
    def test_reads_absolute_address_items(self, overview_wb):
        wb_path, map_path = overview_wb
        data = read_phpp(wb_path, map_path)

        assert "OVERVIEW" in data
        bd = data["OVERVIEW"]["basic_data"]
        assert bd["address_project_name"] == "End-of-terrace Passive House "
        assert bd["address_number_dwellings_res"] == 1
        assert bd["address_number_occupants_res"] == 2.95

    def test_reads_col_row_dict_items(self, overview_wb):
        wb_path, map_path = overview_wb
        data = read_phpp(wb_path, map_path)

        be = data["OVERVIEW"]["building_envelope"]
        assert be["address_area_envelope"] == 450.0
        assert be["address_area_tfa"] == 120.5


class TestReadPhppDHW:
    def test_reads_row_offset_section(self, dhw_wb):
        wb_path, map_path = dhw_wb
        data = read_phpp(wb_path, map_path)

        recirc = data["DHW"]["recirc_piping"]
        assert recirc["total_length"] == 13.5
        assert recirc["diameter"] == 20
        assert recirc["insul_thickness"] == 40

    def test_reads_column_row_section(self, dhw_wb):
        wb_path, map_path = dhw_wb
        data = read_phpp(wb_path, map_path)

        tanks = data["DHW"]["tanks"]
        assert tanks["tank_1"]["tank_type"] == "1-DHW and heating"
        assert tanks["tank_2"]["tank_type"] == "0-No storage tank"
        assert tanks["tank_1"]["standby_losses"] == 1.2
        assert tanks["tank_2"]["standby_losses"] == 0


class TestReadPhppWindows:
    def test_reads_repeating_block(self, windows_wb):
        wb_path, map_path = windows_wb
        data = read_phpp(wb_path, map_path)

        rows = data["WINDOWS"]["window_rows"]
        assert len(rows) == 2
        assert rows[0]["quantity"] == 2
        assert rows[0]["description"] == "Living room south"
        assert rows[0]["width"] == 1.5
        assert rows[1]["quantity"] == 1
        assert rows[1]["description"] == "Kitchen east"


class TestReadPhppNamedRanges:
    def test_reads_named_range_items(self, named_range_wb):
        wb_path, map_path = named_range_wb
        data = read_phpp(wb_path, map_path)

        ranges = data["SOLAR_DHW"]["ranges"]
        assert ranges["footprint"] == 5.5
        assert ranges["annual_dhw_contribution"] == 0.62


class TestReadPhppMissingSheet:
    def test_skips_missing_sheet(self, tmp_path):
        wb = Workbook()
        ws = wb.active
        ws.title = "Verification"
        ws["J28"] = "Interior temperature winter [°C]:"
        ws["K28"] = 20
        wb_path = _save_wb(wb, tmp_path)

        map_content = """\
# PHPP Field Mapping Reference

---

## Verification

Worksheet key: `VERIFICATION`

| Field Key | Label (`locator_string`) | Locator Col | Input Col | Row Offset | Unit | Options |
|-----------|-------------------------|-------------|-----------|------------|------|---------|
| `setpoint_winter` | Interior temperature winter [°C]: | J | K | 0 | C |  |

---

## easyPH

Worksheet key: `EASY_PH`

---
"""
        map_path = _write_mini_map(tmp_path, map_content)
        data = read_phpp(wb_path, map_path)

        assert "VERIFICATION" in data
        assert "EASY_PH" not in data


class TestReadPhppEmptyCells:
    def test_empty_cells_are_none(self, tmp_path):
        wb = Workbook()
        ws = wb.active
        ws.title = "Climate"
        ws["D13"] = "3: Cool-temperate"
        ws["D18"] = None
        wb_path = _save_wb(wb, tmp_path)

        map_content = """\
# PHPP Field Mapping Reference

---

## Climate

Worksheet key: `CLIMATE`

### defined_ranges

- `climate_zone`: `D13`
- `site_altitude`: `D18`

---
"""
        map_path = _write_mini_map(tmp_path, map_content)
        data = read_phpp(wb_path, map_path)

        dr = data["CLIMATE"]["defined_ranges"]
        assert dr["climate_zone"] == "3: Cool-temperate"
        assert dr["site_altitude"] is None


# ---------------------------------------------------------------------------
# Unit tests for internal functions
# ---------------------------------------------------------------------------


class TestReadLabelAnchoredFields:
    def test_resolves_fields(self):
        wb = Workbook()
        ws = wb.active
        ws["A5"] = "My Label"
        ws["B5"] = 42

        fields = {
            "test_field": {
                "locator_string": "My Label",
                "locator_col": "A",
                "input_col": "B",
                "row_offset": 0,
            }
        }
        result = _read_label_anchored_fields(ws, fields)
        assert result["test_field"] == 42


class TestReadItemsSection:
    def test_resolves_mixed_items(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "Test"
        ws["C11"] = "hello"

        from openpyxl.workbook.defined_name import DefinedName

        ws["A1"] = "range_val"
        dn = DefinedName("My_Range", attr_text="Test!$A$1")
        wb.defined_names.add(dn)

        items = {
            "addr": "C11",
            "named": "My_Range",
            "conf": "some_config_value",
        }
        result = _read_items_section(ws, wb, items)
        assert result["addr"] == "hello"
        assert result["named"] == "range_val"
        assert result["conf"] == "some_config_value"

    def test_resolves_col_row_dicts(self):
        wb = Workbook()
        ws = wb.active
        ws["C105"] = 450.0

        items = {
            "area": {"col": "C", "row": 105, "unit": "M2"},
        }
        result = _read_items_section(ws, wb, items)
        assert result["area"] == 450.0


class TestReadRowOffsetSection:
    def test_reads_offsets_from_anchor(self):
        wb = Workbook()
        ws = wb.active
        ws["E10"] = "Entry marker"
        ws["J12"] = 13.5  # offset 2
        ws["J13"] = 20    # offset 3

        sec_spec = {
            "header_locator": {"col": "D", "string": "Header"},
            "entry_locator": {"col": "E", "string": "Entry marker"},
            "items": {"input_col_start": "J"},
            "row_fields": {
                "length": {"row_offset": 2, "unit": "M"},
                "diameter": {"row_offset": 3, "unit": "MM"},
            },
        }
        result = _read_row_offset_section(ws, sec_spec)
        assert result["length"] == 13.5
        assert result["diameter"] == 20


class TestReadColumnRowSection:
    def test_reads_tank_pattern(self):
        wb = Workbook()
        ws = wb.active
        ws["J191"] = "1-DHW and heating"
        ws["M191"] = "0-No storage tank"
        ws["J196"] = 1.2
        ws["M196"] = 0

        sec_spec = {
            "column_fields": {
                "tank_1": {"column": "J"},
                "tank_2": {"column": "M"},
            },
            "row_fields": {
                "tank_type": {"row": 0},
                "standby_losses": {"row": 5, "unit": "W/K"},
            },
        }
        result = _read_column_row_section(ws, sec_spec, entry_row_start=191)
        assert result["tank_1"]["tank_type"] == "1-DHW and heating"
        assert result["tank_2"]["tank_type"] == "0-No storage tank"
        assert result["tank_1"]["standby_losses"] == 1.2
