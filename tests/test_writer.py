"""Tests for phpp_tool.writer — write building records into PHPP workbooks.

Uses small openpyxl workbooks with labels/structure in place (simulating
a blank PHPP template), writes values via the writer, then reads cells
back to verify.
"""

from __future__ import annotations

from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.workbook.defined_name import DefinedName

from phpp_tool.writer import (
    _collect_block,
    _collect_column_row,
    _collect_items,
    _collect_label_anchored,
    _collect_row_offset,
    write_phpp,
)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------


def _save_wb(wb: Workbook, tmp_path: Path, name: str = "template.xlsx") -> Path:
    p = tmp_path / name
    wb.save(str(p))
    return p


def _write_mini_map(tmp_path: Path, content: str) -> Path:
    p = tmp_path / "mini_map.md"
    p.write_text(content, encoding="utf-8")
    return p


def _writes_for(writes: dict, sheet_name: str) -> list[tuple]:
    """Extract writes for a given sheet as a list of (col, row, value)."""
    return writes.get(sheet_name, [])


def _find_write(writes: dict, sheet_name: str, col: str, row: int):
    """Find the value written to a specific cell, or None."""
    for c, r, v in writes.get(sheet_name, []):
        if c.upper() == col.upper() and r == row:
            return v
    return None


# ---------------------------------------------------------------------------
# Fixtures: blank templates with labels but no input data
# ---------------------------------------------------------------------------


@pytest.fixture
def verification_template(tmp_path):
    """Template with Verification sheet labels but empty input cells."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Verification"
    ws["J28"] = "Interior temperature winter [°C]:"
    ws["M28"] = "Interior temp. summer [°C]:"
    ws["E29"] = "No. of dwelling units:"

    tmpl_path = _save_wb(wb, tmp_path)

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
    return tmpl_path, map_path


@pytest.fixture
def overview_template(tmp_path):
    """Template with Overview sheet structure for items-only sections."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Overview"

    tmpl_path = _save_wb(wb, tmp_path)

    map_content = """\
# PHPP Field Mapping Reference

---

## Overview

Worksheet key: `OVERVIEW`

### basic_data

- `address_project_name`: `C11`
- `address_number_dwellings_res`: `C27`
- `address_number_occupants_res`: `C28`

### building_envelope

- `address_area_envelope`: col `C`, row `105` (M2)
- `address_area_tfa`: col `E`, row `105` (M2)

---
"""
    map_path = _write_mini_map(tmp_path, map_content)
    return tmpl_path, map_path


@pytest.fixture
def dhw_template(tmp_path):
    """Template with DHW labels for row-offset and column+row sections."""
    wb = Workbook()
    ws = wb.active
    ws.title = "DHW+Distribution"

    ws["D143"] = "DHW distribution"
    ws["E146"] = "DHW circulation pipes or, for heat interface units, forward and return flows"
    ws["D185"] = "Storage heat losses"
    ws["J189"] = "Storage type 1"

    tmpl_path = _save_wb(wb, tmp_path)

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

| Field | Row | Unit |
|-------|-----|------|
| `tank_type` | 0 | |
| `standby_losses` | 5 | W/K |

---
"""
    map_path = _write_mini_map(tmp_path, map_content)
    return tmpl_path, map_path


@pytest.fixture
def windows_template(tmp_path):
    """Template with Windows block structure."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Windows"

    ws["L5"] = "Windows and entrance doors"
    ws["L10"] = "Quan-"
    ws["L20"] = "Unhide additional rows"

    tmpl_path = _save_wb(wb, tmp_path)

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
    return tmpl_path, map_path


@pytest.fixture
def named_range_template(tmp_path):
    """Template with named ranges."""
    wb = Workbook()
    ws = wb.active
    ws.title = "SolarDHW"

    dn = DefinedName("SolarWW_Kollektorflaeche", attr_text="SolarDHW!$N$22")
    wb.defined_names.add(dn)

    tmpl_path = _save_wb(wb, tmp_path)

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
    return tmpl_path, map_path


# ---------------------------------------------------------------------------
# Integration tests via write_phpp
# ---------------------------------------------------------------------------


class TestWritePhppVerification:
    def test_writes_label_anchored_fields(self, verification_template, tmp_path):
        tmpl_path, map_path = verification_template
        output_path = tmp_path / "output.xlsx"

        record = {
            "VERIFICATION": {
                "setpoint_winter": 20,
                "setpoint_summer": 25,
                "num_of_units": 1,
            }
        }
        write_phpp(record, tmpl_path, output_path, map_path)

        wb = load_workbook(str(output_path))
        ws = wb["Verification"]
        assert ws["K28"].value == 20
        assert ws["N28"].value == 25
        assert ws["F29"].value == 1
        wb.close()

    def test_skips_none_values(self, verification_template, tmp_path):
        tmpl_path, map_path = verification_template
        output_path = tmp_path / "output.xlsx"

        record = {
            "VERIFICATION": {
                "setpoint_winter": 20,
                "setpoint_summer": None,
            }
        }
        write_phpp(record, tmpl_path, output_path, map_path)

        wb = load_workbook(str(output_path))
        ws = wb["Verification"]
        assert ws["K28"].value == 20
        assert ws["N28"].value is None
        wb.close()


class TestWritePhppOverview:
    def test_writes_absolute_addresses(self, overview_template, tmp_path):
        tmpl_path, map_path = overview_template
        output_path = tmp_path / "output.xlsx"

        record = {
            "OVERVIEW": {
                "basic_data": {
                    "address_project_name": "My Test House",
                    "address_number_dwellings_res": 2,
                    "address_number_occupants_res": 4.5,
                },
            }
        }
        write_phpp(record, tmpl_path, output_path, map_path)

        wb = load_workbook(str(output_path))
        ws = wb["Overview"]
        assert ws["C11"].value == "My Test House"
        assert ws["C27"].value == 2
        assert ws["C28"].value == 4.5
        wb.close()

    def test_writes_col_row_dicts(self, overview_template, tmp_path):
        tmpl_path, map_path = overview_template
        output_path = tmp_path / "output.xlsx"

        record = {
            "OVERVIEW": {
                "building_envelope": {
                    "address_area_envelope": 450.0,
                    "address_area_tfa": 120.5,
                },
            }
        }
        write_phpp(record, tmpl_path, output_path, map_path)

        wb = load_workbook(str(output_path))
        ws = wb["Overview"]
        assert ws["C105"].value == 450.0
        assert ws["E105"].value == 120.5
        wb.close()


class TestWritePhppDHW:
    def test_writes_row_offset_section(self, dhw_template, tmp_path):
        tmpl_path, map_path = dhw_template
        output_path = tmp_path / "output.xlsx"

        record = {
            "DHW": {
                "recirc_piping": {
                    "total_length": 13.5,
                    "diameter": 20,
                    "insul_thickness": 40,
                },
            }
        }
        write_phpp(record, tmpl_path, output_path, map_path)

        wb = load_workbook(str(output_path))
        ws = wb["DHW+Distribution"]
        assert ws["J148"].value == 13.5  # anchor 146 + offset 2
        assert ws["J149"].value == 20    # anchor 146 + offset 3
        assert ws["J150"].value == 40    # anchor 146 + offset 4
        wb.close()

    def test_writes_column_row_section(self, dhw_template, tmp_path):
        tmpl_path, map_path = dhw_template
        output_path = tmp_path / "output.xlsx"

        record = {
            "DHW": {
                "tanks": {
                    "tank_1": {
                        "tank_type": "1-DHW and heating",
                        "standby_losses": 1.2,
                    },
                    "tank_2": {
                        "tank_type": "0-No storage tank",
                        "standby_losses": 0,
                    },
                },
            }
        }
        write_phpp(record, tmpl_path, output_path, map_path)

        wb = load_workbook(str(output_path))
        ws = wb["DHW+Distribution"]
        assert ws["J191"].value == "1-DHW and heating"
        assert ws["M191"].value == "0-No storage tank"
        assert ws["J196"].value == 1.2   # entry 191 + offset 5
        assert ws["M196"].value == 0
        wb.close()


class TestWritePhppWindows:
    def test_writes_block_rows_with_row_metadata(self, windows_template, tmp_path):
        tmpl_path, map_path = windows_template
        output_path = tmp_path / "output.xlsx"

        record = {
            "WINDOWS": {
                "window_rows": [
                    {"_row": 11, "quantity": 2, "description": "Living room south", "width": 1.5},
                    {"_row": 12, "quantity": 1, "description": "Kitchen east", "width": 1.2},
                ],
            }
        }
        write_phpp(record, tmpl_path, output_path, map_path)

        wb = load_workbook(str(output_path))
        ws = wb["Windows"]
        assert ws["L11"].value == 2
        assert ws["N11"].value == "Living room south"
        assert ws["R11"].value == 1.5
        assert ws["L12"].value == 1
        assert ws["N12"].value == "Kitchen east"
        assert ws["R12"].value == 1.2
        wb.close()

    def test_writes_block_rows_sequential(self, windows_template, tmp_path):
        tmpl_path, map_path = windows_template
        output_path = tmp_path / "output.xlsx"

        record = {
            "WINDOWS": {
                "window_rows": [
                    {"quantity": 3, "description": "West window", "width": 0.9},
                ],
            }
        }
        write_phpp(record, tmpl_path, output_path, map_path)

        wb = load_workbook(str(output_path))
        ws = wb["Windows"]
        # entry locator "Quan-" at row 10, data starts at row 11
        assert ws["L11"].value == 3
        assert ws["N11"].value == "West window"
        assert ws["R11"].value == 0.9
        wb.close()


class TestWritePhppNamedRanges:
    def test_writes_named_range_and_address(self, named_range_template, tmp_path):
        tmpl_path, map_path = named_range_template
        output_path = tmp_path / "output.xlsx"

        record = {
            "SOLAR_DHW": {
                "ranges": {
                    "footprint": 5.5,
                    "annual_dhw_contribution": 0.62,
                },
            }
        }
        write_phpp(record, tmpl_path, output_path, map_path)

        wb = load_workbook(str(output_path))
        ws = wb["SolarDHW"]
        assert ws["N22"].value == 5.5     # via named range
        assert ws["N34"].value == 0.62    # via absolute address
        wb.close()


class TestWritePhppMissingSheet:
    def test_skips_missing_sheet(self, tmp_path):
        wb = Workbook()
        ws = wb.active
        ws.title = "Verification"
        ws["J28"] = "Interior temperature winter [°C]:"
        tmpl_path = _save_wb(wb, tmp_path)
        output_path = tmp_path / "output.xlsx"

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

        record = {
            "VERIFICATION": {"setpoint_winter": 20},
            "EASY_PH": {"some_field": "value"},
        }
        write_phpp(record, tmpl_path, output_path, map_path)

        wb2 = load_workbook(str(output_path))
        assert wb2["Verification"]["K28"].value == 20
        wb2.close()


class TestWritePhppEmptyRecord:
    def test_empty_record_produces_unchanged_output(self, verification_template, tmp_path):
        tmpl_path, map_path = verification_template
        output_path = tmp_path / "output.xlsx"

        write_phpp({}, tmpl_path, output_path, map_path)

        wb = load_workbook(str(output_path))
        ws = wb["Verification"]
        assert ws["K28"].value is None
        wb.close()


# ---------------------------------------------------------------------------
# Round-trip tests: read → write → read
# ---------------------------------------------------------------------------


class TestRoundTrip:
    def test_verification_round_trip(self, tmp_path):
        """Write values into a template, then read them back with the reader."""
        from phpp_tool.reader import read_phpp

        wb = Workbook()
        ws = wb.active
        ws.title = "Verification"
        ws["J28"] = "Interior temperature winter [°C]:"
        ws["M28"] = "Interior temp. summer [°C]:"
        ws["E29"] = "No. of dwelling units:"
        tmpl_path = _save_wb(wb, tmp_path, "template.xlsx")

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

        record = {
            "VERIFICATION": {
                "setpoint_winter": 20,
                "setpoint_summer": 25,
                "num_of_units": 1,
            }
        }

        output_path = tmp_path / "populated.xlsx"
        write_phpp(record, tmpl_path, output_path, map_path)

        read_back = read_phpp(output_path, map_path)
        assert read_back["VERIFICATION"]["setpoint_winter"] == 20
        assert read_back["VERIFICATION"]["setpoint_summer"] == 25
        assert read_back["VERIFICATION"]["num_of_units"] == 1

    def test_dhw_round_trip(self, tmp_path):
        """Write DHW data, read it back."""
        from phpp_tool.reader import read_phpp

        wb = Workbook()
        ws = wb.active
        ws.title = "DHW+Distribution"
        ws["D143"] = "DHW distribution"
        ws["E146"] = "DHW circulation pipes or, for heat interface units, forward and return flows"
        ws["D185"] = "Storage heat losses"
        ws["J189"] = "Storage type 1"
        tmpl_path = _save_wb(wb, tmp_path, "template.xlsx")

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

| Field | Row | Unit |
|-------|-----|------|
| `tank_type` | 0 | |
| `standby_losses` | 5 | W/K |

---
"""
        map_path = _write_mini_map(tmp_path, map_content)

        record = {
            "DHW": {
                "recirc_piping": {
                    "total_length": 13.5,
                    "diameter": 20,
                    "insul_thickness": 40,
                },
                "tanks": {
                    "tank_1": {"tank_type": "1-DHW and heating", "standby_losses": 1.2},
                    "tank_2": {"tank_type": "0-No storage tank", "standby_losses": 0},
                },
            }
        }

        output_path = tmp_path / "populated.xlsx"
        write_phpp(record, tmpl_path, output_path, map_path)

        read_back = read_phpp(output_path, map_path)
        assert read_back["DHW"]["recirc_piping"]["total_length"] == 13.5
        assert read_back["DHW"]["recirc_piping"]["diameter"] == 20
        assert read_back["DHW"]["tanks"]["tank_1"]["tank_type"] == "1-DHW and heating"
        assert read_back["DHW"]["tanks"]["tank_1"]["standby_losses"] == 1.2


# ---------------------------------------------------------------------------
# Unit tests for _collect_* functions
# ---------------------------------------------------------------------------


class TestCollectLabelAnchored:
    def test_collects_at_label_offset(self):
        wb = Workbook()
        ws = wb.active
        ws["A5"] = "My Label"

        fields = {
            "test_field": {
                "locator_string": "My Label",
                "locator_col": "A",
                "input_col": "B",
                "row_offset": 0,
            }
        }
        writes = {}
        _collect_label_anchored(ws, fields, {"test_field": 42}, ws.title, writes)
        assert _find_write(writes, ws.title, "B", 5) == 42

    def test_collects_with_row_offset(self):
        wb = Workbook()
        ws = wb.active
        ws["A5"] = "My Label"

        fields = {
            "test_field": {
                "locator_string": "My Label",
                "locator_col": "A",
                "input_col": "B",
                "row_offset": 1,
            }
        }
        writes = {}
        _collect_label_anchored(ws, fields, {"test_field": 99}, ws.title, writes)
        assert _find_write(writes, ws.title, "B", 6) == 99


class TestCollectRowOffset:
    def test_collects_at_anchor_plus_offset(self):
        wb = Workbook()
        ws = wb.active
        ws["E10"] = "Entry marker"

        sec_spec = {
            "header_locator": {"col": "D", "string": "Header"},
            "entry_locator": {"col": "E", "string": "Entry marker"},
            "items": {"input_col_start": "J"},
            "row_fields": {
                "length": {"row_offset": 2, "unit": "M"},
                "diameter": {"row_offset": 3, "unit": "MM"},
            },
        }
        writes = {}
        _collect_row_offset(ws, sec_spec, {"length": 13.5, "diameter": 20}, ws.title, writes)
        assert _find_write(writes, ws.title, "J", 12) == 13.5
        assert _find_write(writes, ws.title, "J", 13) == 20


class TestCollectColumnRow:
    def test_collects_tank_pattern(self):
        wb = Workbook()
        ws = wb.active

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
        data = {
            "tank_1": {"tank_type": "1-DHW and heating", "standby_losses": 1.2},
            "tank_2": {"tank_type": "0-No storage tank", "standby_losses": 0},
        }
        writes = {}
        _collect_column_row(ws, sec_spec, data, 191, ws.title, writes)
        assert _find_write(writes, ws.title, "J", 191) == "1-DHW and heating"
        assert _find_write(writes, ws.title, "M", 191) == "0-No storage tank"
        assert _find_write(writes, ws.title, "J", 196) == 1.2
        assert _find_write(writes, ws.title, "M", 196) == 0


class TestCollectBlock:
    def test_collects_block_rows_with_row_metadata(self):
        wb = Workbook()
        ws = wb.active
        ws["L5"] = "Windows and entrance doors"
        ws["L10"] = "Quan-"

        sec_spec = {
            "header_locator": {"col": "L", "string": "Windows and entrance doors"},
            "entry_locator": {"col": "L", "string": "Quan-"},
            "column_fields": {
                "quantity": {"column": "L"},
                "description": {"column": "N"},
                "width": {"column": "R"},
            },
        }
        rows_data = [
            {"_row": 11, "quantity": 2, "description": "South", "width": 1.5},
            {"_row": 12, "quantity": 1, "description": "East", "width": 1.2},
        ]
        writes = {}
        _collect_block(ws, sec_spec, rows_data, None, ws.title, writes)
        assert _find_write(writes, ws.title, "L", 11) == 2
        assert _find_write(writes, ws.title, "N", 11) == "South"
        assert _find_write(writes, ws.title, "R", 11) == 1.5
        assert _find_write(writes, ws.title, "L", 12) == 1
        assert _find_write(writes, ws.title, "N", 12) == "East"


class TestCollectItems:
    def test_collects_absolute_addresses(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "Overview"

        items = {
            "address_project_name": "C11",
            "address_count": "C27",
        }
        data = {
            "address_project_name": "Test House",
            "address_count": 3,
        }
        writes = {}
        _collect_items(ws, wb, items, data, ws.title, writes)
        assert _find_write(writes, ws.title, "C", 11) == "Test House"
        assert _find_write(writes, ws.title, "C", 27) == 3
