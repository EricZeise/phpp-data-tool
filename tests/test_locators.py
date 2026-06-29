"""Tests for phpp_tool.locators — all six addressing strategies.

Uses small in-memory openpyxl workbooks as fixtures rather than the
proprietary 10 MB PHPP file.
"""

from __future__ import annotations

import pytest
from openpyxl import Workbook

from phpp_tool.locators import (
    _col_to_idx,
    _find_row_in_col,
    _norm,
    _cell_value,
    classify_item,
    resolve_absolute,
    resolve_block,
    resolve_field,
    resolve_fixed,
    resolve_item,
    resolve_label_anchored,
    resolve_named_range,
    resolve_row_offset,
)


# ---------------------------------------------------------------------------
# Helper tests
# ---------------------------------------------------------------------------


class TestNorm:
    def test_basic(self):
        assert _norm("  Hello World  ") == "hello world"

    def test_nbsp(self):
        assert _norm("Interior\xa0temperature") == "interior temperature"

    def test_unicode_degree(self):
        assert _norm("Interior temperature winter [°C]:") == (
            "interior temperature winter [°c]:"
        )

    def test_none(self):
        assert _norm(None) == ""

    def test_number(self):
        assert _norm(42) == "42"


class TestColToIdx:
    def test_a(self):
        assert _col_to_idx("A") == 1

    def test_z(self):
        assert _col_to_idx("Z") == 26

    def test_aa(self):
        assert _col_to_idx("AA") == 27

    def test_ir(self):
        # I=9, R=18 → 9*26+18 = 252
        assert _col_to_idx("IR") == 252

    def test_lowercase(self):
        assert _col_to_idx("c") == 3


# ---------------------------------------------------------------------------
# Fixtures
# ---------------------------------------------------------------------------


@pytest.fixture
def verification_wb():
    """Simulate Verification sheet with label-anchored fields."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Verification"

    # setpoint_winter: label in J28, value in K28
    ws["J28"] = "Interior temperature winter [°C]:"
    ws["K28"] = 20

    # setpoint_summer: label in M28, value in N28
    ws["M28"] = "Interior temp. summer [°C]:"
    ws["N28"] = 25

    # num_of_units: label in E29, value in F29
    ws["E29"] = "No. of dwelling units:"
    ws["F29"] = 1

    # phi_certification_type: label in T10, value in T11 (offset 1)
    ws["T10"] = "Planned energy standard"
    ws["T11"] = "10-Passive House"

    return wb


@pytest.fixture
def overview_wb():
    """Simulate Overview sheet with absolute addresses."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Overview"
    ws["C11"] = "End-of-terrace Passive House "
    ws["C27"] = 1
    ws["C28"] = 2.95
    return wb


@pytest.fixture
def climate_wb():
    """Simulate Climate sheet with absolute addresses and empty cells."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Climate"
    ws["D13"] = "3: Cool-temperate"
    ws["D17"] = 225
    ws["D18"] = None  # empty — valid
    ws["F25"] = 51.301
    ws["H25"] = 9.44
    return wb


@pytest.fixture
def dhw_wb():
    """Simulate DHW+Distribution sheet with row-offset and block patterns."""
    wb = Workbook()
    ws = wb.active
    ws.title = "DHW+Distribution"

    # Recirc piping: header at D143, entry at E146, data starts at J148
    ws["D143"] = "DHW distribution"
    ws["E146"] = "DHW circulation pipes or, for heat interface units, forward and return flows"
    # row_offset 2 from E146 → row 148
    ws["J148"] = 13.5   # total_length
    ws["J149"] = 20     # diameter
    ws["J150"] = 40     # insul_thickness
    ws["J152"] = 0.035  # insul_conductivity (offset 6)
    ws["J159"] = 60     # water_temp (offset 13)

    # Tanks: header at D185, entry label at J189, data starts at row 191
    ws["D185"] = "Storage heat losses"
    ws["J189"] = "Storage type 1"
    ws["J191"] = "1-DHW and heating"    # tank_1 type (row 191 + 0)
    ws["M191"] = "0-No storage tank"     # tank_2 type
    ws["J196"] = 1.2                     # standby_losses (row 191 + 5)
    ws["J197"] = 200                     # storage_capacity (row 191 + 6)

    return wb


@pytest.fixture
def named_range_wb():
    """Workbook with German named ranges."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Climate"

    ws["D9"] = "Europe"
    ws["D10"] = "Germany"

    from openpyxl.workbook.defined_name import DefinedName

    dn1 = DefinedName("Klima_Region", attr_text="Climate!$D$9")
    wb.defined_names.add(dn1)

    dn2 = DefinedName("Klima_Region2", attr_text="Climate!$D$10")
    wb.defined_names.add(dn2)

    # SolarDHW range
    ws_solar = wb.create_sheet("SolarDHW")
    ws_solar["N22"] = 5.5
    dn3 = DefinedName(
        "SolarWW_Kollektorflaeche", attr_text="SolarDHW!$N$22"
    )
    wb.defined_names.add(dn3)

    return wb


@pytest.fixture
def block_wb():
    """Simulate a repeating block (windows-like pattern)."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Windows"

    # Header row
    ws["L5"] = "Windows and entrance doors"
    # Entry start marker — in the real PHPP this is a column header
    # and the first actual data row is directly below it
    ws["L10"] = "Quan-"

    # Data rows (starting at row 11, the row after the entry marker)
    ws["L11"] = 2
    ws["N11"] = "Living room south"
    ws["R11"] = 1.5
    ws["S11"] = 2.0

    ws["L12"] = 1
    ws["N12"] = "Kitchen east"
    ws["R12"] = 1.2
    ws["S12"] = 1.4

    ws["L13"] = None
    ws["N13"] = None

    # End marker
    ws["L14"] = "Unhide additional rows"

    return wb


@pytest.fixture
def fixed_result_wb():
    """Simulate a sheet with fixed result locations."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Heating"

    ws["O78"] = 15.3   # annual demand kWh/yr
    ws["Q78"] = 12.1   # annual demand kWh/m²yr
    ws["O45"] = 3200   # total losses

    return wb


# ---------------------------------------------------------------------------
# Strategy 1: Label-anchored
# ---------------------------------------------------------------------------


class TestLabelAnchored:
    def test_setpoint_winter(self, verification_wb):
        ws = verification_wb.active
        val = resolve_label_anchored(
            ws,
            locator_col="J",
            locator_string="Interior temperature winter",
            input_col="K",
            row_offset=0,
        )
        assert val == 20

    def test_setpoint_summer(self, verification_wb):
        ws = verification_wb.active
        val = resolve_label_anchored(
            ws,
            locator_col="M",
            locator_string="Interior temp. summer",
            input_col="N",
        )
        assert val == 25

    def test_num_of_units(self, verification_wb):
        ws = verification_wb.active
        val = resolve_label_anchored(
            ws, locator_col="E",
            locator_string="No. of dwelling units",
            input_col="F",
        )
        assert val == 1

    def test_certification_type_with_offset(self, verification_wb):
        ws = verification_wb.active
        val = resolve_label_anchored(
            ws,
            locator_col="T",
            locator_string="Planned energy standard",
            input_col="T",
            row_offset=1,
        )
        assert val == "10-Passive House"

    def test_label_not_found_returns_none(self, verification_wb):
        ws = verification_wb.active
        val = resolve_label_anchored(
            ws,
            locator_col="A",
            locator_string="nonexistent label xyz",
            input_col="B",
        )
        assert val is None

    def test_resolve_field_dispatches_label(self, verification_wb):
        ws = verification_wb.active
        spec = {
            "locator_string": "Interior temperature winter",
            "locator_col": "J",
            "input_col": "K",
            "row_offset": 0,
        }
        assert resolve_field(spec, ws, verification_wb) == 20


# ---------------------------------------------------------------------------
# Strategy 2: Block (repeating rows)
# ---------------------------------------------------------------------------


class TestBlock:
    def test_window_rows(self, block_wb):
        ws = block_wb.active
        rows = resolve_block(
            ws,
            header_locator={"col": "L", "string": "Windows and entrance doors"},
            entry_locator={"col": "L", "string": "Quan-"},
            column_fields={
                "quantity": {"column": "L"},
                "description": {"column": "N"},
                "width": {"column": "R"},
                "height": {"column": "S"},
            },
        )
        assert len(rows) == 2
        assert rows[0]["quantity"] == 2
        assert rows[0]["description"] == "Living room south"
        assert rows[0]["width"] == 1.5
        assert rows[1]["quantity"] == 1
        assert rows[1]["description"] == "Kitchen east"

    def test_block_with_entry_row_start(self, dhw_wb):
        ws = dhw_wb.active
        rows = resolve_block(
            ws,
            header_locator={"col": "D", "string": "Storage heat losses"},
            entry_locator={"col": "J", "string": "Storage type 1"},
            column_fields={
                "tank_1": {"column": "J"},
                "standby": {"column": "J"},
            },
            entry_row_start=196,
        )
        assert len(rows) >= 1
        assert rows[0]["tank_1"] == 1.2

    def test_empty_block(self, block_wb):
        ws = block_wb.active
        rows = resolve_block(
            ws,
            header_locator={"col": "A", "string": "nonexistent header"},
            entry_locator={"col": "A", "string": "no entry"},
            column_fields={"x": {"column": "A"}},
        )
        assert rows == []


# ---------------------------------------------------------------------------
# Strategy 3: Named ranges
# ---------------------------------------------------------------------------


class TestNamedRange:
    def test_klima_region(self, named_range_wb):
        val = resolve_named_range(named_range_wb, "Klima_Region")
        assert val == "Europe"

    def test_klima_region2(self, named_range_wb):
        val = resolve_named_range(named_range_wb, "Klima_Region2")
        assert val == "Germany"

    def test_solar_collector_area(self, named_range_wb):
        val = resolve_named_range(named_range_wb, "SolarWW_Kollektorflaeche")
        assert val == 5.5

    def test_missing_range_returns_none(self, named_range_wb):
        val = resolve_named_range(named_range_wb, "NonExistent_Range")
        assert val is None


# ---------------------------------------------------------------------------
# Strategy 4: Absolute address
# ---------------------------------------------------------------------------


class TestAbsolute:
    def test_project_name(self, overview_wb):
        ws = overview_wb.active
        val = resolve_absolute(ws, "C11")
        assert val == "End-of-terrace Passive House "

    def test_climate_zone(self, climate_wb):
        ws = climate_wb.active
        val = resolve_absolute(ws, "D13")
        assert val == "3: Cool-temperate"

    def test_latitude(self, climate_wb):
        ws = climate_wb.active
        assert resolve_absolute(ws, "F25") == 51.301

    def test_longitude(self, climate_wb):
        ws = climate_wb.active
        assert resolve_absolute(ws, "H25") == 9.44

    def test_empty_cell_returns_none(self, climate_wb):
        ws = climate_wb.active
        val = resolve_absolute(ws, "D18")
        assert val is None

    def test_dwellings(self, overview_wb):
        ws = overview_wb.active
        assert resolve_absolute(ws, "C27") == 1


# ---------------------------------------------------------------------------
# Strategy 5: Row offset within a block
# ---------------------------------------------------------------------------


class TestRowOffset:
    def test_dhw_recirc_total_length(self, dhw_wb):
        ws = dhw_wb.active
        # entry at row 146, offset 2 → row 148
        val = resolve_row_offset(ws, anchor_row=146, col="J", row_offset=2)
        assert val == 13.5

    def test_dhw_recirc_diameter(self, dhw_wb):
        ws = dhw_wb.active
        val = resolve_row_offset(ws, anchor_row=146, col="J", row_offset=3)
        assert val == 20

    def test_dhw_recirc_insul_thickness(self, dhw_wb):
        ws = dhw_wb.active
        val = resolve_row_offset(ws, anchor_row=146, col="J", row_offset=4)
        assert val == 40

    def test_dhw_recirc_conductivity(self, dhw_wb):
        ws = dhw_wb.active
        val = resolve_row_offset(ws, anchor_row=146, col="J", row_offset=6)
        assert val == 0.035

    def test_dhw_tank_type(self, dhw_wb):
        ws = dhw_wb.active
        val = resolve_row_offset(ws, anchor_row=191, col="J", row_offset=0)
        assert val == "1-DHW and heating"

    def test_dhw_tank_standby_losses(self, dhw_wb):
        ws = dhw_wb.active
        val = resolve_row_offset(ws, anchor_row=191, col="J", row_offset=5)
        assert val == 1.2


# ---------------------------------------------------------------------------
# Strategy 6: Fixed result rows/cols
# ---------------------------------------------------------------------------


class TestFixedResult:
    def test_annual_demand(self, fixed_result_wb):
        ws = fixed_result_wb.active
        val = resolve_fixed(ws, row=78, col="O")
        assert val == 15.3

    def test_annual_demand_specific(self, fixed_result_wb):
        ws = fixed_result_wb.active
        val = resolve_fixed(ws, row=78, col="Q")
        assert val == 12.1

    def test_total_losses(self, fixed_result_wb):
        ws = fixed_result_wb.active
        val = resolve_fixed(ws, row=45, col="O")
        assert val == 3200


# ---------------------------------------------------------------------------
# Item classification
# ---------------------------------------------------------------------------


class TestClassifyItem:
    def test_cell_ref(self):
        assert classify_item("climate_zone", "D13") == "address"

    def test_cell_ref_wide(self):
        assert classify_item("x", "AN176") == "address"

    def test_named_range(self):
        assert classify_item("country", "Klima_Region") == "named_range"

    def test_named_range_long(self):
        assert classify_item("x", "PE_Waermeerzeuger_primaer") == "named_range"

    def test_config_int(self):
        assert classify_item("entry_row_start", 191) == "config"

    def test_config_unit_string(self):
        assert classify_item("unit", "kWh") == "config"


# ---------------------------------------------------------------------------
# resolve_item integration
# ---------------------------------------------------------------------------


class TestResolveItem:
    def test_address_item(self, climate_wb):
        ws = climate_wb.active
        val = resolve_item("climate_zone", "D13", ws, climate_wb)
        assert val == "3: Cool-temperate"

    def test_named_range_item(self, named_range_wb):
        ws = named_range_wb.active
        val = resolve_item(
            "country", "Klima_Region", ws, named_range_wb
        )
        assert val == "Europe"

    def test_config_item_passthrough(self, climate_wb):
        ws = climate_wb.active
        val = resolve_item("entry_row_start", 191, ws, climate_wb)
        assert val == 191

    def test_empty_address_returns_none(self, climate_wb):
        ws = climate_wb.active
        val = resolve_item("site_altitude", "D18", ws, climate_wb)
        assert val is None


# ---------------------------------------------------------------------------
# _find_row_in_col
# ---------------------------------------------------------------------------


class TestFindRowInCol:
    def test_contains_match(self, verification_wb):
        ws = verification_wb.active
        row = _find_row_in_col(ws, "J", "temperature winter")
        assert row == 28

    def test_exact_match(self, verification_wb):
        ws = verification_wb.active
        row = _find_row_in_col(
            ws, "J",
            "Interior temperature winter [°C]:",
            contains=False,
        )
        assert row == 28

    def test_not_found(self, verification_wb):
        ws = verification_wb.active
        row = _find_row_in_col(ws, "A", "does not exist anywhere")
        assert row is None

    def test_nbsp_in_cell(self):
        wb = Workbook()
        ws = wb.active
        ws["A1"] = "Hello\xa0World"
        row = _find_row_in_col(ws, "A", "Hello World")
        assert row == 1
