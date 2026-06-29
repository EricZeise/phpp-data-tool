# CLAUDE.md — PHPP Data Tool

## What this project is

An open-source Python CLI that **reads designer-entered input data from a filled PHPP workbook** (Passive House Planning Package — a proprietary multi-sheet Excel file), **stores it as a portable JSON record**, and **writes that record back into a blank PHPP workbook** to seed a new project.

The PHPP workbook and its formulas are proprietary (Passive House Institute, Darmstadt), but the **input data a designer enters is open and unrestricted**. This tool harvests only that open input data.

### MVP pipeline

```
Filled PHPP (.xlsx)  →  read  →  JSON record  →  write  →  Blank PHPP (.xlsx)
```

No database yet. The deferred step (Airtable or similar) comes after the round-trip is proven.

---

## Architecture decisions (already made)

| Decision | Choice | Rationale |
|----------|--------|-----------|
| Excel library | **openpyxl** | Headless, no Excel install needed, runs on any OS including Linux servers. |
| Persistence format | **JSON** (one `.json` file per building record) | Simplest MVP; Eric's original plan. |
| Field-map source | **`phpp_field_map.md`** shipped with this repo (see Appendix below) | Human-readable locator dictionary; machine-parseable; version-decoupled from PHPP cell addresses. |
| License | **MIT** (or any permissive) | Avoids GPL constraints that PHX would impose. |
| Python version | **3.10+** | f-strings, match/case, type hints. |

### Why not PHX?

PHX (PH-Tools/bldgtyp) is an existing open-source library that already does bidirectional PHPP I/O. It was evaluated and set aside for the MVP because:

- It requires **xlwings** (needs a live Excel install — not headless).
- It pulls in the **entire Ladybug/Honeybee stack** (~20+ transitive deps).
- It is **GPL-3.0** (copyleft).
- Its `from_PHPP` coverage targets energy-modeling fields, which may be a **subset** of what this tool needs.

PHX remains a valid future option if the project outgrows the custom layer. The field map in this repo was likely derived from PHX's internal config.

### Known openpyxl limitation

openpyxl reads **cached formula values only**. If a PHPP was last saved by Excel, caches are present and correct. If a blank PHPP is written by openpyxl and never opened in Excel, computed cells will be empty. This is acceptable for the MVP — the tool reads from Excel-saved files and writes *inputs only* (not formulas).

---

## Repository structure (target)

```
phpp-data-tool/
├── CLAUDE.md              ← this file
├── README.md
├── pyproject.toml         ← deps: openpyxl, click, pydantic
├── phpp_field_map.md      ← the locator dictionary (Appendix B below, ship as separate file)
├── src/
│   └── phpp_tool/
│       ├── __init__.py
│       ├── cli.py         ← click CLI: read / write / inspect commands
│       ├── map_parser.py  ← parse phpp_field_map.md into structured locators
│       ├── reader.py      ← open a filled PHPP, resolve locators, extract values → dict
│       ├── writer.py      ← open a blank PHPP, resolve locators, inject values from dict
│       ├── models.py      ← pydantic models for the building record JSON schema
│       └── locators.py    ← the six addressing strategies (see below)
├── tests/
│   ├── test_map_parser.py
│   ├── test_reader.py
│   ├── test_writer.py
│   └── fixtures/          ← small .xlsx test fixtures (NOT the real 10 MB PHPP)
└── records/               ← output directory for JSON building records
```

---

## The six addressing strategies

The field map uses six different ways to locate a cell. **All six must be implemented in `locators.py`.**

### 1. Label-anchored relative
Find `locator_string` in `locator_col`, then read/write `input_col` at the found row + `row_offset`.

```python
# Example: setpoint_winter
# Find "Interior temperature winter" in col J → found at row 28 → read col K, row 28+0
```

### 2. Header + entry locator (repeating blocks)
Find a header string to identify the section, then find the entry-start string to locate the first data row. Iterate rows until an end marker (e.g. "Unhide additional rows").

```python
# Example: window_rows
# Header: "Windows and entrance doors" in col L
# Entry start: "Quan-" in col L
# End: "Unhide additional rows" in col L
```

### 3. Named ranges (German Excel defined names)
Resolve an Excel defined name directly via `openpyxl`'s `workbook.defined_names`.

```python
# Example: footprint → SolarWW_Kollektorflaeche → SolarDHW!N22
```

### 4. Absolute address
Read/write a hard-coded cell reference.

```python
# Example: project_name → Overview!C11
```

### 5. Column + row-offset within a block
Anchor a block by its header, then apply row offsets for specific sub-fields.

```python
# Example: U-Values assembly block
# rsi_row_offset: 4, rse_row_offset: 5, first_layer_row_offset: 7
# result_val_row_offset: 19
```

### 6. Fixed result rows/cols
Named row/column constants for calculated outputs (read-only — these are formula results, not inputs, but useful for verification).

```python
# Example: Heating demand
# row_annual_demand: 78, col_kWh_year: O
```

---

## Discrepancies the parser must handle

These were verified against `PHPP_EN_V10_6_Example.xlsx`:

1. **Missing sheets are normal.** The map has an `EASY_PH` section but the example workbook has no `easyPH` tab. Skip gracefully.

2. **Mixed anchor conventions in blocks.** Most blocks anchor on label-row + offset. Some give an absolute `entry_row_start` instead. Example: DHW tanks — label "Storage type 1" is at row 189, but data starts at row 191 (label + 2). The map says `entry_row_start: 191`. The parser must check for `entry_row_start` and use it when present, falling back to label-search otherwise.

3. **Empty input cells are valid.** Example: `site_altitude` at Climate!D18 is blank in the example file. Store as `null` in JSON, not as an error.

4. **Minor map quality issues (handle or document):**
   - `phi_certification_class` row has an extra column split (malformed).
   - `KHW` typo in SolarDHW (should be `KWH`).
   - Climate `ud_block` locator names a label string where a column letter is expected.
   - `duct_assign_9` and `duct_assign_10` both point to column `Z` (duplicate target).
   - All four `psi_g_*` frame fields point to column `IR` (intentional — same cell).

---

## Verified facts from the example workbook

These ground-truth values are available for testing without needing the 10 MB file:

| Field | Location | Expected value |
|-------|----------|----------------|
| `setpoint_winter` | Verification: "Interior temperature winter" J28 → K28 | `20` |
| `setpoint_summer` | Verification: "Interior temp. summer" M28 → N28 | `25` |
| `num_of_units` | Verification: "No. of dwelling units" E29 → F29 | `1` |
| `phi_certification_type` | Verification: "Planned energy standard" T10 → T11 | `"10-Passive House"` |
| `project_name` | Overview!C11 | `"End-of-terrace Passive House "` |
| `dwellings_res` | Overview!C27 | `1` |
| `occupants_res` | Overview!C28 | `≈2.95` (computed) |
| `climate_zone` | Climate!D13 | `"3: Cool-temperate"` |
| `latitude` | Climate!F25 | `51.301` |
| `longitude` | Climate!H25 | `9.44` |
| `site_altitude` | Climate!D18 | *(empty — valid)* |
| DHW recirc total_length | DHW: entry E146, data J148 | `13.5` m |
| DHW recirc diameter | J149 | `20` mm |
| DHW recirc insul_thickness | J150 | `40` mm |
| DHW recirc water_temp | J159 | `60` °C |
| DHW tank type (tank_1) | J191 | `"1-DHW and heating"` |
| DHW tank type (tank_2) | M191 | `"0-No storage tank"` |
| Named range `Klima_Region` | Climate!D9 | *(resolves correctly)* |
| Named range `SolarWW_Kollektorflaeche` | SolarDHW!N22 | *(resolves correctly)* |

**42 sheets in the example workbook:** Brief instructions, Verification, Overview, Check, Variants, Comparison, PHeco, Moni, Climate, U-values, Areas, Ground, Components, Windows, Shading, Ventilation, Addl vent, Addl vent 2, Annual heating, Heating, Heating load, SummVent, Summer, Cooling, Cooling units, Cooling load, DHW+Distribution, SolarDHW, PV, Electricity, Use non-res, Electricity non-res, Aux Electricity, IHG, IHG non-res, PER, Compact, HP, HP Ground, Boiler, District heating, Data.

**2,216 defined (named) ranges** exist in the workbook. All German names referenced in the field map resolve correctly.

---

## Build order

1. **`map_parser.py`** — Parse `phpp_field_map.md` into a structured dict of locators, keyed by worksheet-key → section → field. Write tests against known fields.
2. **`locators.py`** — Implement the six addressing strategies as functions that take an openpyxl worksheet and a locator spec, return a cell reference or value.
3. **`reader.py`** — Orchestrate: open workbook → for each mapped sheet, resolve locators → collect values into a nested dict.
4. **`models.py`** — Define the pydantic model for a building record. Validate the dict from step 3.
5. **`writer.py`** — Reverse of reader: take a validated record, open a blank PHPP, resolve locators, write values.
6. **`cli.py`** — `phpp-tool read <filled.xlsx> -o record.json` and `phpp-tool write <record.json> <blank.xlsx> -o populated.xlsx`.

---

## Commands

```bash
# Install in dev mode
pip install -e ".[dev]"

# Run tests
pytest tests/ -v

# Read a PHPP into JSON
phpp-tool read path/to/filled_PHPP.xlsx -o records/my_building.json

# Write a record into a blank PHPP
phpp-tool write records/my_building.json path/to/blank_PHPP.xlsx -o output.xlsx

# Inspect the field map (list all mapped sheets and field counts)
phpp-tool inspect-map
```

---

## Constraints

- **Never read or embed PHPP formulas** — only designer-entered input values. The formulas are proprietary.
- **The field map is the single source of truth** for cell locations. No hard-coded cell addresses in Python code outside of the map parser.
- **Version-resilience**: when PHPP updates and cells move, only the `.md` map file changes. The Python code stays the same.
- **Graceful degradation**: missing sheets, empty cells, and unresolvable locators produce warnings, not crashes.

---

## Appendix — Field Map Reference (phpp_field_map.md)

The full field map is too large to inline here. It must be shipped as a separate file: **`phpp_field_map.md`**.

The map covers these worksheet sections (by normalized key):

| Worksheet key | Sheet name | Sections |
|---------------|------------|----------|
| `VERIFICATION` | Verification | building category, use, IHG type, occupancy, certification, setpoints, cooling |
| `VARIANTS` | Variants | results, inputs, assemblies, windows, ventilation |
| `CLIMATE` | Climate | active dataset, active block (monthly data), ud_block (user-defined), named ranges, defined ranges |
| `UVALUES` | U-values | constructor (assembly layers with row offsets) |
| `AREAS` | Areas | TFA input, summary rows, surface rows, thermal bridge rows |
| `GROUND` | Ground | *(stub — no detailed fields)* |
| `COMPONENTS` | Components | glazings, frames, ventilators |
| `WINDOWS` | Windows | window_rows (header/entry/end block) |
| `SHADING` | Shading | shading_rows (header/entry/end block) |
| `VENTILATION` | Ventilation | vent type, wind coefficients, airtightness |
| `ADDNL_VENT` | Addl vent | rooms, units, ducts |
| `HEATING_DEMAND` | Heating | fixed row/col constants for losses, gains, demand |
| `HEATING_PEAK_LOAD` | Heating load | fixed row/col constants |
| `COOLING_DEMAND` | Cooling | fixed row/col constants, absolute addresses |
| `COOLING_PEAK_LOAD` | Cooling load | fixed row/col constants |
| `SUMM_VENT` | SummVent | *(stub)* |
| `COOLING_UNITS` | Cooling units | supply air, recirc, dehumidification, panel (named ranges) |
| `DHW` | DHW+Distribution | recirc piping, branch piping, tanks |
| `SOLAR_DHW` | SolarDHW | named ranges, absolute addresses |
| `SOLAR_PV` | PV | columns/rows grid |
| `ELECTRICITY` | Electricity | input columns, input rows with appliance options |
| `ELEC_NON_RES` | Electricity non-res | lighting_rows block |
| `USE_NON_RES` | Use non-res | *(stub)* |
| `AUX_ELEC` | Aux Electricity | *(stub)* |
| `IHG_NON_RES` | IHG non-res | *(stub)* |
| `PER` | PER | named ranges, columns, addresses, heading-based sections |
| `HP` | HP | *(stub)* |
| `BOILER` | Boiler | *(stub)* |
| `DATA` | Data | version |
| `OVERVIEW` | Overview | basic data, building envelope, ventilation |
| `EASY_PH` | easyPH | *(stub — sheet absent from example workbook)* |

### Dropdown option mappings encoded in the map

- **Building category:** `1`/`2`/`11`/`12` → residential/other
- **Building use:** `10`/`12`/`20`–`23` → residential, office, school, other
- **IHG type:** `2`/`3`/`4` → standard, PHPP calc, non-res calc
- **Certification type:** `10`/`21`/`22`/`30`/`40` → Passive House, EnerPHit, Low Energy, Other
- **Certification class:** `10`/`11`/`20`/`30` → Classic PER/PE, Plus, Premium
- **Tank type:** `0`/`1`/`2` → none, DHW+heating, DHW only
- **Tank location:** `0`/`1` → outside, inside
- **Dishwasher/washing:** `1`/`2` → DHW/cold connection
- **Dryer:** `1`–`6` → clothesline through gas exhaust
- **Cooking:** `1`/`2`/`3` → electricity, natural gas, LPG
