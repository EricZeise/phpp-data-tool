# HANDOFF.md — Session Context for PHPP Data Tool

Read this file first, then read CLAUDE.md and phpp-field-mapping.md before doing any work.

---

## What this project is

A Python CLI that reads designer-entered input data from a filled PHPP workbook (Passive House Planning Package — proprietary multi-sheet Excel file), stores it as portable JSON, and writes that record back into a blank PHPP workbook. Only input data is harvested — never formulas.

```
Filled PHPP (.xlsx)  →  read  →  JSON record  →  write  →  Blank PHPP (.xlsx)
```

---

## What exists and works

### All 6 build steps are complete — 176 tests pass

```bash
source .venv/bin/activate
pytest tests/ -v
```

### Repository structure

```
PHX_Dev/
├── CLAUDE.md                    ← Architecture decisions, field map reference, constraints
├── HANDOFF.md                   ← This file
├── pyproject.toml               ← deps: openpyxl, click, pydantic, lxml; dev: pytest
├── phpp-field-mapping.md        ← The locator dictionary (31 worksheets)
├── roundtrip-test.sh            ← End-to-end round-trip evaluation script
├── src/
│   ├── phpp_tool/               ← The main tool (2,213 lines)
│   │   ├── cli.py               ← Click CLI: read / write / inspect-map (110 lines)
│   │   ├── map_parser.py        ← Parse phpp-field-mapping.md → structured dict (515 lines)
│   │   ├── locators.py          ← 6 addressing strategies + header filter (362 lines)
│   │   ├── reader.py            ← Open workbook → resolve locators → nested dict (366 lines)
│   │   ├── writer.py            ← Surgical ZIP/XML writer using lxml (618 lines)
│   │   └── models.py            ← Pydantic models for building record JSON (242 lines)
│   └── compare_json/            ← Standalone JSON diff tool
│       ├── cli.py               ← Click CLI: compare-json <file1> <file2>
│       └── compare.py           ← Deep comparison with categorized reporting
├── tests/                       ← 2,920 lines across 6 test files
│   ├── test_map_parser.py       ← 63 tests
│   ├── test_locators.py         ← 50 tests
│   ├── test_reader.py           ← 14 tests
│   ├── test_models.py           ← 20 tests
│   ├── test_writer.py           ← 21 tests (integration + _collect_* unit tests)
│   └── test_cli.py              ← 8 tests
├── Data/
│   ├── Example.xlsx             ← Filled PHPP (source for reading — proprietary, not committed)
│   ├── Model.xlsx               ← Blank PHPP template (target for writing)
│   ├── Surgical_Test_v3.xlsx    ← Latest surgical writer output — opens in Excel without recovery
│   └── (other test artifacts)
└── records/                     ← Output directory for JSON building records
```

### CLI entry points (defined in pyproject.toml)

| Command | Purpose |
|---------|---------|
| `phpp-tool read <filled.xlsx> -o record.json` | Read PHPP → JSON |
| `phpp-tool write <record.json> <blank.xlsx> -o populated.xlsx` | Write JSON → PHPP template |
| `phpp-tool inspect-map` | List mapped worksheets with field/section counts |
| `compare-json <file1> <file2>` | Deep JSON diff with categorized report |

All commands accept `--field-map <path>` (defaults to `phpp-field-mapping.md`).

---

## How to set up the environment

```bash
# Python 3.13 is at .venv; system Python (3.9) is too old
source .venv/bin/activate
pip install -e ".[dev]"
pytest tests/ -v
```

---

## The writer: surgical ZIP/XML approach

This is the most complex and recently reworked module. Understanding it is critical for future work.

### Why not openpyxl `wb.save()`?

`.xlsx` files are ZIP archives containing ~1,065 XML files. The PHPP workbook has 83 sheets (42 visible + 41 hidden SI duplicates), 294 charts, 415 drawings, 83 printer settings, and 2,216 named ranges. openpyxl's `load_workbook()` → `wb.save()` cycle deserializes and re-serializes the entire workbook through its incomplete object model, mangling features it doesn't support. This caused Excel to require 7 recovery passes to open the output.

### Two-phase architecture

**Phase 1 — Resolve addresses (openpyxl, read-only, never saved):**
- Opens template with `load_workbook(data_only=True)`
- Uses locator functions (label search, named ranges, etc.) to resolve cell addresses
- Collects all writes as `(col_letter, row, value)` tuples in a `SheetWrites` dict
- Closes openpyxl without saving

**Phase 2 — Surgical XML edits (lxml, ZIP-level):**
- Copies template ZIP byte-for-byte
- For each sheet with pending writes, reads only that sheet's XML from the ZIP
- Parses with `lxml.etree.fromstring()`
- Modifies only the `<sheetData>` section (cell values)
- Serializes only `<sheetData>` with `etree.tostring()`
- Splices the new `<sheetData>` back into the original raw bytes
- Everything outside `<sheetData>` stays untouched (byte-identical to template)

### Key writer design decisions

1. **sheetData splice, not full re-serialize:** `_patch_sheet_xml()` finds `<sheetData>...</sheetData>` boundaries in the original bytes, parses the full document with lxml to modify cells, but only re-serializes the `<sheetData>` element. The original bytes before and after `<sheetData>` are preserved verbatim. This avoids:
   - lxml reordering namespace attributes on the `<worksheet>` root element
   - Losing `\r\n` in header/footer text outside `<sheetData>`

2. **`\r\n` restoration:** The XML spec requires parsers to normalize `\r\n` → `\n`, and lxml does this. But Excel writes `\r\n` in cached formula values (e.g., `"T Comfort\r\ncriterion [°C]"`). After serializing `<sheetData>`, the writer checks if the original section had `\r\n` and does `.replace("\n", "\r\n")` on the output. This is safe because lxml without `pretty_print` never adds its own `\n` characters — every `\n` in the output was an original `\r\n`.

3. **Formula preservation:** `_patch_sheet_xml()` skips cells that have a `<f>` (formula) element. Without this guard, cached formula results read from the source workbook would overwrite formulas in the template, breaking shared formula groups and triggering Excel recovery. The writer only writes to input cells.

4. **Cell value encoding:** `_set_cell_value()` uses proper OOXML types:
   - Numbers (int/float): `<v>value</v>`, no `t` attribute
   - Booleans: `<v>1/0</v>`, `t="b"`
   - Strings: `<is><t>value</t></is>`, `t="inlineStr"`

5. **Non-scalar filtering:** `_collect()` silently skips None, dict, and list values to prevent writing Python repr strings as cell content.

6. **Named range handling:** `_collect_named_range()` strips `$` signs from coordinates (`$D$9` → `D9`) and takes the first cell of multi-cell ranges (`K17:R17` → `K17`).

### Result: byte-fidelity

For a typical write operation:
- 65 of 83 sheet XMLs are byte-identical to the template
- 18 sheets have only `<sheetData>` modified
- All 1,047 non-sheet ZIP entries are byte-identical
- `\r\n` counts match the original in all modified sheets
- Excel opens the output without any recovery warnings

---

## The header filter in locators.py

`_is_header_row()` filters out rows from repeating blocks (windows, shading, ventilation ducts, etc.) where all non-None values are strings. PHPP uses multi-row column headers with label fragments like "Quan-", "tity", "width", "in", "ft" — these are column headers, not data.

Without this filter, the JSON record contains garbage label text as "data," and writing it back overwrites column headers. The filter works because real data rows always have at least one numeric value (a quantity, area, measurement, or selection index).

**Limitation:** sections where valid data is all-string (like DHW tank type selections "1-DHW and heating") would be filtered. But those sections use column+row dispatch (`_read_column_row_section`), not the block resolver, so the filter doesn't affect them.

---

## Module details

### map_parser.py (515 lines, 63 tests)

Parses `phpp-field-mapping.md` into a structured dict keyed by worksheet key (31 worksheets). Output structure:

```python
{
    "VERIFICATION": {
        "worksheet_key": "VERIFICATION",
        "sheet_name": "Verification",
        "config": { ... },           # top-level key/value pairs, fixed row/col constants
        "fields": {                   # Strategy 1: label-anchored fields
            "setpoint_winter": {
                "locator_string": "Interior temperature winter [°C]:",
                "locator_col": "J", "input_col": "K", "row_offset": 0,
            }
        },
        "sections": {                 # named subsections (H3 headings)
            "section_name": {
                "header_locator": {"col": "L", "string": "..."},
                "entry_locator": {"col": "L", "string": "..."},
                "column_fields": { "field": {"column": "R", "unit": "M"} },
                "row_fields": { "field": {"row_offset": 2, "unit": "M"} },
                "items": { "key": "value_or_named_range_or_address" },
            }
        }
    }
}
```

### locators.py (362 lines, 50 tests)

Six addressing strategies + helpers:

| # | Strategy | Resolver function | Locates data by |
|---|----------|------------------|-----------------|
| 1 | Label-anchored | `resolve_label_anchored` | Find label text in a column, read offset cell |
| 2 | Block (repeating rows) | `resolve_block` | Header + entry markers, iterate column fields |
| 3 | Named ranges | `resolve_named_range` | German Excel defined names (`Klima_Region`) |
| 4 | Absolute address | `resolve_absolute` | Fixed cell ref like `C11` |
| 5 | Row offset within block | `resolve_row_offset` | Anchor row + offset |
| 6 | Fixed result rows/cols | `resolve_fixed` | Named row/col constants |

Key helpers: `_norm()` (Unicode NFKC + casefold), `_find_row_in_col()`, `_col_to_idx()` (handles multi-letter like IR, JZ), `classify_item()` (address vs named_range vs config).

### reader.py (366 lines, 14 tests)

`read_phpp(workbook_path, field_map_path)` → nested dict. Dispatch based on section keys:

| Pattern | Handler | Used by |
|---------|---------|---------|
| Label-anchored fields | `_read_label_anchored_fields` | Verification, Ventilation |
| Repeating block | `_read_block_section` | Windows, Shading, Components |
| Row-offset | `_read_row_offset_section` | DHW recirc/branch piping |
| Column + row | `_read_column_row_section` | DHW tanks |
| Static columns | `_read_static_column_section` | Climate, Components glazings |
| Items only | `_read_items_section` | Overview, SolarDHW, PER |

### writer.py (618 lines, 21 tests)

`write_phpp(record, template_path, output_path, field_map_path)`. Two-phase surgical approach described above. Internal `_collect_*` functions mirror reader dispatch:

| Reader | Writer collector |
|--------|-----------------|
| `_read_label_anchored_fields` | `_collect_label_anchored` |
| `_read_block_section` | `_collect_block` |
| `_read_row_offset_section` | `_collect_row_offset` |
| `_read_column_row_section` | `_collect_column_row` |
| `_read_static_column_section` | `_collect_static_column` |
| `_read_items_section` | `_collect_items` |

### models.py (242 lines, 20 tests)

Pydantic models with `extra="allow"`. Top-level `BuildingRecord` has 30 optional worksheet-key fields. Sub-models: `VerificationData`, `OverviewData`, `ClimateData`, `VentilationData`, `DHWData`, `WindowRow`, etc. All use `Data` suffix to avoid Python name collisions.

### compare_json (separate package)

`compare-json <file1> <file2>` — categorized diff report with: float rounding, value diffs, values lost/gained, missing/added keys, list length changes. Reports data fidelity percentage excluding cosmetic differences.

---

## Known issues and quirks

1. **Field map file naming:** CLAUDE.md says `phpp_field_map.md` but the actual file is `phpp-field-mapping.md`. Parser accepts a path argument.
2. **`phi_certification_class` malformed row** — extra column split in field map. Parser handles it.
3. **`KHW` typo** in SolarDHW config — parsed as-is, treat as KWH downstream.
4. **Duplicate column targets** — `duct_assign_9`/`10` both → column Z; four `psi_g_*` → column IR.
5. **Entry locator row is a column header** — `resolve_block` starts from entry_row + 1.
6. **Empty/stub worksheets** — Ground, SummVent, HP, Boiler, easyPH have no fields.
7. **Missing sheets are normal** — easyPH has no tab in the example workbook. Skipped gracefully.
8. **openpyxl warnings on load** — "Data Validation extension is not supported" and "Cannot parse header or footer" are expected and harmless. The surgical writer preserves these features because it never re-serializes them.
9. **The example PHPP workbook is proprietary** — not committed to the repo. Tests use small in-memory openpyxl fixtures.

---

## History of the writer rewrite

The writer went through three iterations to eliminate Excel recovery warnings:

1. **openpyxl `wb.save()`** — original approach. Re-serialized all 1,065 ZIP entries through openpyxl's incomplete object model. Excel required 7 recovery passes.

2. **stdlib `xml.etree.ElementTree` + regex patches** — attempted surgical XML editing but stdlib ET mangles namespace prefixes, reorders attributes, drops `standalone="yes"`. Regex patches were used to fix up the output. User explicitly rejected this: *"did you do exactly what I said you should not do, search and replace instead of proper XML parsing?"*

3. **lxml full re-serialize** — proper XML parsing, but `etree.tostring()` on the full document reordered namespace attributes on `<worksheet>` and normalized `\r\n` → `\n`. Excel required 1 recovery pass.

4. **lxml sheetData splice** (current) — parses with lxml but only re-serializes `<sheetData>`, splicing it back into the original bytes. Combined with `\r\n` restoration and formula-cell skip guard. Excel opens without any recovery. This is the version in `src/phpp_tool/writer.py`.

---

## Data files in Data/

| File | Purpose |
|------|---------|
| `Example.xlsx` | Filled PHPP workbook (source for reading) |
| `Model.xlsx` | Blank PHPP template (target for writing) |
| `Surgical_Test_v3.xlsx` | Latest writer output — verified clean open in Excel |
| `Surgical_Test_v2_Recovered.xlsx` | Excel-recovered version of v2 (has recovery log) |
| `Surgical_Test_v2_Recovered.xlsx.log` | Excel's repair log — identified shared formula corruption |

Intermediate test files (`Surgical_Test.xlsx`, `v2`, copies) can be cleaned up.

---

## Verified ground-truth values (for testing without the 10 MB PHPP)

| Field | Location | Expected value |
|-------|----------|----------------|
| `setpoint_winter` | Verification J28 → K28 | `20` |
| `setpoint_summer` | Verification M28 → N28 | `25` |
| `num_of_units` | Verification E29 → F29 | `1` |
| `phi_certification_type` | Verification T10 → T11 | `"10-Passive House"` |
| `project_name` | Overview!C11 | `"End-of-terrace Passive House "` |
| `dwellings_res` | Overview!C27 | `1` |
| `climate_zone` | Climate!D13 | `"3: Cool-temperate"` |
| `latitude` | Climate!F25 | `51.301` |
| `longitude` | Climate!H25 | `9.44` |
| `site_altitude` | Climate!D18 | *(empty — valid)* |
| DHW recirc total_length | J148 | `13.5` m |
| DHW recirc diameter | J149 | `20` mm |
| DHW tank type (tank_1) | J191 | `"1-DHW and heating"` |
| DHW tank type (tank_2) | M191 | `"0-No storage tank"` |
