# PHPP Data Tool

A Python CLI that reads designer-entered input data from filled [PHPP](https://passivehouse.com/04_phpp/04_phpp.htm) (Passive House Planning Package) workbooks, stores it as portable JSON, and writes that record back into a blank PHPP workbook to seed a new project.

```
Filled PHPP (.xlsx)  →  read  →  JSON record  →  write  →  Blank PHPP (.xlsx)
```

The PHPP workbook and its formulas are proprietary (Passive House Institute, Darmstadt), but the input data a designer enters is open and unrestricted. This tool harvests only that open input data.

## Installation

Requires Python 3.10+.

```bash
pip install -e ".[dev]"
```

## Usage

### Read a PHPP into JSON

```bash
phpp-tool read path/to/filled_PHPP.xlsx -o records/my_building.json
```

### Write a record into a blank PHPP

```bash
phpp-tool write records/my_building.json path/to/blank_PHPP.xlsx -o output.xlsx
```

### Inspect the field map

```bash
phpp-tool inspect-map
```

### Compare two JSON records

```bash
compare-json record_a.json record_b.json
```

## How it works

The tool uses a **field map** (`phpp-field-mapping.md`) as the single source of truth for cell locations across 31 PHPP worksheets. Six addressing strategies locate data in the workbook:

1. **Label-anchored** — find label text in a column, read the offset cell
2. **Block (repeating rows)** — header + entry markers, iterate column fields
3. **Named ranges** — German Excel defined names (e.g. `Klima_Region`)
4. **Absolute address** — fixed cell references (e.g. `Overview!C11`)
5. **Row offset within block** — anchor row + offset for sub-fields
6. **Fixed result rows/cols** — named constants for calculated outputs

### Surgical writer

Writing back to PHPP uses a two-phase approach to preserve workbook integrity:

1. **Phase 1** — openpyxl resolves cell addresses (read-only, never saved)
2. **Phase 2** — lxml performs surgical XML edits within the `.xlsx` ZIP archive, modifying only `<sheetData>` sections while preserving everything else byte-for-byte

This produces output files that Excel opens without any recovery warnings.

## Project structure

```
phpp-data-tool/
├── src/
│   ├── phpp_tool/
│   │   ├── cli.py           ← Click CLI entry points
│   │   ├── map_parser.py    ← Parse field map into structured locators
│   │   ├── locators.py      ← Six addressing strategies
│   │   ├── reader.py        ← Read PHPP workbook → nested dict
│   │   ├── writer.py        ← Surgical ZIP/XML writer
│   │   └── models.py        ← Pydantic models for building records
│   └── compare_json/        ← Standalone JSON diff tool
├── tests/                   ← 176 tests
├── phpp-field-mapping.md    ← Locator dictionary (31 worksheets)
├── Data/                    ← PHPP workbooks (not committed)
└── records/                 ← Output directory for JSON records
```

## Running tests

```bash
pytest tests/ -v
```

## Dependencies

- [openpyxl](https://openpyxl.readthedocs.io/) — headless Excel I/O (no Excel install needed)
- [click](https://click.palletsprojects.com/) — CLI framework
- [pydantic](https://docs.pydantic.dev/) — data validation
- [lxml](https://lxml.de/) — XML processing for surgical writer

## License

MIT
