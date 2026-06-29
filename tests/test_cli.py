"""Tests for phpp_tool.cli — Click CLI commands."""

from __future__ import annotations

import json
from pathlib import Path

import pytest
from click.testing import CliRunner
from openpyxl import Workbook, load_workbook

from phpp_tool.cli import main


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------


def _make_verification_wb(tmp_path: Path, name: str = "filled.xlsx") -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Verification"
    ws["J28"] = "Interior temperature winter [°C]:"
    ws["K28"] = 20
    ws["M28"] = "Interior temp. summer [°C]:"
    ws["N28"] = 25
    ws["E29"] = "No. of dwelling units:"
    ws["F29"] = 1
    p = tmp_path / name
    wb.save(str(p))
    return p


def _make_mini_map(tmp_path: Path) -> Path:
    content = """\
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
    p = tmp_path / "mini_map.md"
    p.write_text(content, encoding="utf-8")
    return p


# ---------------------------------------------------------------------------
# read command
# ---------------------------------------------------------------------------


class TestReadCommand:
    def test_read_to_stdout(self, tmp_path):
        wb_path = _make_verification_wb(tmp_path)
        map_path = _make_mini_map(tmp_path)

        runner = CliRunner()
        result = runner.invoke(main, [
            "read", str(wb_path), "--field-map", str(map_path),
        ])
        assert result.exit_code == 0, result.output
        data = json.loads(result.output)
        assert data["VERIFICATION"]["setpoint_winter"] == 20
        assert data["VERIFICATION"]["setpoint_summer"] == 25

    def test_read_to_file(self, tmp_path):
        wb_path = _make_verification_wb(tmp_path)
        map_path = _make_mini_map(tmp_path)
        out_path = tmp_path / "records" / "output.json"

        runner = CliRunner()
        result = runner.invoke(main, [
            "read", str(wb_path),
            "-o", str(out_path),
            "--field-map", str(map_path),
        ])
        assert result.exit_code == 0, result.output
        assert "Written to" in result.output

        data = json.loads(out_path.read_text(encoding="utf-8"))
        assert data["VERIFICATION"]["setpoint_winter"] == 20

    def test_read_missing_workbook(self, tmp_path):
        runner = CliRunner()
        result = runner.invoke(main, [
            "read", str(tmp_path / "nonexistent.xlsx"),
        ])
        assert result.exit_code != 0


# ---------------------------------------------------------------------------
# write command
# ---------------------------------------------------------------------------


class TestWriteCommand:
    def test_write_populates_template(self, tmp_path):
        template_path = _make_verification_wb(tmp_path, name="template.xlsx")
        map_path = _make_mini_map(tmp_path)

        # Clear input cells to simulate a blank template
        wb = load_workbook(str(template_path))
        ws = wb["Verification"]
        ws["K28"] = None
        ws["N28"] = None
        ws["F29"] = None
        wb.save(str(template_path))

        record = {
            "VERIFICATION": {
                "setpoint_winter": 21,
                "setpoint_summer": 26,
                "num_of_units": 2,
            }
        }
        record_path = tmp_path / "record.json"
        record_path.write_text(json.dumps(record), encoding="utf-8")

        out_path = tmp_path / "output.xlsx"

        runner = CliRunner()
        result = runner.invoke(main, [
            "write", str(record_path), str(template_path),
            "-o", str(out_path),
            "--field-map", str(map_path),
        ])
        assert result.exit_code == 0, result.output
        assert "Written to" in result.output

        wb2 = load_workbook(str(out_path))
        ws2 = wb2["Verification"]
        assert ws2["K28"].value == 21
        assert ws2["N28"].value == 26
        assert ws2["F29"].value == 2
        wb2.close()

    def test_write_missing_record(self, tmp_path):
        template_path = _make_verification_wb(tmp_path)
        runner = CliRunner()
        result = runner.invoke(main, [
            "write", str(tmp_path / "missing.json"), str(template_path),
            "-o", str(tmp_path / "out.xlsx"),
        ])
        assert result.exit_code != 0


# ---------------------------------------------------------------------------
# inspect-map command
# ---------------------------------------------------------------------------


class TestInspectMapCommand:
    def test_inspect_map(self, tmp_path):
        map_path = _make_mini_map(tmp_path)

        runner = CliRunner()
        result = runner.invoke(main, [
            "inspect-map", "--field-map", str(map_path),
        ])
        assert result.exit_code == 0, result.output
        assert "VERIFICATION" in result.output
        assert "3 fields" in result.output
        assert "Worksheets mapped: 1" in result.output


# ---------------------------------------------------------------------------
# Full round-trip: read → JSON → write → verify
# ---------------------------------------------------------------------------


class TestFullRoundTrip:
    def test_cli_read_then_write(self, tmp_path):
        """read a filled workbook to JSON, write it into a blank template, verify cells."""
        filled_path = _make_verification_wb(tmp_path, name="filled.xlsx")
        map_path = _make_mini_map(tmp_path)
        json_path = tmp_path / "record.json"

        runner = CliRunner()

        # Step 1: read
        result = runner.invoke(main, [
            "read", str(filled_path),
            "-o", str(json_path),
            "--field-map", str(map_path),
        ])
        assert result.exit_code == 0, result.output

        # Step 2: create a blank template (labels only)
        template_path = _make_verification_wb(tmp_path, name="template.xlsx")
        wb = load_workbook(str(template_path))
        ws = wb["Verification"]
        ws["K28"] = None
        ws["N28"] = None
        ws["F29"] = None
        wb.save(str(template_path))

        # Step 3: write
        out_path = tmp_path / "populated.xlsx"
        result = runner.invoke(main, [
            "write", str(json_path), str(template_path),
            "-o", str(out_path),
            "--field-map", str(map_path),
        ])
        assert result.exit_code == 0, result.output

        # Step 4: verify
        wb2 = load_workbook(str(out_path))
        ws2 = wb2["Verification"]
        assert ws2["K28"].value == 20
        assert ws2["N28"].value == 25
        assert ws2["F29"].value == 1
        wb2.close()


# ---------------------------------------------------------------------------
# version flag
# ---------------------------------------------------------------------------


class TestVersionFlag:
    def test_version(self):
        runner = CliRunner()
        result = runner.invoke(main, ["--version"])
        assert result.exit_code == 0
        assert "0.1.0" in result.output
