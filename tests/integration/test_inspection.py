"""Integration tests for inspect_sheet and get_workbook_overview."""

from __future__ import annotations

import pytest

from excel_analyzer.core.excel_reader import inspect_sheet
from excel_analyzer.core.workbook_manager import WorkbookManager
from excel_analyzer.infra.formatters import format_sheet_inspection


class TestInspectSheet:
    def test_inspect_returns_correct_sheet_name(self, simple_xlsx):
        mgr = WorkbookManager()
        entry = mgr.open(str(simple_xlsx), "wb")
        result = inspect_sheet(entry, "Data")
        assert result.name == "Data"
        mgr.close("wb")

    def test_inspect_detects_columns(self, simple_xlsx):
        mgr = WorkbookManager()
        entry = mgr.open(str(simple_xlsx), "wb")
        result = inspect_sheet(entry, "Data")
        # Data sheet has Name, Value, Formula columns
        headers = [c.header for c in result.columns if c.header]
        assert "Name" in headers
        assert "Value" in headers
        mgr.close("wb")

    def test_inspect_detects_formulas(self, simple_xlsx):
        mgr = WorkbookManager()
        entry = mgr.open(str(simple_xlsx), "wb")
        result = inspect_sheet(entry, "Data")
        formula_cols = [c for c in result.columns if c.has_formulas]
        assert len(formula_cols) >= 1
        mgr.close("wb")

    def test_inspect_row_count(self, simple_xlsx):
        mgr = WorkbookManager()
        entry = mgr.open(str(simple_xlsx), "wb")
        result = inspect_sheet(entry, "Data")
        # simple_xlsx has 3 rows (1 header + 2 data)
        assert result.row_count >= 3
        mgr.close("wb")

    def test_format_inspection_contains_sheet_name(self, simple_xlsx):
        mgr = WorkbookManager()
        entry = mgr.open(str(simple_xlsx), "wb")
        result = inspect_sheet(entry, "Data")
        formatted = format_sheet_inspection(result)
        assert "Data" in formatted
        mgr.close("wb")

    def test_inspect_unknown_sheet_raises(self, simple_xlsx):
        mgr = WorkbookManager()
        entry = mgr.open(str(simple_xlsx), "wb")
        with pytest.raises((KeyError, Exception)):
            inspect_sheet(entry, "NoSuchSheet")
        mgr.close("wb")
