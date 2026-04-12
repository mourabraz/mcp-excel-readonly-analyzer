"""Integration tests for workbook loading: open → read → close."""

from __future__ import annotations

import pytest

from excel_analyzer.core.excel_reader import get_all_sheets_info
from excel_analyzer.core.workbook_manager import WorkbookManager


class TestWorkbookLoading:
    def test_open_and_list(self, simple_xlsx):
        mgr = WorkbookManager()
        mgr.open(str(simple_xlsx), "wb")
        entries = mgr.list_all()
        assert len(entries) == 1
        assert entries[0].alias == "wb"
        mgr.close("wb")

    def test_open_two_workbooks(self, simple_xlsx, cross_sheet_xlsx):
        mgr = WorkbookManager()
        mgr.open(str(simple_xlsx), "wb1")
        mgr.open(str(cross_sheet_xlsx), "wb2")
        aliases = {e.alias for e in mgr.list_all()}
        assert aliases == {"wb1", "wb2"}
        mgr.close("wb1")
        mgr.close("wb2")

    def test_sheet_names_loaded(self, simple_xlsx):
        mgr = WorkbookManager()
        entry = mgr.open(str(simple_xlsx), "wb")
        assert set(entry.sheet_names) == {"Data", "Info"}
        mgr.close("wb")

    def test_formula_wb_reads_formula(self, simple_xlsx):
        """formula_wb (data_only=False) should store formula strings."""
        mgr = WorkbookManager()
        entry = mgr.open(str(simple_xlsx), "wb")
        ws = entry.formula_wb["Data"]
        # C2 was set to "=B2*2" in the fixture
        cell = ws["C2"]
        assert cell.value == "=B2*2"
        mgr.close("wb")

    def test_get_all_sheets_info_returns_all(self, simple_xlsx):
        mgr = WorkbookManager()
        entry = mgr.open(str(simple_xlsx), "wb")
        sheets = get_all_sheets_info(entry)
        names = {s.name for s in sheets}
        assert names == {"Data", "Info"}
        mgr.close("wb")

    def test_close_frees_registry(self, simple_xlsx):
        mgr = WorkbookManager()
        mgr.open(str(simple_xlsx), "wb")
        mgr.close("wb")
        with pytest.raises(ValueError):
            mgr.get("wb")
