"""Unit tests for core/workbook_manager.py — uses real .xlsx fixtures."""

from __future__ import annotations

import pytest

from excel_analyzer.core.workbook_manager import WorkbookEntry, WorkbookManager


class TestWorkbookManagerOpen:
    def test_open_returns_entry(self, simple_xlsx):
        mgr = WorkbookManager()
        entry = mgr.open(str(simple_xlsx), "wb")
        assert isinstance(entry, WorkbookEntry)
        assert entry.alias == "wb"
        entry.formula_wb.close()
        entry.value_wb.close()

    def test_open_sets_sheet_names(self, simple_xlsx):
        mgr = WorkbookManager()
        entry = mgr.open(str(simple_xlsx), "wb")
        assert "Data" in entry.sheet_names
        assert "Info" in entry.sheet_names
        entry.formula_wb.close()
        entry.value_wb.close()

    def test_open_sets_file_size(self, simple_xlsx):
        mgr = WorkbookManager()
        entry = mgr.open(str(simple_xlsx), "wb")
        assert entry.file_size_kb > 0
        entry.formula_wb.close()
        entry.value_wb.close()

    def test_open_duplicate_alias_raises(self, simple_xlsx):
        mgr = WorkbookManager()
        mgr.open(str(simple_xlsx), "wb")
        with pytest.raises(ValueError, match="already in use"):
            mgr.open(str(simple_xlsx), "wb")
        mgr.close("wb")

    def test_open_missing_file_raises(self, tmp_path):
        mgr = WorkbookManager()
        with pytest.raises(FileNotFoundError):
            mgr.open(str(tmp_path / "nonexistent.xlsx"), "wb")

    def test_open_unsupported_extension_raises(self, tmp_path):
        bad_file = tmp_path / "data.csv"
        bad_file.write_text("a,b,c")
        mgr = WorkbookManager()
        with pytest.raises(ValueError, match="Unsupported format"):
            mgr.open(str(bad_file), "wb")

    def test_open_dual_loading(self, simple_xlsx):
        """formula_wb and value_wb are different openpyxl instances."""
        mgr = WorkbookManager()
        entry = mgr.open(str(simple_xlsx), "wb")
        assert entry.formula_wb is not entry.value_wb
        entry.formula_wb.close()
        entry.value_wb.close()


class TestWorkbookManagerClose:
    def test_close_removes_from_registry(self, simple_xlsx):
        mgr = WorkbookManager()
        mgr.open(str(simple_xlsx), "wb")
        mgr.close("wb")
        assert mgr.list_all() == []

    def test_close_unknown_alias_raises(self):
        mgr = WorkbookManager()
        with pytest.raises(ValueError, match="No workbook"):
            mgr.close("ghost")

    def test_close_allows_reuse_of_alias(self, simple_xlsx):
        mgr = WorkbookManager()
        mgr.open(str(simple_xlsx), "wb")
        mgr.close("wb")
        # Re-opening with same alias should succeed
        entry = mgr.open(str(simple_xlsx), "wb")
        assert entry.alias == "wb"
        mgr.close("wb")


class TestWorkbookManagerGet:
    def test_get_returns_entry(self, simple_xlsx):
        mgr = WorkbookManager()
        mgr.open(str(simple_xlsx), "wb")
        entry = mgr.get("wb")
        assert entry.alias == "wb"
        mgr.close("wb")

    def test_get_unknown_alias_raises(self):
        mgr = WorkbookManager()
        with pytest.raises(ValueError, match="No workbook"):
            mgr.get("ghost")

    def test_get_error_lists_open_aliases(self, simple_xlsx):
        mgr = WorkbookManager()
        mgr.open(str(simple_xlsx), "wb1")
        with pytest.raises(ValueError, match="wb1"):
            mgr.get("ghost")
        mgr.close("wb1")


class TestWorkbookManagerListAll:
    def test_list_empty_initially(self):
        mgr = WorkbookManager()
        assert mgr.list_all() == []

    def test_list_returns_all_open(self, simple_xlsx, cross_sheet_xlsx):
        mgr = WorkbookManager()
        mgr.open(str(simple_xlsx), "wb1")
        mgr.open(str(cross_sheet_xlsx), "wb2")
        entries = mgr.list_all()
        aliases = {e.alias for e in entries}
        assert aliases == {"wb1", "wb2"}
        mgr.close("wb1")
        mgr.close("wb2")

    def test_list_after_close_reflects_state(self, simple_xlsx):
        mgr = WorkbookManager()
        mgr.open(str(simple_xlsx), "wb")
        mgr.close("wb")
        assert mgr.list_all() == []
