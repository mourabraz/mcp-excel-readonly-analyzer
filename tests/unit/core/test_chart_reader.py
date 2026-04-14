"""Unit tests for core/chart_reader.py — uses chart_xlsx fixture."""

from __future__ import annotations

import pytest

from excel_analyzer.core.chart_reader import get_sheet_charts
from excel_analyzer.core.workbook_manager import WorkbookManager


class TestGetSheetCharts:
    def test_returns_correct_chart_count(self, chart_xlsx):
        mgr = WorkbookManager()
        entry = mgr.open(str(chart_xlsx), "wb")
        try:
            result = get_sheet_charts(entry, "Sales")
            assert result.chart_count == 1
        finally:
            mgr.close("wb")

    def test_chart_type_extracted(self, chart_xlsx):
        mgr = WorkbookManager()
        entry = mgr.open(str(chart_xlsx), "wb")
        try:
            result = get_sheet_charts(entry, "Sales")
            assert result.charts[0].chart_type == "BarChart"
        finally:
            mgr.close("wb")

    def test_chart_title_extracted(self, chart_xlsx):
        mgr = WorkbookManager()
        entry = mgr.open(str(chart_xlsx), "wb")
        try:
            result = get_sheet_charts(entry, "Sales")
            assert result.charts[0].title == "Monthly Revenue"
        finally:
            mgr.close("wb")

    def test_axis_titles_extracted(self, chart_xlsx):
        mgr = WorkbookManager()
        entry = mgr.open(str(chart_xlsx), "wb")
        try:
            chart = get_sheet_charts(entry, "Sales").charts[0]
            assert chart.x_axis_title == "Month"
            assert chart.y_axis_title == "USD"
        finally:
            mgr.close("wb")

    def test_series_count(self, chart_xlsx):
        mgr = WorkbookManager()
        entry = mgr.open(str(chart_xlsx), "wb")
        try:
            chart = get_sheet_charts(entry, "Sales").charts[0]
            assert len(chart.series) == 2
        finally:
            mgr.close("wb")

    def test_series_values_range(self, chart_xlsx):
        mgr = WorkbookManager()
        entry = mgr.open(str(chart_xlsx), "wb")
        try:
            chart = get_sheet_charts(entry, "Sales").charts[0]
            # Values range should reference B and C columns
            ranges = [s.values_range for s in chart.series]
            assert any("B" in r for r in ranges if r)
            assert any("C" in r for r in ranges if r)
        finally:
            mgr.close("wb")

    def test_series_categories_range(self, chart_xlsx):
        mgr = WorkbookManager()
        entry = mgr.open(str(chart_xlsx), "wb")
        try:
            chart = get_sheet_charts(entry, "Sales").charts[0]
            # All series should share the same categories range (column A)
            for ser in chart.series:
                assert ser.categories_range is not None
                assert "A" in ser.categories_range
        finally:
            mgr.close("wb")

    def test_series_name_extracted(self, chart_xlsx):
        mgr = WorkbookManager()
        entry = mgr.open(str(chart_xlsx), "wb")
        try:
            chart = get_sheet_charts(entry, "Sales").charts[0]
            names = [s.name for s in chart.series]
            # Series names are cell references like "'Sales'!B1"
            assert any(names)
        finally:
            mgr.close("wb")

    def test_table_cross_ref_matched(self, chart_xlsx):
        mgr = WorkbookManager()
        entry = mgr.open(str(chart_xlsx), "wb")
        try:
            chart = get_sheet_charts(entry, "Sales").charts[0]
            # At least one series should match SalesTable
            table_refs = [s.values_table_ref for s in chart.series]
            matched = [t for t in table_refs if t is not None]
            assert len(matched) > 0
            assert matched[0].table_name == "SalesTable"
        finally:
            mgr.close("wb")

    def test_legend_is_true(self, chart_xlsx):
        mgr = WorkbookManager()
        entry = mgr.open(str(chart_xlsx), "wb")
        try:
            chart = get_sheet_charts(entry, "Sales").charts[0]
            assert chart.legend is True
        finally:
            mgr.close("wb")

    def test_pie_chart_no_axis_titles(self, chart_xlsx):
        mgr = WorkbookManager()
        entry = mgr.open(str(chart_xlsx), "wb")
        try:
            result = get_sheet_charts(entry, "Distribution")
            assert result.chart_count == 1
            chart = result.charts[0]
            assert chart.chart_type == "PieChart"
            assert chart.title == "Split"
            # PieChart has no axes
            assert chart.x_axis_title is None
            assert chart.y_axis_title is None
        finally:
            mgr.close("wb")

    def test_no_charts_returns_empty(self, simple_xlsx):
        mgr = WorkbookManager()
        entry = mgr.open(str(simple_xlsx), "wb")
        try:
            result = get_sheet_charts(entry, "Data")
            assert result.chart_count == 0
            assert result.charts == []
            assert result.file_too_large is False
        finally:
            mgr.close("wb")

    def test_unknown_sheet_raises(self, chart_xlsx):
        mgr = WorkbookManager()
        entry = mgr.open(str(chart_xlsx), "wb")
        try:
            with pytest.raises(ValueError, match="not found"):
                get_sheet_charts(entry, "NonExistent")
        finally:
            mgr.close("wb")

    def test_file_too_large_flag(self, chart_xlsx):
        mgr = WorkbookManager()
        entry = mgr.open(str(chart_xlsx), "wb")
        try:
            # Temporarily inflate the file size to trigger the threshold
            original = entry.file_size_kb
            entry.file_size_kb = 6000.0
            result = get_sheet_charts(entry, "Sales")
            assert result.file_too_large is True
            assert result.chart_count == 0
            entry.file_size_kb = original
        finally:
            mgr.close("wb")
