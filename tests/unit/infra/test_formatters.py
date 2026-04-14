"""Unit tests for infra/formatters.py — no I/O, synthetic data."""

from __future__ import annotations

from excel_analyzer.core.types import (
    CellInfo,
    ChartInfo,
    ChartSeriesInfo,
    ChartSeriesTableRef,
    SheetChartsResult,
    SheetInfo,
    WorkbookInfo,
    WorkbookSummary,
)
from excel_analyzer.infra.formatters import (
    format_cell_info,
    format_range_as_table,
    format_sheet_charts,
    format_workbook_info,
    format_workbook_list,
)

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------


def _sheet(name: str, rows: int = 10, cols: int = 3) -> SheetInfo:
    return SheetInfo(
        name=name,
        dimensions=f"A1:{chr(64 + cols)}{rows}",
        row_count=rows,
        col_count=cols,
    )


def _wb_info(**kwargs) -> WorkbookInfo:
    defaults = dict(
        alias="wb",
        file_path="/tmp/test.xlsx",
        file_size_kb=12.5,
        sheet_count=2,
        sheets=[_sheet("Data"), _sheet("Info")],
        named_ranges=[],
    )
    defaults.update(kwargs)
    return WorkbookInfo(**defaults)


# ---------------------------------------------------------------------------
# format_workbook_info
# ---------------------------------------------------------------------------


class TestFormatWorkbookInfo:
    def test_contains_alias(self):
        result = format_workbook_info(_wb_info(alias="mybook"))
        assert "mybook" in result

    def test_contains_sheet_names(self):
        result = format_workbook_info(_wb_info())
        assert "Data" in result
        assert "Info" in result

    def test_optional_author_shown(self):
        result = format_workbook_info(_wb_info(author="Alice"))
        assert "Alice" in result

    def test_optional_author_absent(self):
        result = format_workbook_info(_wb_info(author=None))
        assert "Author" not in result

    def test_no_named_ranges_section_absent(self):
        result = format_workbook_info(_wb_info(named_ranges=[]))
        assert "Named Ranges" not in result

    def test_file_size_present(self):
        result = format_workbook_info(_wb_info(file_size_kb=99.9))
        assert "99.9" in result


# ---------------------------------------------------------------------------
# format_workbook_list
# ---------------------------------------------------------------------------


class TestFormatWorkbookList:
    def test_empty_list_message(self):
        result = format_workbook_list([])
        assert "No workbooks" in result

    def test_single_workbook(self):
        s = WorkbookSummary(
            alias="wb",
            file_path="/tmp/test.xlsx",
            file_size_kb=5.0,
            sheet_count=1,
        )
        result = format_workbook_list([s])
        assert "wb" in result
        assert "/tmp/test.xlsx" in result

    def test_multiple_workbooks(self):
        summaries = [
            WorkbookSummary(
                alias=f"wb{i}",
                file_path=f"/tmp/test{i}.xlsx",
                file_size_kb=1.0,
                sheet_count=1,
            )
            for i in range(3)
        ]
        result = format_workbook_list(summaries)
        assert "wb0" in result
        assert "wb1" in result
        assert "wb2" in result


# ---------------------------------------------------------------------------
# format_cell_info
# ---------------------------------------------------------------------------


class TestFormatCellInfo:
    def _cell(self, **kwargs) -> CellInfo:
        defaults = dict(
            coordinate="B2",
            sheet_name="Sheet1",
            value="Hello",
            formula=None,
            data_type="str",
            number_format="General",
            is_merged=False,
        )
        defaults.update(kwargs)
        return CellInfo(**defaults)

    def test_coordinate_present(self):
        result = format_cell_info(self._cell())
        assert "B2" in result

    def test_value_present(self):
        result = format_cell_info(self._cell(value="Hello"))
        assert "Hello" in result

    def test_formula_shown_when_present(self):
        result = format_cell_info(self._cell(formula="=A1+B1"))
        assert "=A1+B1" in result

    def test_formula_absent_when_none(self):
        result = format_cell_info(self._cell(formula=None))
        assert "Formula" not in result

    def test_merged_label_shown(self):
        result = format_cell_info(self._cell(is_merged=True))
        assert "Merged" in result

    def test_merged_label_absent(self):
        result = format_cell_info(self._cell(is_merged=False))
        assert "Merged" not in result

    def test_empty_value_shown(self):
        result = format_cell_info(self._cell(value=None))
        assert "empty" in result


# ---------------------------------------------------------------------------
# format_range_as_table
# ---------------------------------------------------------------------------


class TestFormatRangeAsTable:
    def _table(self, **kwargs):
        defaults = dict(
            headers=["Name", "Value"],
            rows=[["Alice", "10"], ["Bob", "20"]],
            total_rows=2,
            page=1,
            page_size=100,
            has_more=False,
            sheet_name="Data",
            range_ref="A1:B3",
        )
        defaults.update(kwargs)
        return format_range_as_table(**defaults)

    def test_headers_in_output(self):
        result = self._table()
        assert "Name" in result
        assert "Value" in result

    def test_data_rows_present(self):
        result = self._table()
        assert "Alice" in result
        assert "Bob" in result

    def test_range_ref_in_footer(self):
        result = self._table()
        assert "A1:B3" in result

    def test_empty_range_message(self):
        result = self._table(headers=None, rows=[])
        assert "empty" in result.lower()

    def test_pipe_escaped_in_values(self):
        result = self._table(rows=[["A|B", "val"]])
        assert "A\\|B" in result

    def test_pagination_shown_when_more(self):
        result = self._table(total_rows=200, page=1, page_size=50, has_more=True)
        assert "page=2" in result

    def test_pagination_absent_when_done(self):
        result = self._table(has_more=False)
        assert "page=2" not in result

    def test_formula_note_shown_when_requested(self):
        result = self._table(include_formulas=True)
        assert "formulas" in result.lower()


# ---------------------------------------------------------------------------
# format_sheet_charts
# ---------------------------------------------------------------------------


class TestFormatSheetCharts:
    def _result(self, **kwargs) -> SheetChartsResult:
        defaults = dict(
            sheet_name="Sales",
            chart_count=1,
            charts=[
                ChartInfo(
                    index=0,
                    chart_type="BarChart",
                    title="Monthly Revenue",
                    x_axis_title="Month",
                    y_axis_title="USD",
                    series=[
                        ChartSeriesInfo(
                            name="Revenue",
                            values_range="Sales!$B$2:$B$4",
                            categories_range="Sales!$A$2:$A$4",
                            values_table_ref=ChartSeriesTableRef(
                                table_name="SalesTable",
                                columns=["Revenue"],
                            ),
                        ),
                    ],
                    legend=True,
                )
            ],
            file_too_large=False,
        )
        defaults.update(kwargs)
        return SheetChartsResult(**defaults)

    def test_contains_chart_type_and_title(self):
        result = format_sheet_charts(self._result())
        assert "BarChart" in result
        assert "Monthly Revenue" in result

    def test_axis_titles_shown(self):
        result = format_sheet_charts(self._result())
        assert "Month" in result
        assert "USD" in result

    def test_series_table_shown(self):
        result = format_sheet_charts(self._result())
        assert "SalesTable" in result
        assert "Revenue" in result

    def test_no_charts_message(self):
        r = self._result(chart_count=0, charts=[])
        result = format_sheet_charts(r)
        assert "No charts found" in result

    def test_file_too_large_message(self):
        r = self._result(chart_count=0, charts=[], file_too_large=True)
        result = format_sheet_charts(r)
        assert "5 MB" in result
        assert "skipped" in result

    def test_untitled_chart_label(self):
        r = self._result(
            charts=[
                ChartInfo(
                    index=0,
                    chart_type="LineChart",
                    title=None,
                    series=[],
                    legend=False,
                )
            ]
        )
        result = format_sheet_charts(r)
        assert "(untitled)" in result

    def test_missing_axis_titles_omitted(self):
        r = self._result(
            charts=[
                ChartInfo(
                    index=0,
                    chart_type="PieChart",
                    title="Split",
                    series=[],
                    legend=True,
                )
            ]
        )
        result = format_sheet_charts(r)
        assert "X-axis" not in result
        assert "Y-axis" not in result
