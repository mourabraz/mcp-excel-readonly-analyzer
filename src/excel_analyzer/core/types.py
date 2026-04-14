"""Pydantic models for structured tool responses."""

from __future__ import annotations

from pydantic import BaseModel


class SheetInfo(BaseModel):
    name: str
    dimensions: str
    row_count: int
    col_count: int


class NamedRangeInfo(BaseModel):
    name: str
    sheet: str | None
    cell_range: str


class WorkbookInfo(BaseModel):
    alias: str
    file_path: str
    file_size_kb: float
    sheet_count: int
    sheets: list[SheetInfo]
    named_ranges: list[NamedRangeInfo]
    title: str | None = None
    author: str | None = None
    created: str | None = None
    modified: str | None = None


class WorkbookSummary(BaseModel):
    alias: str
    file_path: str
    file_size_kb: float
    sheet_count: int


class CellInfo(BaseModel):
    coordinate: str
    sheet_name: str
    value: str | None
    formula: str | None
    data_type: str
    number_format: str | None
    is_merged: bool = False


class RangeData(BaseModel):
    sheet_name: str
    range_ref: str
    headers: list[str] | None
    rows: list[list[str]]
    total_rows: int
    page: int
    page_size: int
    has_more: bool
    include_formulas: bool = False


# --- Phase 2 types ---


class ColumnSummary(BaseModel):
    letter: str
    header: str | None
    inferred_type: str
    non_empty_count: int
    sample_values: list[str]
    has_formulas: bool = False
    formula_sample: str | None = None


class AutoFilterInfo(BaseModel):
    range_ref: str
    columns: list[FilterColumnInfo]


class FilterColumnInfo(BaseModel):
    col_index: int
    col_letter: str
    header: str | None
    active_criteria: list[str]  # values selected by user
    unique_values: list[str] | None  # None if above threshold
    unique_count: int


class SheetInspection(BaseModel):
    name: str
    dimensions: str
    row_count: int
    col_count: int
    header_row: int | None
    preamble: list[str] | None = (
        None  # Rows above the header (titles, metadata, instructions)
    )
    columns: list[ColumnSummary]
    auto_filter: AutoFilterInfo | None = None
    merged_cell_count: int = 0
    merged_regions: list[str] | None = None


class SearchResult(BaseModel):
    sheet: str
    cell: str
    value: str
    context_row: list[str] | None = None


# --- Phase 3 types ---


class ReferenceInfo(BaseModel):
    ref_type: str  # same_sheet, cross_sheet, cross_file
    file_name: str | None = None
    sheet_name: str | None = None
    cell_range: str
    raw: str


class CellFormulaInfo(BaseModel):
    coordinate: str
    sheet_name: str
    formula: str
    cached_value: str | None
    functions_used: list[str]
    references: list[ReferenceInfo]


class FormulaEntry(BaseModel):
    cell: str
    formula: str
    cached_value: str | None
    reference_count: int


class FormulaPattern(BaseModel):
    pattern: str  # Normalized formula (e.g., =B{r}+C{r})
    count: int
    columns: list[str]  # Which columns (e.g., ["D"])
    row_range: str  # e.g., "2-350"
    sample_formula: str
    functions_used: list[str]


# --- Phase 4 types ---


class DependencyNode(BaseModel):
    alias: str
    sheet: str
    cell: str
    formula: str | None = None


class SheetDependencyEdge(BaseModel):
    source_sheet: str
    target_sheet: str
    formula_count: int


class CrossFileRefInfo(BaseModel):
    source_alias: str
    source_sheet: str
    source_cell: str
    target_file: str
    target_sheet: str | None
    target_range: str


# --- Charts types ---


class ChartSeriesTableRef(BaseModel):
    table_name: str
    columns: list[str]


class ChartSeriesInfo(BaseModel):
    name: str | None
    values_range: str | None
    categories_range: str | None
    values_table_ref: ChartSeriesTableRef | None = None
    categories_table_ref: ChartSeriesTableRef | None = None


class ChartInfo(BaseModel):
    index: int
    chart_type: str  # e.g. "BarChart", "LineChart", "PieChart"
    title: str | None
    x_axis_title: str | None = None
    y_axis_title: str | None = None
    series: list[ChartSeriesInfo]
    legend: bool = False


class SheetChartsResult(BaseModel):
    sheet_name: str
    chart_count: int
    charts: list[ChartInfo]
    file_too_large: bool = False
