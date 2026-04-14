"""Read charts from Excel worksheets (requires normal-mode reload)."""

from __future__ import annotations

import re

from openpyxl import load_workbook as _load_workbook
from openpyxl.utils import range_boundaries

from .types import (
    ChartInfo,
    ChartSeriesInfo,
    ChartSeriesTableRef,
    SheetChartsResult,
)
from .workbook_manager import WorkbookEntry

MAX_SIZE_FOR_NORMAL_KB = 5000  # 5 MB — same threshold as inspect_sheet


def get_sheet_charts(entry: WorkbookEntry, sheet_name: str) -> SheetChartsResult:
    """Extract all charts from a worksheet.

    Opens the file in normal mode (not read_only) because openpyxl
    cannot access charts in read_only mode. Skipped for files > 5 MB.
    """
    if sheet_name not in entry.sheet_names:
        available = ", ".join(entry.sheet_names)
        raise ValueError(
            f"Sheet '{sheet_name}' not found. Available sheets: {available}"
        )

    if entry.file_size_kb > MAX_SIZE_FOR_NORMAL_KB:
        return SheetChartsResult(
            sheet_name=sheet_name,
            chart_count=0,
            charts=[],
            file_too_large=True,
        )

    normal_wb = _load_workbook(str(entry.path), read_only=False, data_only=False)
    try:
        normal_ws = normal_wb[sheet_name]

        # Build table lookup for cross-referencing
        tables: list[tuple[str, int, int, int, int, list[str]]] = []
        for tname in normal_ws.tables:
            table = normal_ws.tables[tname]
            min_col, min_row, max_col, max_row = range_boundaries(table.ref)
            col_names = (
                [c.name for c in table.tableColumns] if table.tableColumns else []
            )
            tables.append(
                (table.displayName, min_col, min_row, max_col, max_row, col_names)
            )

        charts: list[ChartInfo] = []
        for idx, chart in enumerate(normal_ws._charts):
            series_list: list[ChartSeriesInfo] = []
            for ser in chart.series:
                name = _series_name(ser)
                values_range = _extract_ref(ser, "val") or _extract_ref(ser, "yVal")
                categories_range = _extract_ref(ser, "cat") or _extract_ref(ser, "xVal")

                series_list.append(
                    ChartSeriesInfo(
                        name=name,
                        values_range=values_range,
                        categories_range=categories_range,
                        values_table_ref=_match_table(values_range, tables),
                        categories_table_ref=_match_table(categories_range, tables),
                    )
                )

            charts.append(
                ChartInfo(
                    index=idx,
                    chart_type=type(chart).__name__,
                    title=_title_text(chart.title),
                    x_axis_title=_axis_title_text(chart, "x_axis"),
                    y_axis_title=_axis_title_text(chart, "y_axis"),
                    series=series_list,
                    legend=chart.legend is not None,
                )
            )

        return SheetChartsResult(
            sheet_name=sheet_name,
            chart_count=len(charts),
            charts=charts,
        )
    finally:
        normal_wb.close()


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

_RANGE_RE = re.compile(
    r"^(?:'?([^'!]+)'?!)?\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$"
)


def _title_text(title_obj: object) -> str | None:
    """Extract plain text from an openpyxl Title object."""
    if title_obj is None:
        return None
    # Title.tx.rich.paragraphs[*].r[*].t
    tx = getattr(title_obj, "tx", None)
    if tx is None:
        return None
    rich = getattr(tx, "rich", None)
    if rich is None:
        return None
    parts: list[str] = []
    for para in getattr(rich, "paragraphs", []):
        for run in getattr(para, "r", []):
            t = getattr(run, "t", None)
            if t:
                parts.append(str(t))
    return " ".join(parts) if parts else None


def _axis_title_text(chart: object, axis_attr: str) -> str | None:
    """Safely extract axis title text. PieChart has no axes."""
    axis = getattr(chart, axis_attr, None)
    if axis is None:
        return None
    title_obj = getattr(axis, "title", None)
    return _title_text(title_obj)


def _series_name(ser: object) -> str | None:
    """Extract series display name from SeriesLabel."""
    tx = getattr(ser, "tx", None)
    if tx is None:
        return None
    # Prefer cell reference formula
    str_ref = getattr(tx, "strRef", None)
    if str_ref and getattr(str_ref, "f", None):
        return str(str_ref.f)
    # Inline value
    v = getattr(tx, "v", None)
    if v is not None:
        return str(v)
    return None


def _extract_ref(ser: object, attr: str) -> str | None:
    """Extract the range formula from a series data attribute.

    Handles both numRef and strRef inside the data source object.
    """
    data_src = getattr(ser, attr, None)
    if data_src is None:
        return None
    for ref_attr in ("numRef", "strRef"):
        ref = getattr(data_src, ref_attr, None)
        if ref and getattr(ref, "f", None):
            return str(ref.f)
    return None


def _match_table(
    range_ref: str | None,
    tables: list[tuple[str, int, int, int, int, list[str]]],
) -> ChartSeriesTableRef | None:
    """Check if a range reference falls within any Excel Table."""
    if not range_ref or not tables:
        return None

    m = _RANGE_RE.match(range_ref)
    if not m:
        return None

    col_start_str = m.group(2)
    row_start = int(m.group(3))
    col_end_str = m.group(4) or col_start_str
    row_end = int(m.group(5) or m.group(3))

    from openpyxl.utils import column_index_from_string

    col_start = column_index_from_string(col_start_str)
    col_end = column_index_from_string(col_end_str)

    for (
        tbl_name,
        tbl_min_col,
        tbl_min_row,
        tbl_max_col,
        tbl_max_row,
        col_names,
    ) in tables:
        if (
            col_start >= tbl_min_col
            and col_end <= tbl_max_col
            and row_start >= tbl_min_row
            and row_end <= tbl_max_row
        ):
            # Determine which table columns are covered
            matched_cols: list[str] = []
            if col_names:
                for c in range(col_start, col_end + 1):
                    idx = c - tbl_min_col
                    if 0 <= idx < len(col_names):
                        matched_cols.append(col_names[idx])
            return ChartSeriesTableRef(
                table_name=tbl_name,
                columns=matched_cols,
            )

    return None
