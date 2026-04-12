"""Core read operations on Excel worksheets using openpyxl."""

from __future__ import annotations

import re

from openpyxl import load_workbook as _load_workbook
from openpyxl.utils import get_column_letter, range_boundaries

from .formula_parser import extract_functions, normalize_formula, parse_formula
from .types import (
    AutoFilterInfo,
    CellFormulaInfo,
    CellInfo,
    ColumnSummary,
    FilterColumnInfo,
    FormulaEntry,
    FormulaPattern,
    NamedRangeInfo,
    ReferenceInfo,
    SearchResult,
    SheetInfo,
    SheetInspection,
)
from .workbook_manager import WorkbookEntry


def get_sheet_info(entry: WorkbookEntry, sheet_name: str) -> SheetInfo:
    """Get basic info about a sheet."""
    ws = _get_sheet(entry.formula_wb, sheet_name)
    max_row = ws.max_row or 0
    max_col = ws.max_column or 0
    if max_row and max_col:
        dims = f"A1:{get_column_letter(max_col)}{max_row}"
    else:
        dims = "A1"
    return SheetInfo(
        name=sheet_name,
        dimensions=dims,
        row_count=max_row,
        col_count=max_col,
    )


def get_all_sheets_info(entry: WorkbookEntry) -> list[SheetInfo]:
    """Get info for all sheets in a workbook."""
    return [get_sheet_info(entry, name) for name in entry.sheet_names]


def get_named_ranges(entry: WorkbookEntry) -> list[NamedRangeInfo]:
    """Extract named ranges from a workbook."""
    result = []
    for name, defn in entry.formula_wb.defined_names.items():
        try:
            destinations = list(defn.destinations)
            for sheet_title, cell_range in destinations:
                result.append(
                    NamedRangeInfo(
                        name=name,
                        sheet=sheet_title,
                        cell_range=cell_range,
                    )
                )
        except Exception:
            # Some defined names (e.g. print areas) may not resolve
            result.append(
                NamedRangeInfo(name=name, sheet=None, cell_range=str(defn.value))
            )
    return result


def read_cell(entry: WorkbookEntry, sheet_name: str, cell_ref: str) -> CellInfo:
    """Read complete info about a single cell."""
    ws_formula = _get_sheet(entry.formula_wb, sheet_name)
    ws_value = _get_sheet(entry.value_wb, sheet_name)

    f_cell = ws_formula[cell_ref]
    v_cell = ws_value[cell_ref]

    raw_formula = f_cell.value
    raw_value = v_cell.value

    formula = None
    value = None

    if isinstance(raw_formula, str) and raw_formula.startswith("="):
        formula = raw_formula
        value = _to_str(raw_value)
    else:
        value = _to_str(raw_formula)

    return CellInfo(
        coordinate=cell_ref.upper(),
        sheet_name=sheet_name,
        value=value,
        formula=formula,
        data_type=_cell_type_label(f_cell.data_type),
        number_format=getattr(f_cell, "number_format", None),
    )


def read_range(
    entry: WorkbookEntry,
    sheet_name: str,
    range_ref: str,
    include_formulas: bool = False,
    page: int = 1,
    page_size: int = 50,
) -> tuple[list[str] | None, list[list[str]], int, bool]:
    """Read a rectangular range of cells with pagination.

    Returns: (headers, rows, total_rows, has_more)
    Headers are the first row if they appear to be strings.
    """
    ws_formula = _get_sheet(entry.formula_wb, sheet_name)
    ws_value = _get_sheet(entry.value_wb, sheet_name)

    min_col, min_row, max_col, max_row = range_boundaries(range_ref)

    total_rows = max_row - min_row + 1

    headers = None
    data_start_row = min_row
    first_row_cells = []
    for col in range(min_col, max_col + 1):
        cell = ws_value.cell(row=min_row, column=col)
        first_row_cells.append(cell.value)

    if all(isinstance(v, str) and v.strip() for v in first_row_cells if v is not None):
        headers = [_to_str(v) for v in first_row_cells]
        data_start_row = min_row + 1
        total_rows -= 1

    start_row = data_start_row + (page - 1) * page_size
    end_row = min(start_row + page_size - 1, max_row)
    has_more = end_row < max_row

    rows: list[list[str]] = []
    for row_idx in range(start_row, end_row + 1):
        row_data: list[str] = []
        for col_idx in range(min_col, max_col + 1):
            f_cell = ws_formula.cell(row=row_idx, column=col_idx)
            v_cell = ws_value.cell(row=row_idx, column=col_idx)

            raw_formula = f_cell.value
            raw_value = v_cell.value

            if (
                include_formulas
                and isinstance(raw_formula, str)
                and raw_formula.startswith("=")
            ):
                display = f"{_to_str(raw_value)} [{raw_formula}]"
            else:
                display = _to_str(raw_value if raw_value is not None else raw_formula)

            row_data.append(display)
        rows.append(row_data)

    return headers, rows, total_rows, has_more


def _get_sheet(wb, sheet_name: str):
    """Get a worksheet by name with a clear error message."""
    if sheet_name not in wb.sheetnames:
        available = ", ".join(wb.sheetnames)
        raise ValueError(f"Sheet '{sheet_name}' not found. Available: {available}")
    return wb[sheet_name]


def _to_str(value) -> str:
    """Convert any cell value to a display string."""
    if value is None:
        return ""
    return str(value)


def _cell_type_label(data_type: str) -> str:
    """Convert openpyxl data_type code to readable label."""
    labels = {
        "s": "string",
        "n": "number",
        "f": "formula",
        "d": "date",
        "b": "boolean",
        "e": "error",
    }
    return labels.get(data_type, data_type)


def inspect_sheet(
    entry: WorkbookEntry,
    sheet_name: str,
    sample_rows: int = 5,
    max_unique_values: int = 50,
    include_filters: bool = True,
) -> SheetInspection:
    """Inspect a sheet: headers, column types, samples, auto-filters, merged cells.

    Auto-filter and merged cell detection requires a normal-mode reload which can be
    slow for large files (>5 MB). Set include_filters=False to skip this step.
    """
    ws_formula = _get_sheet(entry.formula_wb, sheet_name)
    ws_value = _get_sheet(entry.value_wb, sheet_name)

    max_row = ws_value.max_row or 0
    max_col = ws_value.max_column or 0
    if max_row and max_col:
        dims = f"A1:{get_column_letter(max_col)}{max_row}"
    else:
        dims = "A1"

    header_row = _detect_header_row(ws_value, max_col, max_check_rows=10)

    preamble: list[str] | None = None
    if header_row and header_row > 1:
        preamble_lines: list[str] = []
        for row_idx in range(1, header_row):
            row_vals: list[str] = []
            for col_idx in range(
                1, min(max_col + 1, 10)
            ):  # cap at 10 cols for preamble
                cell = ws_value.cell(row=row_idx, column=col_idx)
                if cell.value is not None:
                    row_vals.append(_to_str(cell.value))
            line = " | ".join(row_vals).strip()
            if line:
                preamble_lines.append(line)
        if preamble_lines:
            preamble = preamble_lines

    # Build column summaries by iterating rows (much faster in read_only mode)
    # We sample up to SCAN_ROWS rows for type inference, samples, and formula detection.
    SCAN_ROWS = 200
    data_start = (header_row + 1) if header_row else 1

    headers_map: dict[int, str | None] = {}
    if header_row:
        for col_idx in range(1, max_col + 1):
            h_cell = ws_value.cell(row=header_row, column=col_idx)
            headers_map[col_idx] = (
                _to_str(h_cell.value) if h_cell.value is not None else None
            )

    # Per-column accumulators
    col_non_empty: dict[int, int] = {i: 0 for i in range(1, max_col + 1)}
    col_types: dict[int, dict[str, int]] = {i: {} for i in range(1, max_col + 1)}
    col_samples: dict[int, list[str]] = {i: [] for i in range(1, max_col + 1)}
    col_has_formula: dict[int, bool] = {i: False for i in range(1, max_col + 1)}
    col_formula_sample: dict[int, str | None] = {i: None for i in range(1, max_col + 1)}

    # Row-based scan on value workbook (fast in read_only mode)
    scan_end = min(data_start + SCAN_ROWS, max_row + 1)
    for row_v in ws_value.iter_rows(
        min_row=data_start, max_row=scan_end - 1, min_col=1, max_col=max_col
    ):
        for cell in row_v:
            if not hasattr(cell, "column") or cell.value is None:
                continue
            ci = cell.column
            col_non_empty[ci] += 1
            t = type(cell.value).__name__
            col_types[ci][t] = col_types[ci].get(t, 0) + 1
            if len(col_samples[ci]) < sample_rows:
                s = _to_str(cell.value)
                if s not in col_samples[ci]:
                    col_samples[ci].append(s)

    # Row-based scan on formula workbook (detect formulas)
    for row_f in ws_formula.iter_rows(
        min_row=data_start, max_row=scan_end - 1, min_col=1, max_col=max_col
    ):
        for cell in row_f:
            if not hasattr(cell, "column"):
                continue
            ci = cell.column
            if (
                not col_has_formula[ci]
                and isinstance(cell.value, str)
                and cell.value.startswith("=")
            ):
                col_has_formula[ci] = True
                col_formula_sample[ci] = cell.value

    # Extrapolate non_empty count for large sheets
    scanned_rows = scan_end - data_start
    total_data_rows = max_row - data_start + 1
    scale = total_data_rows / scanned_rows if scanned_rows > 0 else 1

    columns: list[ColumnSummary] = []
    for col_idx in range(1, max_col + 1):
        header = headers_map.get(col_idx)
        non_empty = col_non_empty[col_idx]

        # Skip entirely empty columns (no header, no data in sample)
        if non_empty == 0 and header is None:
            continue

        # Extrapolate count if we only sampled a portion
        estimated_non_empty = (
            round(non_empty * scale) if scanned_rows < total_data_rows else non_empty
        )

        types_seen = col_types[col_idx]
        inferred_type = max(types_seen, key=types_seen.get) if types_seen else "empty"

        columns.append(
            ColumnSummary(
                letter=get_column_letter(col_idx),
                header=header,
                inferred_type=inferred_type,
                non_empty_count=estimated_non_empty,
                sample_values=col_samples[col_idx],
                has_formulas=col_has_formula[col_idx],
                formula_sample=col_formula_sample[col_idx],
            )
        )

    # Auto-filters and merged cells (requires normal mode reload — skip for large files)
    auto_filter = None
    merged_count = 0
    merged_regions = None
    MAX_SIZE_FOR_NORMAL_KB = 5000  # 5 MB threshold
    should_reload = include_filters and entry.file_size_kb <= MAX_SIZE_FOR_NORMAL_KB

    if should_reload:
        try:
            normal_wb = _load_workbook(
                str(entry.path), read_only=False, data_only=False
            )
            normal_ws = normal_wb[sheet_name]

            af = normal_ws.auto_filter
            if af and af.ref:
                filter_cols: list[FilterColumnInfo] = []
                for fc in af.filterColumn:
                    fl = get_column_letter(fc.colId + 1)  # colId is 0-based
                    fc_header = None
                    if header_row:
                        h = normal_ws.cell(row=header_row, column=fc.colId + 1).value
                        fc_header = _to_str(h) if h is not None else None

                    criteria: list[str] = []
                    if fc.filters:
                        criteria = (
                            [str(v) for v in fc.filters.filter]
                            if fc.filters.filter
                            else []
                        )

                    # Unique values from column data (sampled from value_wb)
                    unique_vals: set[str] = set()
                    for row_v in ws_value.iter_rows(
                        min_row=data_start,
                        max_row=max_row,
                        min_col=fc.colId + 1,
                        max_col=fc.colId + 1,
                    ):
                        for cell in row_v:
                            if hasattr(cell, "value") and cell.value is not None:
                                unique_vals.add(_to_str(cell.value))

                    unique_count = len(unique_vals)
                    unique_list = (
                        sorted(unique_vals)[:max_unique_values]
                        if unique_count <= max_unique_values
                        else None
                    )

                    filter_cols.append(
                        FilterColumnInfo(
                            col_index=fc.colId,
                            col_letter=fl,
                            header=fc_header,
                            active_criteria=criteria,
                            unique_values=unique_list,
                            unique_count=unique_count,
                        )
                    )

                auto_filter = AutoFilterInfo(
                    range_ref=af.ref,
                    columns=filter_cols,
                )

            merged = normal_ws.merged_cells.ranges
            merged_count = len(merged)
            if merged_count > 0 and merged_count <= 50:
                merged_regions = [str(r) for r in merged]

            normal_wb.close()
        except Exception:
            pass  # Graceful fallback if normal mode fails

    return SheetInspection(
        name=sheet_name,
        dimensions=dims,
        row_count=max_row,
        col_count=max_col,
        header_row=header_row,
        preamble=preamble,
        columns=columns,
        auto_filter=auto_filter,
        merged_cell_count=merged_count,
        merged_regions=merged_regions,
    )


def search_values(
    entry: WorkbookEntry,
    query: str,
    sheet_name: str | None = None,
    match_type: str = "contains",
    max_results: int = 50,
) -> list[SearchResult]:
    """Search for cells matching a value."""
    results: list[SearchResult] = []
    sheets = [sheet_name] if sheet_name else entry.sheet_names

    for sname in sheets:
        ws = _get_sheet(entry.value_wb, sname)
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is None:
                    continue
                cell_str = _to_str(cell.value)
                if _matches(cell_str, query, match_type):
                    results.append(
                        SearchResult(
                            sheet=sname,
                            cell=cell.coordinate,
                            value=cell_str,
                        )
                    )
                    if len(results) >= max_results:
                        return results
    return results


def search_formulas(
    entry: WorkbookEntry,
    pattern: str,
    sheet_name: str | None = None,
    max_results: int = 50,
) -> list[SearchResult]:
    """Search for cells whose formula matches a pattern (regex)."""
    results: list[SearchResult] = []
    sheets = [sheet_name] if sheet_name else entry.sheet_names
    regex = re.compile(pattern, re.IGNORECASE)

    for sname in sheets:
        ws_formula = _get_sheet(entry.formula_wb, sname)
        ws_value = _get_sheet(entry.value_wb, sname)
        for row in ws_formula.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    if regex.search(cell.value):
                        v_cell = ws_value[cell.coordinate]
                        results.append(
                            SearchResult(
                                sheet=sname,
                                cell=cell.coordinate,
                                value=f"{_to_str(v_cell.value)} [{cell.value}]",
                            )
                        )
                        if len(results) >= max_results:
                            return results
    return results


def read_named_range(
    entry: WorkbookEntry,
    name: str,
    include_formulas: bool = False,
    page: int = 1,
    page_size: int = 50,
) -> tuple[str, str, list[str] | None, list[list[str]], int, bool]:
    """Resolve a named range and read its data.

    Returns: (sheet_name, range_ref, headers, rows, total_rows, has_more)
    """
    defn = entry.formula_wb.defined_names.get(name)
    if defn is None:
        available = ", ".join(entry.formula_wb.defined_names.keys())
        raise ValueError(f"Named range '{name}' not found. Available: {available}")

    destinations = list(defn.destinations)
    if not destinations:
        raise ValueError(f"Named range '{name}' has no destinations.")

    sheet_title, cell_range = destinations[0]
    headers, rows, total_rows, has_more = read_range(
        entry, sheet_title, cell_range, include_formulas, page, page_size
    )
    return sheet_title, cell_range, headers, rows, total_rows, has_more


def _detect_header_row(ws, max_col: int, max_check_rows: int = 10) -> int | None:
    """Find the header row: first row where >= 60% of cells are non-empty strings."""
    max_row = ws.max_row or 0
    for row_idx in range(1, min(max_check_rows + 1, max_row + 1)):
        string_count = 0
        non_empty = 0
        for col_idx in range(1, max_col + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            if cell.value is not None:
                non_empty += 1
                if isinstance(cell.value, str) and cell.value.strip():
                    string_count += 1
        if (
            non_empty > 0
            and string_count / max(non_empty, 1) >= 0.6
            and string_count >= 2
        ):
            return row_idx
    return None


def _matches(cell_str: str, query: str, match_type: str) -> bool:
    """Check if a cell value matches the query."""
    if match_type == "exact":
        return cell_str.lower() == query.lower()
    elif match_type == "regex":
        return bool(re.search(query, cell_str, re.IGNORECASE))
    else:  # contains
        return query.lower() in cell_str.lower()


def get_cell_formula(
    entry: WorkbookEntry,
    sheet_name: str,
    cell_ref: str,
) -> CellFormulaInfo:
    """Get detailed formula info for a single cell."""
    ws_formula = _get_sheet(entry.formula_wb, sheet_name)
    ws_value = _get_sheet(entry.value_wb, sheet_name)

    f_cell = ws_formula[cell_ref]
    v_cell = ws_value[cell_ref]

    raw = f_cell.value
    if not isinstance(raw, str) or not raw.startswith("="):
        raise ValueError(
            f"Cell {sheet_name}!{cell_ref} does not contain a formula. Value: {raw}"
        )

    refs = parse_formula(raw, source_sheet=sheet_name)
    funcs = extract_functions(raw)

    return CellFormulaInfo(
        coordinate=cell_ref.upper(),
        sheet_name=sheet_name,
        formula=raw,
        cached_value=_to_str(v_cell.value) if v_cell.value is not None else None,
        functions_used=funcs,
        references=[
            ReferenceInfo(
                ref_type=r.ref_type,
                file_name=r.file_name,
                sheet_name=r.sheet_name,
                cell_range=r.cell_range,
                raw=r.raw,
            )
            for r in refs
        ],
    )


def find_formulas_in_range(
    entry: WorkbookEntry,
    sheet_name: str,
    range_ref: str | None = None,
    page: int = 1,
    page_size: int = 50,
) -> tuple[list[FormulaEntry], int, bool]:
    """Find all formula cells in a range or entire sheet.

    Returns: (entries, total_count, has_more)
    """
    ws_formula = _get_sheet(entry.formula_wb, sheet_name)
    ws_value = _get_sheet(entry.value_wb, sheet_name)

    if range_ref:
        min_col, min_row, max_col, max_row = range_boundaries(range_ref)
    else:
        min_col, min_row = 1, 1
        max_col = ws_formula.max_column or 1
        max_row = ws_formula.max_row or 1

    all_formulas: list[FormulaEntry] = []

    for row in ws_formula.iter_rows(
        min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col
    ):
        for cell in row:
            if (
                not hasattr(cell, "column")
                or not isinstance(cell.value, str)
                or not cell.value.startswith("=")
            ):
                continue
            coord = cell.coordinate
            v_cell = ws_value[coord]
            refs = parse_formula(cell.value)
            all_formulas.append(
                FormulaEntry(
                    cell=coord,
                    formula=cell.value,
                    cached_value=_to_str(v_cell.value)
                    if v_cell.value is not None
                    else None,
                    reference_count=len(refs),
                )
            )

    total = len(all_formulas)
    start = (page - 1) * page_size
    end = start + page_size
    has_more = end < total

    return all_formulas[start:end], total, has_more


def get_formula_patterns(
    entry: WorkbookEntry,
    sheet_name: str,
) -> list[FormulaPattern]:
    """Detect repeating formula patterns in a sheet.

    Normalizes formulas by replacing row numbers with {r} and groups identical patterns.
    Helps understand what each column "does" without reading every formula.
    """
    ws_formula = _get_sheet(entry.formula_wb, sheet_name)
    max_row = ws_formula.max_row or 0
    max_col = ws_formula.max_column or 0

    # Collect: pattern → {columns, rows, sample, count}
    patterns: dict[str, dict] = {}

    for row in ws_formula.iter_rows(
        min_row=1, max_row=max_row, min_col=1, max_col=max_col
    ):
        for cell in row:
            if (
                not hasattr(cell, "row")
                or not isinstance(cell.value, str)
                or not cell.value.startswith("=")
            ):
                continue

            normalized = normalize_formula(cell.value, cell.row)
            col_letter = get_column_letter(cell.column)

            if normalized not in patterns:
                patterns[normalized] = {
                    "columns": set(),
                    "rows": [],
                    "sample": cell.value,
                    "count": 0,
                }

            p = patterns[normalized]
            p["columns"].add(col_letter)
            p["rows"].append(cell.row)
            p["count"] += 1

    result: list[FormulaPattern] = []
    for pattern_str, data in sorted(patterns.items(), key=lambda x: -x[1]["count"]):
        if data["count"] < 2:
            continue  # Skip unique formulas

        rows = sorted(data["rows"])
        funcs = extract_functions(data["sample"])
        cols = sorted(data["columns"])

        result.append(
            FormulaPattern(
                pattern=pattern_str,
                count=data["count"],
                columns=cols,
                row_range=f"{rows[0]}-{rows[-1]}",
                sample_formula=data["sample"],
                functions_used=funcs,
            )
        )

    return result
