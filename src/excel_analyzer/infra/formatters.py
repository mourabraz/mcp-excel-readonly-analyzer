"""Format data into LLM-friendly text output."""

from __future__ import annotations

from ..core.dependency_graph import DataFlowMap
from ..core.types import (
    CellFormulaInfo,
    CellInfo,
    CrossFileRefInfo,
    DependencyNode,
    FormulaEntry,
    FormulaPattern,
    SearchResult,
    SheetChartsResult,
    SheetDependencyEdge,
    SheetInspection,
    WorkbookInfo,
    WorkbookSummary,
)


def format_workbook_info(info: WorkbookInfo) -> str:
    """Format workbook overview as structured text."""
    lines = [
        f"# Workbook: {info.alias}",
        f"**File:** {info.file_path}",
        f"**Size:** {info.file_size_kb} KB",
    ]
    if info.author:
        lines.append(f"**Author:** {info.author}")
    if info.created:
        lines.append(f"**Created:** {info.created}")
    if info.modified:
        lines.append(f"**Modified:** {info.modified}")

    lines.append(f"\n## Sheets ({info.sheet_count})")
    for s in info.sheets:
        lines.append(
            f"- **{s.name}**: {s.dimensions} ({s.row_count} rows x {s.col_count} cols)"
        )

    if info.named_ranges:
        lines.append(f"\n## Named Ranges ({len(info.named_ranges)})")
        for nr in info.named_ranges:
            scope = f"{nr.sheet}!" if nr.sheet else ""
            lines.append(f"- **{nr.name}**: {scope}{nr.cell_range}")

    return "\n".join(lines)


def format_sheet_charts(result: SheetChartsResult) -> str:
    """Format chart inspection results as markdown."""
    if result.file_too_large:
        return (
            f"## Charts in Sheet: {result.sheet_name}\n\n"
            "*Chart inspection skipped — file exceeds the 5 MB threshold "
            "for normal-mode reload. This is required because openpyxl "
            "cannot read charts in read-only mode.*"
        )

    if result.chart_count == 0:
        return f"No charts found in sheet '{result.sheet_name}'."

    lines = [
        f"## Charts in Sheet: {result.sheet_name}",
        f"**Charts found:** {result.chart_count}",
    ]

    for chart in result.charts:
        title_display = f'"{chart.title}"' if chart.title else "(untitled)"
        lines.append(
            f"\n### Chart {chart.index + 1}: {chart.chart_type} — {title_display}"
        )

        if chart.x_axis_title:
            lines.append(f"- **X-axis:** {chart.x_axis_title}")
        if chart.y_axis_title:
            lines.append(f"- **Y-axis:** {chart.y_axis_title}")
        lines.append(f"- **Legend:** {'yes' if chart.legend else 'no'}")

        if chart.series:
            lines.append("")
            lines.append("| # | Series | Values Range | Categories Range | Table |")
            lines.append("| --- | --- | --- | --- | --- |")
            for i, ser in enumerate(chart.series, 1):
                name = ser.name or "(unnamed)"
                vals = ser.values_range or "\u2014"
                cats = ser.categories_range or "\u2014"

                table_parts: list[str] = []
                if ser.values_table_ref:
                    cols = ", ".join(ser.values_table_ref.columns)
                    table_parts.append(f"{ser.values_table_ref.table_name} ({cols})")
                if ser.categories_table_ref and (
                    not ser.values_table_ref
                    or ser.categories_table_ref.table_name
                    != ser.values_table_ref.table_name
                ):
                    cols = ", ".join(ser.categories_table_ref.columns)
                    table_parts.append(
                        f"{ser.categories_table_ref.table_name} ({cols})"
                    )
                table_display = "; ".join(table_parts) if table_parts else "\u2014"

                lines.append(f"| {i} | {name} | {vals} | {cats} | {table_display} |")

    return "\n".join(lines)


def format_workbook_list(summaries: list[WorkbookSummary]) -> str:
    """Format list of open workbooks."""
    if not summaries:
        return "No workbooks are currently open."

    lines = ["# Open Workbooks"]
    for s in summaries:
        lines.append(
            f"- **{s.alias}**: {s.file_path} "
            f"({s.sheet_count} sheets, {s.file_size_kb} KB)"
        )
    return "\n".join(lines)


def format_cell_info(cell: CellInfo) -> str:
    """Format single cell detail."""
    lines = [
        f"## Cell {cell.sheet_name}!{cell.coordinate}",
        f"**Value:** {cell.value or '(empty)'}",
    ]
    if cell.formula:
        lines.append(f"**Formula:** `{cell.formula}`")
    lines.append(f"**Type:** {cell.data_type}")
    if cell.number_format and cell.number_format != "General":
        lines.append(f"**Format:** {cell.number_format}")
    if cell.is_merged:
        lines.append("**Merged:** yes")
    return "\n".join(lines)


def format_range_as_table(
    headers: list[str] | None,
    rows: list[list[str]],
    total_rows: int,
    page: int,
    page_size: int,
    has_more: bool,
    sheet_name: str,
    range_ref: str,
    include_formulas: bool = False,
) -> str:
    """Format range data as a markdown table with pagination info."""
    lines: list[str] = []

    if not rows and not headers:
        return f"Range {sheet_name}!{range_ref} is empty."

    all_rows = ([headers] if headers else []) + rows
    num_cols = max(len(r) for r in all_rows) if all_rows else 0

    if headers:
        lines.append("| " + " | ".join(headers) + " |")
        lines.append("| " + " | ".join(["---"] * num_cols) + " |")

    for row in rows:
        # Pad row if needed
        padded = row + [""] * (num_cols - len(row))
        # Escape pipe chars in cell values
        escaped = [v.replace("|", "\\|") for v in padded]
        lines.append("| " + " | ".join(escaped) + " |")

    footer_parts = [f"\n*Range: {sheet_name}!{range_ref}*"]
    footer_parts.append(f"*Total data rows: {total_rows}*")
    if has_more:
        pages = (total_rows + page_size - 1) // page_size
        footer_parts.append(f"*Page {page} of {pages} (page_size={page_size})*")
        footer_parts.append(f"*Use page={page + 1} to see more*")
    if include_formulas:
        footer_parts.append("*Values with formulas shown as: value [=FORMULA]*")

    lines.append(" | ".join(footer_parts))
    return "\n".join(lines)


def format_sheet_inspection(info: SheetInspection) -> str:
    """Format sheet inspection as structured text."""
    lines = [
        f"## Sheet: {info.name}",
        f"**Dimensions:** {info.dimensions} "
        f"({info.row_count} rows x {info.col_count} cols)",
    ]
    if info.header_row:
        lines.append(f"**Header row:** {info.header_row}")

    if info.preamble:
        lines.append(f"\n### Preamble (rows 1-{info.header_row - 1})")
        for line in info.preamble:
            lines.append(f"- {line}")

    lines.append(f"\n### Columns ({info.col_count})")
    lines.append("| Col | Header | Type | Non-empty | Formulas | Sample values |")
    lines.append("| --- | --- | --- | --- | --- | --- |")
    for c in info.columns:
        header = c.header or "(empty)"
        formulas = ""
        if c.has_formulas and c.formula_sample:
            formulas = f"`{c.formula_sample}`"
        elif c.has_formulas:
            formulas = "yes"
        samples = ", ".join(c.sample_values[:3]) if c.sample_values else "(empty)"
        # Truncate long samples
        if len(samples) > 60:
            samples = samples[:57] + "..."
        row = f"| {c.letter} | {header} | {c.inferred_type} "
        row += f"| {c.non_empty_count} | {formulas} | {samples} |"
        lines.append(row)

    if info.auto_filter:
        af = info.auto_filter
        lines.append("\n### Auto-Filter")
        lines.append(f"**Range:** {af.range_ref}")
        if af.columns:
            for fc in af.columns:
                header_label = f" ({fc.header})" if fc.header else ""
                lines.append(f"\n**Column {fc.col_letter}{header_label}:**")
                if fc.active_criteria:
                    joined = ", ".join(fc.active_criteria)
                    lines.append(
                        f"- Active criteria ({len(fc.active_criteria)}): {joined}"
                    )
                else:
                    lines.append("- No active criteria")
                if fc.unique_values is not None:
                    joined_u = ", ".join(fc.unique_values)
                    lines.append(f"- Unique values ({fc.unique_count}): {joined_u}")
                else:
                    lines.append(
                        f"- Unique values: {fc.unique_count} (too many to list)"
                    )
        else:
            lines.append("*(filter enabled, no columns with active criteria)*")

    if info.merged_cell_count > 0:
        lines.append(f"\n### Merged Cells ({info.merged_cell_count})")
        if info.merged_regions:
            lines.append(", ".join(info.merged_regions))
        else:
            lines.append(
                f"*{info.merged_cell_count} merged regions "
                "(too many to list individually)*"
            )

    return "\n".join(lines)


def format_search_results(
    results: list[SearchResult], query: str, search_type: str
) -> str:
    """Format search results."""
    if not results:
        return f"No results found for {search_type} search: '{query}'"

    lines = [f"## Search: '{query}' ({search_type})", f"**Results:** {len(results)}"]

    # Group by sheet
    by_sheet: dict[str, list[SearchResult]] = {}
    for r in results:
        by_sheet.setdefault(r.sheet, []).append(r)

    for sheet, items in by_sheet.items():
        lines.append(f"\n### {sheet}")
        for item in items:
            value = item.value
            if len(value) > 80:
                value = value[:77] + "..."
            lines.append(f"- **{item.cell}**: {value}")

    if len(results) == 50:
        lines.append(
            "\n*Results capped at 50. Narrow your search or specify a sheet_name.*"
        )

    return "\n".join(lines)


def format_cell_formula(info: CellFormulaInfo) -> str:
    """Format detailed formula analysis for a single cell."""
    lines = [
        f"## Formula: {info.sheet_name}!{info.coordinate}",
        f"**Formula:** `{info.formula}`",
        f"**Cached value:** {info.cached_value or '(not calculated)'}",
    ]
    if info.functions_used:
        lines.append(f"**Functions:** {', '.join(info.functions_used)}")

    if info.references:
        lines.append(f"\n### References ({len(info.references)})")
        for ref in info.references:
            if ref.ref_type == "cross_file":
                lines.append(
                    f"- `{ref.raw}` → "
                    f"**[{ref.file_name}]** {ref.sheet_name}!{ref.cell_range}"
                )
            elif ref.ref_type == "cross_sheet":
                lines.append(f"- `{ref.raw}` → **{ref.sheet_name}**!{ref.cell_range}")
            else:
                lines.append(f"- `{ref.raw}` → {ref.cell_range}")
    else:
        lines.append("\n*No cell references (constant formula)*")

    return "\n".join(lines)


def format_formulas_list(
    entries: list[FormulaEntry],
    total: int,
    page: int,
    page_size: int,
    has_more: bool,
    sheet_name: str,
    range_ref: str | None,
) -> str:
    """Format a list of formulas found in a range."""
    if not entries:
        scope = f"{sheet_name}!{range_ref}" if range_ref else sheet_name
        return f"No formulas found in {scope}."

    scope = f"{sheet_name}!{range_ref}" if range_ref else sheet_name
    lines = [
        f"## Formulas in {scope}",
        f"**Total:** {total} formula cells",
        "",
        "| Cell | Formula | Cached Value | Refs |",
        "| --- | --- | --- | --- |",
    ]

    for e in entries:
        formula = e.formula
        if len(formula) > 60:
            formula = formula[:57] + "..."
        cached = e.cached_value or ""
        if len(cached) > 30:
            cached = cached[:27] + "..."
        lines.append(f"| {e.cell} | `{formula}` | {cached} | {e.reference_count} |")

    if has_more:
        pages = (total + page_size - 1) // page_size
        lines.append(
            f"\n*Page {page} of {pages} (page_size={page_size}). "
            f"Use page={page + 1} to see more.*"
        )

    return "\n".join(lines)


def format_formula_patterns(patterns: list[FormulaPattern], sheet_name: str) -> str:
    """Format detected formula patterns."""
    if not patterns:
        return f"No repeating formula patterns found in {sheet_name}."

    total_formulas = sum(p.count for p in patterns)
    lines = [
        f"## Formula Patterns in {sheet_name}",
        f"**Patterns found:** {len(patterns)} "
        f"(covering {total_formulas} formula cells)",
    ]

    for i, p in enumerate(patterns, 1):
        cols = ", ".join(p.columns)
        funcs = ", ".join(p.functions_used) if p.functions_used else "(operators only)"
        lines.append(f"\n### Pattern {i}: `{p.pattern}`")
        lines.append(
            f"- **Used in:** {p.count} cells, column(s) {cols}, rows {p.row_range}"
        )
        lines.append(f"- **Functions:** {funcs}")
        lines.append(f"- **Example:** `{p.sample_formula}`")

    return "\n".join(lines)


def format_dependency_tree(
    cell_label: str,
    levels: list[list[DependencyNode]],
    direction: str,
) -> str:
    """Format a dependency tree (precedents or dependents)."""
    if not levels:
        return f"No {direction} found for {cell_label}."

    total = sum(len(level) for level in levels)
    lines = [
        f"## {direction.title()} of {cell_label}",
        f"**Total:** {total} cells across {len(levels)} depth level(s)",
    ]

    for depth, level in enumerate(levels, 1):
        lines.append(f"\n### Depth {depth} ({len(level)} cells)")
        for node in level:
            loc = f"{node.sheet}!{node.cell}"
            if node.formula:
                formula = node.formula
                if len(formula) > 60:
                    formula = formula[:57] + "..."
                lines.append(f"- **{loc}**: `{formula}`")
            else:
                lines.append(f"- **{loc}**")

    return "\n".join(lines)


def format_sheet_dependencies(edges: list[SheetDependencyEdge], alias: str) -> str:
    """Format sheet-to-sheet dependency graph."""
    if not edges:
        return f"No cross-sheet dependencies found in '{alias}'."

    lines = [
        f"## Sheet Dependencies in '{alias}'",
        f"**Edges:** {len(edges)} cross-sheet connections",
        "",
        "| Source Sheet | → | Target Sheet | Formulas |",
        "| --- | --- | --- | --- |",
    ]

    for e in sorted(edges, key=lambda x: -x.formula_count):
        lines.append(f"| {e.source_sheet} | → | {e.target_sheet} | {e.formula_count} |")

    return "\n".join(lines)


def format_cross_file_references(refs: list[CrossFileRefInfo]) -> str:
    """Format cross-file references as a grouped summary."""
    if not refs:
        return "No cross-file references found in open workbooks."

    lines = [
        "## Cross-File References",
        f"**Total:** {len(refs)} references",
    ]

    # Group by (source_alias, source_sheet, target_file, target_sheet, target_range)
    groups: dict[tuple, list[str]] = {}
    for r in refs:
        key = (
            r.source_alias,
            r.source_sheet,
            r.target_file,
            r.target_sheet or "(unknown)",
            r.target_range,
        )
        groups.setdefault(key, []).append(r.source_cell)

    lines.append("")
    lines.append(
        "| Source | Column(s) | Cells | → | Target File | Target Sheet | Target Range |"
    )
    lines.append("| --- | --- | --- | --- | --- | --- | --- |")

    for (alias, sheet, tfile, tsheet, trange), cells in sorted(
        groups.items(), key=lambda x: -len(x[1])
    ):
        # Summarize cells as column letters + count
        col_letters: set[str] = set()
        for c in cells:
            col_letters.add("".join(ch for ch in c if ch.isalpha()))
        cols = ", ".join(sorted(col_letters))
        lines.append(
            f"| {alias}/{sheet} | {cols} | {len(cells)} | → "
            f"| {tfile} | {tsheet} | {trange} |"
        )

    by_file: dict[str, int] = {}
    for r in refs:
        by_file[r.target_file] = by_file.get(r.target_file, 0) + 1

    if len(by_file) >= 1:
        lines.append("\n### Summary by target file")
        for fname, count in sorted(by_file.items(), key=lambda x: -x[1]):
            lines.append(f"- **{fname}**: {count} references")

    return "\n".join(lines)


def format_data_flow_map(flow: DataFlowMap) -> str:
    """Format the data flow map as a structured narrative."""
    total_sheets = (
        len(flow.input_sheets)
        + len(flow.processing_sheets)
        + len(flow.output_sheets)
        + len(flow.isolated_sheets)
    )
    lines = [
        "# Data Flow Map",
        f"**Total sheets:** {total_sheets}",
    ]

    if flow.input_sheets:
        lines.append(f"\n## Input Sheets ({len(flow.input_sheets)})")
        lines.append(
            "*Data sources — referenced by others but do not reference other sheets*"
        )
        for s in flow.input_sheets:
            lines.append(
                f"\n- **{s.name}** "
                f"({s.row_count} rows x {s.col_count} cols, {s.formula_count} formulas)"
            )
            lines.append(f"  Referenced by: {', '.join(s.referenced_by)}")

    if flow.processing_sheets:
        lines.append(f"\n## Processing Sheets ({len(flow.processing_sheets)})")
        lines.append(
            "*Transformation logic — both reference and are referenced by other sheets*"
        )
        for s in flow.processing_sheets:
            lines.append(
                f"\n- **{s.name}** "
                f"({s.row_count} rows x {s.col_count} cols, {s.formula_count} formulas)"
            )
            lines.append(f"  References: {', '.join(s.references_to)}")
            lines.append(f"  Referenced by: {', '.join(s.referenced_by)}")

    if flow.output_sheets:
        lines.append(f"\n## Output Sheets ({len(flow.output_sheets)})")
        lines.append(
            "*Final results — reference other sheets but not referenced by any*"
        )
        for s in flow.output_sheets:
            lines.append(
                f"\n- **{s.name}** "
                f"({s.row_count} rows x {s.col_count} cols, {s.formula_count} formulas)"
            )
            lines.append(f"  References: {', '.join(s.references_to)}")

    if flow.isolated_sheets:
        lines.append(f"\n## Isolated Sheets ({len(flow.isolated_sheets)})")
        lines.append("*No cross-sheet references — standalone data or unused*")
        for name in flow.isolated_sheets:
            lines.append(f"- {name}")

    if flow.edges:
        lines.append(f"\n## Data Flow Edges ({len(flow.edges)})")
        lines.append("| Source | → | Target | Formulas |")
        lines.append("| --- | --- | --- | --- |")
        for e in flow.edges:
            lines.append(f"| {e.source} | → | {e.target} | {e.formula_count} |")

    if flow.cross_file_summary:
        lines.append(f"\n## External Dependencies ({len(flow.cross_file_summary)})")
        lines.append("*References to files not currently open*")
        lines.append("| Source Sheet | → | Target File | Target Sheet | References |")
        lines.append("| --- | --- | --- | --- | --- |")
        for cf in flow.cross_file_summary:
            tsheet = cf.target_sheet or "(unknown)"
            lines.append(
                f"| {cf.source_sheet} | → | {cf.target_file} "
                f"| {tsheet} | {cf.ref_count} |"
            )

    return "\n".join(lines)
