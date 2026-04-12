"""MCP tool handlers: workbook structure (overview, inspect)."""

from __future__ import annotations

from mcp.server.fastmcp import FastMCP

from ..core.excel_reader import get_all_sheets_info, get_named_ranges
from ..core.excel_reader import inspect_sheet as _inspect_sheet
from ..core.types import WorkbookInfo
from ..core.workbook_manager import WorkbookManager
from ..infra.debug import log_tool_call
from ..infra.formatters import format_sheet_inspection, format_workbook_info


def register_structure(mcp: FastMCP, manager: WorkbookManager) -> None:
    """Register structure tools on the FastMCP instance."""

    @mcp.tool()
    @log_tool_call("get_workbook_overview")
    def get_workbook_overview(alias: str) -> str:
        """Get a complete overview of a workbook.

        Returns sheets, dimensions, named ranges, and metadata.

        Args:
            alias: The alias of an open workbook
        """
        entry = manager.get(alias)
        sheets = get_all_sheets_info(entry)
        named_ranges = get_named_ranges(entry)

        props = entry.formula_wb.properties
        info = WorkbookInfo(
            alias=entry.alias,
            file_path=str(entry.path),
            file_size_kb=entry.file_size_kb,
            sheet_count=len(entry.sheet_names),
            sheets=sheets,
            named_ranges=named_ranges,
            title=props.title if props else None,
            author=props.creator if props else None,
            created=str(props.created) if props and props.created else None,
            modified=str(props.modified) if props and props.modified else None,
        )
        result = format_workbook_info(info)

        instruction_sheets = [s for s in entry.sheet_names if "instru" in s.lower()]
        if instruction_sheets:
            names = ", ".join(instruction_sheets)
            result += f"\n\n⚠ **Instructions sheet detected: {names}**"
            first = instruction_sheets[0]
            result += (
                f'\nRead it first with `read_range("{alias}", "{first}", "A1:A100")`'
                " — contains manual process steps, data sources, "
                "and column explanations."
            )

        return result

    @mcp.tool()
    @log_tool_call("inspect_sheet")
    def inspect_sheet(
        alias: str,
        sheet_name: str,
        sample_rows: int = 5,
        max_unique_values: int = 50,
        include_filters: bool = True,
    ) -> str:
        """Inspect a sheet: headers, column types, samples, auto-filters, merged cells.

        Returns a compact structural summary. Use before read_range to understand
        what data is available without reading all rows.

        Auto-filter and merged cell detection requires a normal-mode reload.
        Automatic for files under 5 MB; for larger files set include_filters=True.

        Args:
            alias: The alias of an open workbook
            sheet_name: Name of the sheet to inspect
            sample_rows: Distinct sample values per column (default 5)
            max_unique_values: Max unique values for filtered columns (default 50).
                Above this threshold, only the count is shown.
            include_filters: Detect auto-filters and merged cells (default True,
                auto-skipped for files > 5MB unless forced)
        """
        entry = manager.get(alias)
        inspection = _inspect_sheet(
            entry, sheet_name, sample_rows, max_unique_values, include_filters
        )
        return format_sheet_inspection(inspection)
