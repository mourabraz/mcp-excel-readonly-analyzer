"""MCP tool handlers: formula analysis tools."""

from __future__ import annotations

from mcp.server.fastmcp import FastMCP

from ..core.excel_reader import find_formulas_in_range as _find_formulas_in_range
from ..core.excel_reader import get_cell_formula as _get_cell_formula
from ..core.excel_reader import get_formula_patterns as _get_formula_patterns
from ..core.workbook_manager import WorkbookManager
from ..infra.debug import log_tool_call
from ..infra.formatters import (
    format_cell_formula,
    format_formula_patterns,
    format_formulas_list,
)


def register_formulas(mcp: FastMCP, manager: WorkbookManager) -> None:
    """Register formula analysis tools on the FastMCP instance."""

    @mcp.tool()
    @log_tool_call("get_cell_formula")
    def get_cell_formula(alias: str, sheet_name: str, cell: str) -> str:
        """Get detailed formula analysis for a single cell: formula text, cached value,
        functions used, and all references (same-sheet, cross-sheet, cross-file).

        Args:
            alias: The alias of an open workbook
            sheet_name: Name of the sheet
            cell: Cell reference in A1 notation (e.g. "D2", "F15")
        """
        entry = manager.get(alias)
        info = _get_cell_formula(entry, sheet_name, cell)
        return format_cell_formula(info)

    @mcp.tool()
    @log_tool_call("find_formulas_in_range")
    def find_formulas_in_range(
        alias: str,
        sheet_name: str,
        range_ref: str | None = None,
        page: int = 1,
        page_size: int = 50,
    ) -> str:
        """Find all formula cells in a range or entire sheet.

        Returns a table of formulas with their cached values and reference counts.

        Args:
            alias: The alias of an open workbook
            sheet_name: Name of the sheet
            range_ref: Cell range in A1 notation (e.g. "A1:F20").
                If omitted, scans entire sheet.
            page: Page number (1-based) for pagination
            page_size: Number of formulas per page (default 50, max 200)
        """
        page_size = min(max(page_size, 1), 200)
        entry = manager.get(alias)
        entries, total, has_more = _find_formulas_in_range(
            entry, sheet_name, range_ref, page, page_size
        )
        return format_formulas_list(
            entries, total, page, page_size, has_more, sheet_name, range_ref
        )

    @mcp.tool()
    @log_tool_call("get_formula_patterns")
    def get_formula_patterns(alias: str, sheet_name: str) -> str:
        """Detect repeating formula patterns in a sheet.

        Normalizes formulas by replacing row numbers with {r} to group
        identical patterns.
        Helps understand what each column "does" without reading every formula.
        For example, =B2+C2 and =B3+C3 both become =B{r}+C{r}.

        Args:
            alias: The alias of an open workbook
            sheet_name: Name of the sheet to analyze
        """
        entry = manager.get(alias)
        patterns = _get_formula_patterns(entry, sheet_name)
        return format_formula_patterns(patterns, sheet_name)
