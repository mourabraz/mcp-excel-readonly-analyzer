"""MCP tool handlers: search (search_values, search_formulas)."""

from __future__ import annotations

from mcp.server.fastmcp import FastMCP

from ..core.excel_reader import search_formulas as _search_formulas
from ..core.excel_reader import search_values as _search_values
from ..core.workbook_manager import WorkbookManager
from ..infra.debug import log_tool_call
from ..infra.formatters import format_search_results


def register_search(mcp: FastMCP, manager: WorkbookManager) -> None:
    """Register search tools on the FastMCP instance."""

    @mcp.tool()
    @log_tool_call("search_values")
    def search_values(
        alias: str,
        query: str,
        sheet_name: str | None = None,
        match_type: str = "contains",
        max_results: int = 50,
    ) -> str:
        """Search for cells matching a value.

        Args:
            alias: The alias of an open workbook
            query: The value to search for
            sheet_name: Optional sheet to limit search (default: all sheets)
            match_type: "contains" (default), "exact", or "regex"
            max_results: Maximum results to return (default 50)
        """
        entry = manager.get(alias)
        results = _search_values(entry, query, sheet_name, match_type, max_results)
        return format_search_results(results, query, f"value/{match_type}")

    @mcp.tool()
    @log_tool_call("search_formulas")
    def search_formulas(
        alias: str,
        pattern: str,
        sheet_name: str | None = None,
        max_results: int = 50,
    ) -> str:
        """Search for cells whose formula matches a regex pattern.

        Useful for finding VLOOKUP, SUMIFS, cross-sheet references, etc.

        Args:
            alias: The alias of an open workbook
            pattern: Regex pattern to match against formula text
                (e.g. "VLOOKUP", "Sheet2!")
            sheet_name: Optional sheet to limit search (default: all sheets)
            max_results: Maximum results to return (default 50)
        """
        entry = manager.get(alias)
        results = _search_formulas(entry, pattern, sheet_name, max_results)
        return format_search_results(results, pattern, "formula/regex")
