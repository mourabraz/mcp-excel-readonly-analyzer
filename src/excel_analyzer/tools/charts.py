"""MCP tool handlers: chart inspection."""

from __future__ import annotations

from mcp.server.fastmcp import FastMCP

from ..core.chart_reader import get_sheet_charts as _get_sheet_charts
from ..core.workbook_manager import WorkbookManager
from ..infra.debug import log_tool_call
from ..infra.formatters import format_sheet_charts


def register_charts(mcp: FastMCP, manager: WorkbookManager) -> None:
    """Register chart inspection tools on the FastMCP instance."""

    @mcp.tool()
    @log_tool_call("get_sheet_charts")
    def get_sheet_charts(alias: str, sheet_name: str) -> str:
        """Get all charts on a sheet: types, titles, series data ranges, axis titles.

        Use after inspect_sheet to discover chart visualizations. Charts
        reveal which data the spreadsheet author considered important
        enough to graph — often the key KPIs, trends, or comparisons.

        Returns for each chart: type (BarChart, PieChart, LineChart, etc.),
        title, axis titles, and every series with its values range,
        categories range, and the Excel Table it references (if any).

        Skipped for files > 5 MB (requires a normal-mode reload).

        Args:
            alias: The alias of an open workbook
            sheet_name: Name of the sheet to inspect for charts
        """
        entry = manager.get(alias)
        result = _get_sheet_charts(entry, sheet_name)
        return format_sheet_charts(result)
