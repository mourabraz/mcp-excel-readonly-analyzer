"""MCP tool handlers: data reading (read_range, read_cell, read_named_range)."""

from __future__ import annotations

from mcp.server.fastmcp import FastMCP

from ..core.excel_reader import read_cell as _read_cell
from ..core.excel_reader import read_named_range as _read_named_range
from ..core.excel_reader import read_range as _read_range
from ..core.workbook_manager import WorkbookManager
from ..infra.debug import log_tool_call
from ..infra.formatters import format_cell_info, format_range_as_table


def register_data(mcp: FastMCP, manager: WorkbookManager) -> None:
    """Register data reading tools on the FastMCP instance."""

    @mcp.tool()
    @log_tool_call("read_range")
    def read_range(
        alias: str,
        sheet_name: str,
        range_ref: str,
        include_formulas: bool = False,
        page: int = 1,
        page_size: int = 50,
    ) -> str:
        """Read a range of cells as a formatted table.

        Returns a markdown table. If the first row is all strings it is treated
        as headers. Large ranges are paginated automatically.

        Note: Cell values reflect the last save/recalculation in Excel.

        Args:
            alias: The alias of an open workbook
            sheet_name: Name of the sheet to read from
            range_ref: Cell range in A1 notation (e.g. "A1:D20", "B5:H100")
            include_formulas: If True, shows formulas alongside values as:
                value [=FORMULA]
            page: Page number (1-based) for pagination
            page_size: Number of data rows per page (default 50, max 200)
        """
        page_size = min(max(page_size, 1), 200)
        entry = manager.get(alias)
        headers, rows, total_rows, has_more = _read_range(
            entry, sheet_name, range_ref, include_formulas, page, page_size
        )
        return format_range_as_table(
            headers,
            rows,
            total_rows,
            page,
            page_size,
            has_more,
            sheet_name,
            range_ref,
            include_formulas,
        )

    @mcp.tool()
    @log_tool_call("read_cell")
    def read_cell(alias: str, sheet_name: str, cell: str) -> str:
        """Read complete details of a single cell: value, formula, type, and format.

        Note: Cached values reflect the last save/recalculation in Excel.

        Args:
            alias: The alias of an open workbook
            sheet_name: Name of the sheet
            cell: Cell reference in A1 notation (e.g. "A1", "C15")
        """
        entry = manager.get(alias)
        cell_info = _read_cell(entry, sheet_name, cell)
        return format_cell_info(cell_info)

    @mcp.tool()
    @log_tool_call("read_named_range")
    def read_named_range(
        alias: str,
        name: str,
        include_formulas: bool = False,
        page: int = 1,
        page_size: int = 50,
    ) -> str:
        """Read a named range as a formatted table.

        Resolves the named range to its sheet and cell range, then reads the data.

        Args:
            alias: The alias of an open workbook
            name: The defined name (e.g. "SalesData", "PrintArea")
            include_formulas: If True, shows formulas alongside values
            page: Page number (1-based) for pagination
            page_size: Number of data rows per page (default 50, max 200)
        """
        page_size = min(max(page_size, 1), 200)
        entry = manager.get(alias)
        sheet_title, cell_range, headers, rows, total_rows, has_more = (
            _read_named_range(entry, name, include_formulas, page, page_size)
        )
        result = f"**Named range '{name}'** → {sheet_title}!{cell_range}\n\n"
        result += format_range_as_table(
            headers,
            rows,
            total_rows,
            page,
            page_size,
            has_more,
            sheet_title,
            cell_range,
            include_formulas,
        )
        return result
