"""MCP tool handlers: workbook lifecycle (open, close, list)."""

from __future__ import annotations

from mcp.server.fastmcp import FastMCP

from ..core.types import WorkbookSummary
from ..core.workbook_manager import WorkbookManager
from ..infra.debug import log_tool_call
from ..infra.formatters import format_workbook_list


def register_lifecycle(mcp: FastMCP, manager: WorkbookManager) -> None:
    """Register lifecycle tools on the FastMCP instance."""

    @mcp.tool()
    @log_tool_call("open_workbook")
    def open_workbook(file_path: str, alias: str) -> str:
        """Open an Excel file (.xlsx/.xlsm) for analysis.

        The file is loaded in read-only mode for optimal performance with large files.
        Use the alias in all subsequent tool calls to refer to this workbook.

        Recommended next steps after opening:
        1. get_workbook_overview — see sheets, dimensions, named ranges
        2. Check if there's an "Instruções" sheet — if so, read it first with read_range
        3. inspect_sheet on key sheets — understand structure before reading data

        Args:
            file_path: Absolute path to the Excel file
            alias: Short name to reference this workbook (e.g. "budget", "sales")
        """
        entry = manager.open(file_path, alias)
        sheets_list = ", ".join(entry.sheet_names)
        n = len(entry.sheet_names)
        return (
            f"Opened '{alias}' ({entry.file_size_kb} KB, {n} sheets)\n"
            f"Sheets: {sheets_list}"
        )

    @mcp.tool()
    @log_tool_call("close_workbook")
    def close_workbook(alias: str) -> str:
        """Close a workbook and free its memory.

        Args:
            alias: The alias used when opening the workbook
        """
        manager.close(alias)
        return f"Closed '{alias}'."

    @mcp.tool()
    @log_tool_call("list_open_workbooks")
    def list_open_workbooks() -> str:
        """List all currently open workbooks with aliases, paths, and basic info."""
        entries = manager.list_all()
        summaries = [
            WorkbookSummary(
                alias=e.alias,
                file_path=str(e.path),
                file_size_kb=e.file_size_kb,
                sheet_count=len(e.sheet_names),
            )
            for e in entries
        ]
        return format_workbook_list(summaries)
