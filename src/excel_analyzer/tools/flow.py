"""MCP tool handlers: data flow map."""

from __future__ import annotations

from mcp.server.fastmcp import FastMCP

from ..core.dependency_graph import build_data_flow_map
from ..core.workbook_manager import WorkbookManager
from ..infra.debug import log_tool_call
from ..infra.formatters import format_data_flow_map


def register_flow(mcp: FastMCP, manager: WorkbookManager) -> None:
    """Register data flow tools on the FastMCP instance."""

    @mcp.tool()
    @log_tool_call("map_data_flow")
    def map_data_flow() -> str:
        """Map the data flow across all open workbooks.

        Classifies each sheet by its role in the data pipeline:
        - **Input**: data sources referenced by others but not referencing any sheet
        - **Processing**: sheets that both reference and are referenced
          by others (transformation)
        - **Output**: sheets that reference others but are not referenced
          (final results)
        - **Isolated**: no cross-sheet references (standalone)

        Also shows data flow edges (sheet-to-sheet with formula counts) and
        external file dependencies.

        Open multiple workbooks first to see cross-file data flows.
        """
        entries = manager.list_all()
        if not entries:
            return "No workbooks are currently open. Use open_workbook first."

        flow = build_data_flow_map(entries)
        return format_data_flow_map(flow)
