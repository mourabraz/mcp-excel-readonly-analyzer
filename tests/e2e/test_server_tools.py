"""End-to-end tests: call MCP tools through the server wiring."""

from __future__ import annotations

import asyncio

import pytest
from mcp.server.fastmcp import FastMCP
from mcp.server.fastmcp.exceptions import ToolError

from excel_analyzer.core.workbook_manager import WorkbookManager
from excel_analyzer.tools.charts import register_charts
from excel_analyzer.tools.lifecycle import register_lifecycle
from excel_analyzer.tools.structure import register_structure

# ---------------------------------------------------------------------------
# Shared fixture: server with lifecycle + structure tools
# ---------------------------------------------------------------------------


@pytest.fixture
def server(monkeypatch):
    monkeypatch.setenv("MCP_EXCEL_DEBUG", "0")
    mcp = FastMCP("e2e-test")
    mgr = WorkbookManager()
    register_lifecycle(mcp, mgr)
    register_structure(mcp, mgr)
    return mcp, mgr


def _tool(mcp: FastMCP, name: str):
    tools = {t.name: t for t in mcp._tool_manager.list_tools()}
    assert name in tools, f"Tool '{name}' not registered"
    return tools[name]


# ---------------------------------------------------------------------------
# Lifecycle flow
# ---------------------------------------------------------------------------


class TestLifecycleE2E:
    def test_open_list_close_cycle(self, server, simple_xlsx):
        mcp, mgr = server

        open_tool = _tool(mcp, "open_workbook")
        list_tool = _tool(mcp, "list_open_workbooks")
        close_tool = _tool(mcp, "close_workbook")

        # Open
        open_result = asyncio.run(
            open_tool.run({"file_path": str(simple_xlsx), "alias": "wb"})
        )
        assert "wb" in open_result

        # List — should see it
        list_result = asyncio.run(list_tool.run({}))
        assert "wb" in list_result

        # Close
        close_result = asyncio.run(close_tool.run({"alias": "wb"}))
        assert "wb" in close_result

        # List — should be empty
        list_after = asyncio.run(list_tool.run({}))
        assert "No workbooks" in list_after

    def test_open_twice_same_alias_fails(self, server, simple_xlsx):
        mcp, mgr = server
        open_tool = _tool(mcp, "open_workbook")

        asyncio.run(open_tool.run({"file_path": str(simple_xlsx), "alias": "wb"}))
        with pytest.raises(ToolError, match="already in use"):
            asyncio.run(open_tool.run({"file_path": str(simple_xlsx), "alias": "wb"}))
        mgr.close("wb")


# ---------------------------------------------------------------------------
# Structure flow
# ---------------------------------------------------------------------------


class TestStructureE2E:
    def test_overview_after_open(self, server, simple_xlsx):
        mcp, mgr = server

        open_tool = _tool(mcp, "open_workbook")
        overview_tool = _tool(mcp, "get_workbook_overview")

        asyncio.run(open_tool.run({"file_path": str(simple_xlsx), "alias": "wb"}))
        overview = asyncio.run(overview_tool.run({"alias": "wb"}))

        assert "Data" in overview
        assert "Info" in overview
        mgr.close("wb")

    def test_inspect_after_open(self, server, simple_xlsx):
        mcp, mgr = server

        open_tool = _tool(mcp, "open_workbook")
        inspect_tool = _tool(mcp, "inspect_sheet")

        asyncio.run(open_tool.run({"file_path": str(simple_xlsx), "alias": "wb"}))
        result = asyncio.run(inspect_tool.run({"alias": "wb", "sheet_name": "Data"}))

        assert "Data" in result
        assert "Name" in result  # column header from fixture
        mgr.close("wb")

    def test_overview_unknown_alias_fails(self, server):
        mcp, _ = server
        overview_tool = _tool(mcp, "get_workbook_overview")

        with pytest.raises(ToolError, match="No workbook"):
            asyncio.run(overview_tool.run({"alias": "ghost"}))


# ---------------------------------------------------------------------------
# Charts flow
# ---------------------------------------------------------------------------


@pytest.fixture
def chart_server(monkeypatch):
    monkeypatch.setenv("MCP_EXCEL_DEBUG", "0")
    mcp = FastMCP("e2e-chart-test")
    mgr = WorkbookManager()
    register_lifecycle(mcp, mgr)
    register_charts(mcp, mgr)
    return mcp, mgr


class TestChartsE2E:
    def test_get_sheet_charts_via_tool(self, chart_server, chart_xlsx):
        mcp, mgr = chart_server
        open_tool = _tool(mcp, "open_workbook")
        chart_tool = _tool(mcp, "get_sheet_charts")

        asyncio.run(open_tool.run({"file_path": str(chart_xlsx), "alias": "wb"}))
        result = asyncio.run(chart_tool.run({"alias": "wb", "sheet_name": "Sales"}))

        assert "BarChart" in result
        assert "Monthly Revenue" in result
        assert "SalesTable" in result
        mgr.close("wb")

    def test_get_sheet_charts_pie(self, chart_server, chart_xlsx):
        mcp, mgr = chart_server
        open_tool = _tool(mcp, "open_workbook")
        chart_tool = _tool(mcp, "get_sheet_charts")

        asyncio.run(open_tool.run({"file_path": str(chart_xlsx), "alias": "wb"}))
        result = asyncio.run(
            chart_tool.run({"alias": "wb", "sheet_name": "Distribution"})
        )

        assert "PieChart" in result
        assert "Split" in result
        mgr.close("wb")

    def test_get_sheet_charts_unknown_sheet_fails(self, chart_server, chart_xlsx):
        mcp, mgr = chart_server
        open_tool = _tool(mcp, "open_workbook")
        chart_tool = _tool(mcp, "get_sheet_charts")

        asyncio.run(open_tool.run({"file_path": str(chart_xlsx), "alias": "wb"}))
        with pytest.raises(ToolError, match="not found"):
            asyncio.run(chart_tool.run({"alias": "wb", "sheet_name": "NonExistent"}))
        mgr.close("wb")
