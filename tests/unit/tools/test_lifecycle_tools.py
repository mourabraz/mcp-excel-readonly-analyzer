"""Unit tests for tools/lifecycle.py — handlers with real .xlsx fixtures."""

from __future__ import annotations

import pytest
from mcp.server.fastmcp import FastMCP

from excel_analyzer.core.workbook_manager import WorkbookManager
from excel_analyzer.tools.lifecycle import register_lifecycle

# ---------------------------------------------------------------------------
# Fixture: a tiny FastMCP instance with lifecycle tools registered
# ---------------------------------------------------------------------------


@pytest.fixture
def mcp_and_manager(simple_xlsx, monkeypatch, tmp_path):
    """Return (mcp, manager, open_workbook_fn, close_fn, list_fn)."""
    mcp = FastMCP("test")
    mgr = WorkbookManager()

    # Disable debug logging during tests (avoids creating log files)
    monkeypatch.setenv("MCP_EXCEL_DEBUG", "0")

    register_lifecycle(mcp, mgr)
    return mcp, mgr


def _get_tool(mcp: FastMCP, name: str):
    """Extract a registered tool function by name."""
    # FastMCP stores tools in its _tool_manager; access via get_tool or direct call
    tools = {t.name: t for t in mcp._tool_manager.list_tools()}
    assert name in tools, f"Tool '{name}' not registered"
    return tools[name]


# ---------------------------------------------------------------------------
# open_workbook
# ---------------------------------------------------------------------------


class TestOpenWorkbookTool:
    def test_open_returns_alias_and_sheet_count(self, mcp_and_manager, simple_xlsx):
        mcp, mgr = mcp_and_manager
        tool = _get_tool(mcp, "open_workbook")

        import asyncio

        result = asyncio.run(tool.run({"file_path": str(simple_xlsx), "alias": "wb"}))
        assert "wb" in result
        # simple_xlsx has 2 sheets: Data + Info
        assert "2" in result
        mgr.close("wb")

    def test_open_lists_sheet_names(self, mcp_and_manager, simple_xlsx):
        mcp, mgr = mcp_and_manager
        tool = _get_tool(mcp, "open_workbook")

        import asyncio

        result = asyncio.run(tool.run({"file_path": str(simple_xlsx), "alias": "wb"}))
        assert "Data" in result
        assert "Info" in result
        mgr.close("wb")

    def test_open_missing_file_propagates_error(self, mcp_and_manager, tmp_path):
        mcp, _ = mcp_and_manager
        tool = _get_tool(mcp, "open_workbook")

        import asyncio

        from mcp.server.fastmcp.exceptions import ToolError

        # FastMCP wraps all tool exceptions in ToolError
        with pytest.raises(ToolError, match="File not found"):
            asyncio.run(
                tool.run(
                    {
                        "file_path": str(tmp_path / "ghost.xlsx"),
                        "alias": "wb",
                    }
                )
            )


# ---------------------------------------------------------------------------
# close_workbook
# ---------------------------------------------------------------------------


class TestCloseWorkbookTool:
    def test_close_returns_confirmation(self, mcp_and_manager, simple_xlsx):
        mcp, mgr = mcp_and_manager
        mgr.open(str(simple_xlsx), "wb")

        tool = _get_tool(mcp, "close_workbook")

        import asyncio

        result = asyncio.run(tool.run({"alias": "wb"}))
        assert "wb" in result

    def test_close_removes_from_manager(self, mcp_and_manager, simple_xlsx):
        mcp, mgr = mcp_and_manager
        mgr.open(str(simple_xlsx), "wb")

        tool = _get_tool(mcp, "close_workbook")

        import asyncio

        asyncio.run(tool.run({"alias": "wb"}))
        assert mgr.list_all() == []


# ---------------------------------------------------------------------------
# list_open_workbooks
# ---------------------------------------------------------------------------


class TestListOpenWorkbooksTool:
    def test_empty_list_message(self, mcp_and_manager):
        mcp, _ = mcp_and_manager
        tool = _get_tool(mcp, "list_open_workbooks")

        import asyncio

        result = asyncio.run(tool.run({}))
        assert "No workbooks" in result

    def test_open_workbook_appears_in_list(self, mcp_and_manager, simple_xlsx):
        mcp, mgr = mcp_and_manager
        mgr.open(str(simple_xlsx), "mybook")
        tool = _get_tool(mcp, "list_open_workbooks")

        import asyncio

        result = asyncio.run(tool.run({}))
        assert "mybook" in result
        mgr.close("mybook")
