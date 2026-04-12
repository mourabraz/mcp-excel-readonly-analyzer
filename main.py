"""Entry point for the excel-analyzer MCP server."""

from src.excel_analyzer.server import mcp

if __name__ == "__main__":
    mcp.run()
