"""MCP server for intelligent read-only Excel file analysis."""

from __future__ import annotations

from mcp.server.fastmcp import FastMCP

from .core.workbook_manager import WorkbookManager
from .tools.charts import register_charts
from .tools.data import register_data
from .tools.dependencies import register_dependencies
from .tools.flow import register_flow
from .tools.formulas import register_formulas
from .tools.lifecycle import register_lifecycle
from .tools.search import register_search
from .tools.structure import register_structure

mcp = FastMCP("Excel Analyzer")
manager = WorkbookManager()


# --- Resources ---


@mcp.resource("excel://guide")
def analysis_guide() -> str:
    """Step-by-step guide for analyzing Excel workbooks with this MCP server."""
    return """# Excel Analyzer — Analysis Guide

## Recommended workflow for mapping an Excel workbook

### Step 1: Open and overview
- `open_workbook(file_path, alias)` — open the file
- `get_workbook_overview(alias)` — see all sheets, dimensions, named ranges, metadata

### Step 2: Check for instructions
- Look for sheets named "Instruções" or similar in the overview
- If found, `read_range(alias, "Instruções", "A1:A100")` — contains the manual
  process steps, data sources, copy-paste vs auto-calculated columns, external links

### Step 3: Inspect each sheet
- `inspect_sheet(alias, sheet_name)` — for each sheet, returns:
  - **Preamble**: titles and metadata above the header
    (e.g., "RESUMO EMBALAGENS", "Ano: 2026")
  - **Column summary**: headers, types, sample values, formula examples
  - **Auto-filters**: active criteria and unique values (for files < 5MB)
  - **Merged cells**: regions

### Step 3.5: Check for charts
- `get_sheet_charts(alias, sheet_name)` — for each sheet, returns:
  - Chart type (BarChart, LineChart, PieChart, etc.)
  - Title and axis titles
  - Series with data ranges and category ranges
  - Table cross-references (if series data falls within an Excel Table)
- Skipped for files > 5 MB (requires normal-mode reload)

### Step 4: Understand formulas and logic
- `get_formula_patterns(alias, sheet_name)` — detect repeating patterns
  (e.g., =B{r}+C{r} covering 1000 cells)
- `get_cell_formula(alias, sheet_name, cell)` — deep dive with all references
- `find_formulas_in_range(alias, sheet_name, range)` — list formulas in a range

### Step 5: Map dependencies
- `get_sheet_dependencies(alias)` — sheet-to-sheet graph with formula counts
- `get_cross_file_references()` — external file refs (open multiple workbooks first)
- `trace_precedents(alias, sheet, cell)` — what does this cell depend on?
- `trace_dependents(alias, sheet, cell)` — what depends on this cell?

### Step 6: Data flow map
- Open all related workbooks first
- `map_data_flow()` — classifies sheets as Input/Processing/Output/Isolated

### Step 7: Search and drill down
- `search_values(alias, query)` — find cells by value
- `search_formulas(alias, pattern)` — find formulas by pattern
  (e.g., "VLOOKUP", "Sheet2!")
- `read_range(alias, sheet, range, include_formulas=True)` — read with formulas

## Tips
- Inspect "Instruções" first if it exists — explains the manual process
- Use `inspect_sheet` before `read_range` — understand structure before reading
- For large files (>5MB), auto-filter detection is skipped by default
- Cached values reflect the last Excel save — may be stale
- Open multiple related workbooks to see cross-file dependencies in `map_data_flow`
"""


# --- Register all tool groups ---

register_lifecycle(mcp, manager)
register_structure(mcp, manager)
register_data(mcp, manager)
register_formulas(mcp, manager)
register_dependencies(mcp, manager)
register_search(mcp, manager)
register_flow(mcp, manager)
register_charts(mcp, manager)


def main():
    """Entry point for the MCP server."""
    mcp.run()


if __name__ == "__main__":
    main()
