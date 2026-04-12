# Template: CLAUDE.md for a client project

Copy this content into the `CLAUDE.md` of the project that will use the MCP Excel Analyzer.
Adjust paths and context as needed.

---

```markdown
# Excel Analysis with MCP

## Available MCP: Excel Analyzer
This project has the `excel-analyzer` MCP configured for read-only analysis of Excel files.
The server exposes 18 tools for intelligent reading of workbooks, formulas, dependencies, and data flow.

## How to use the MCP to analyse Excel files

### Recommended sequence
1. **Open**: `open_workbook(file_path, alias)` — use a short alias (e.g. "dgr", "emb")
2. **Overview**: `get_workbook_overview(alias)` — see sheets, dimensions, named ranges
3. **Instructions**: if the overview flags an "Instrucoes" / "Instructions" sheet, read it first with `read_range` — it usually contains the manual process, data sources, and which columns are copy-paste vs auto-calculated
4. **Inspect**: `inspect_sheet(alias, sheet)` for each relevant sheet — shows preamble (titles), headers, types, formulas, auto-filters
5. **Formulas**: `get_formula_patterns(alias, sheet)` — understand column logic without reading every formula
6. **Dependencies**: `get_sheet_dependencies(alias)` + `map_data_flow()` — see how sheets connect
7. **Drill down**: `get_cell_formula`, `search_values`, `search_formulas`, `read_range` as needed

### Important notes
- Cached values reflect the last save in Excel — they may be stale
- For files >5 MB, auto-filters are skipped for performance (use `include_filters=True` to force)
- Open multiple workbooks at once to see cross-file dependencies in `map_data_flow`
- The MCP is read-only — it never modifies files

### Debug
Enable with `MCP_EXCEL_DEBUG=1` in `.mcp.json` to log each tool call.
```

---

## `.mcp.json` for the client project

```json
{
  "mcpServers": {
    "excel-analyzer": {
      "command": "/Users/<user>/.local/bin/uv",
      "args": ["run", "--directory", "/path/to/mcp-excel-analyzer", "mcp-excel-analyzer"]
    }
  }
}
```

With debug logging:
```json
{
  "mcpServers": {
    "excel-analyzer": {
      "command": "/Users/<user>/.local/bin/uv",
      "args": ["run", "--directory", "/path/to/mcp-excel-analyzer", "mcp-excel-analyzer"],
      "env": {
        "MCP_EXCEL_DEBUG": "1"
      }
    }
  }
}
```
