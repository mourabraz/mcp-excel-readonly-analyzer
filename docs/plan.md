# MCP Excel Analyzer — Implementation Plan

## Context

The client has an administrative process that depends on several interconnected Excel files (cross-sheet and cross-file formulas). We need to map the “As-Is” of that process. The files are too large to send to LLMs, so we are building a local Python MCP server that performs intelligent read-only access and returns structured information optimised for LLMs.

The server is 100% READ-ONLY. It does not edit or create Excel files.

---

## Architecture

### Stack
- **Python >= 3.10** with `uv` for dependency management
- **mcp** (official SDK, includes FastMCP) — server framework
- **openpyxl** — Excel reading (formulas, values, metadata)
- **pydantic** — structured data models

### Project layout
```
mcp-excel-analyzer/                     # Project root
├── README.md                           # Overview
├── CLAUDE.md                           # Operational guide for Claude Code
├── .mcp.json                           # Registration in Claude Code (root)
├── docs/                               # Documentation
│   ├── plan.md                         # This plan
│   ├── debug-logging.md                # How to enable and analyse debug logs
│   ├── nice-to-have.md                 # Future features
│   └── simplification-risks.md        # Risk analysis (S1–S8)
├── examples/                           # Test Excel files
├── pyproject.toml
├── src/
│   └── excel_analyzer/
│       ├── __init__.py
│       ├── server.py                   # FastMCP wiring + excel://guide resource
│       ├── core/                       # Domain logic — no MCP dependency
│       │   ├── types.py                # Pydantic models
│       │   ├── workbook_manager.py     # Dual loading + alias system
│       │   ├── excel_reader.py         # Reading, inspection, search, formulas
│       │   ├── formula_parser.py       # Tokenisation + reference extraction
│       │   └── dependency_graph.py     # Dependency graph + data flow map
│       ├── tools/                      # MCP tool handlers (thin wrappers)
│       │   ├── lifecycle.py            # open/close/list
│       │   ├── structure.py            # overview/inspect
│       │   ├── data.py                 # read_range/read_cell/read_named_range
│       │   ├── formulas.py             # formula tools
│       │   ├── dependencies.py         # trace/graph tools
│       │   ├── search.py               # search tools
│       │   └── flow.py                 # map_data_flow
│       └── infra/                      # Cross-cutting concerns
│           ├── formatters.py           # LLM-friendly output (markdown)
│           └── debug.py                # Debug logging decorator
└── tests/
    ├── conftest.py                     # Shared fixtures (simple_xlsx, cross_sheet_xlsx)
    ├── unit/
    │   ├── core/                       # Pure unit tests — no I/O
    │   ├── infra/                      # Formatter tests with synthetic data
    │   └── tools/                      # Tool handler tests (mock manager)
    ├── integration/                    # Tests using real .xlsx files
    └── e2e/                            # End-to-end through MCP server wiring
```

### Key decision: dual workbook loading

openpyxl does not return both formula and value from the same instance. Therefore each opened file loads **two** instances:
- `load_workbook(path, data_only=False, read_only=True)` → formulas as strings
- `load_workbook(path, data_only=True, read_only=True)` → cached values

Both use `read_only=True` to minimise memory (~50× less than normal mode).

### Alias system

Instead of passing full paths on every tool call, the user runs `open_workbook(path="...", alias="budget")` once. All subsequent tools use `alias="budget"`.

---

## Tools (18 total, by group)

### A. Lifecycle (3)
| Tool | Parameters | Description |
|------|-----------|-------------|
| `open_workbook` | `file_path`, `alias` | Opens file, loads dual workbooks |
| `close_workbook` | `alias` | Closes and frees memory |
| `list_open_workbooks` | — | Lists alias, path, sheet_count, size |

### B. Structure (2)
| Tool | Parameters | Description |
|------|-----------|-------------|
| `get_workbook_overview` | `alias` | Sheets, dimensions, named ranges, metadata |
| `inspect_sheet` | `alias`, `sheet_name`, `sample_rows=5`, `max_unique_values=50`, `include_filters=True` | Preamble (titles/metadata above header), headers, column types, samples, merged cells, auto-filters with unique values (threshold) |

### C. Data reading (3)
| Tool | Parameters | Description |
|------|-----------|-------------|
| `read_range` | `alias`, `sheet_name`, `range`, `include_formulas=False`, `page=1`, `page_size=50` | Paginated markdown table |
| `read_cell` | `alias`, `sheet_name`, `cell` | Full detail for one cell |
| `read_named_range` | `alias`, `name`, `page=1` | Resolves named range and reads data |

### D. Formula analysis (3)
| Tool | Parameters | Description |
|------|-----------|-------------|
| `get_cell_formula` | `alias`, `sheet_name`, `cell` | Formula, cached value, extracted references |
| `find_formulas_in_range` | `alias`, `sheet_name`, `range=None` | Lists formulas in a range (or whole sheet) |
| `get_formula_patterns` | `alias`, `sheet_name` | Detects repetitive patterns (e.g. `=A{r}*B{r}`) |

### E. Dependency mapping (4)
| Tool | Parameters | Description |
|------|-----------|-------------|
| `trace_dependents` | `alias`, `sheet_name`, `cell`, `depth=1` | Tree: what depends on this cell |
| `trace_precedents` | `alias`, `sheet_name`, `cell`, `depth=1` | Tree: what this cell depends on |
| `get_sheet_dependencies` | `alias` | Sheet→sheet graph with formula counts |
| `get_cross_file_references` | — | All refs between open workbooks |

### F. Search (2)
| Tool | Parameters | Description |
|------|-----------|-------------|
| `search_values` | `alias`, `query`, `sheet_name=None`, `match_type="contains"` | Search by value |
| `search_formulas` | `alias`, `pattern`, `sheet_name=None` | Search by pattern in formulas |

### G. Data flow (1 — capstone)
| Tool | Parameters | Description |
|------|-----------|-------------|
| `map_data_flow` | — | Classifies sheets (input/processing/output) across all open workbooks |

---

## Implementation phases

### Phase 1: Skeleton + core reading — COMPLETED ✓
Minimal server that opens files and reads data. Immediately useful.

1. Create folder structure: `docs/`, `examples/`, `src/excel_analyzer/`, `tests/`
2. Copy plan to `docs/plan.md`
3. Create `pyproject.toml` with dependencies
4. `src/excel_analyzer/types.py` — basic Pydantic models
5. `src/excel_analyzer/workbook_manager.py` — open, close, list, get (dual loading)
6. `src/excel_analyzer/excel_reader.py` — read_range, read_cell, sheet_overview
7. `src/excel_analyzer/formatters.py` — markdown table, cell detail
8. `src/excel_analyzer/server.py` with 6 tools: open/close/list + overview/read_range/read_cell
9. `.mcp.json` at root + test connection with Claude Code
10. Manual test with a real client file

### Phase 2: Inspection + search — COMPLETED ✓
4 tools: `inspect_sheet`, `search_values`, `search_formulas`, `read_named_range`

### Phase 3: Formula analysis — COMPLETED ✓
3 tools: `get_cell_formula`, `find_formulas_in_range`, `get_formula_patterns`
- `formula_parser.py`: openpyxl tokenizer + ref extraction (same/cross-sheet/cross-file) + pattern normalisation
- `get_formula_patterns` detected 19 patterns covering 19,909 formulas in a real file
- Debug logging integrated across all 13 tools

### Phase 4: Dependency graph — COMPLETED ✓
4 tools: `trace_dependents`, `trace_precedents`, `get_sheet_dependencies`, `get_cross_file_references`
- `dependency_graph.py`: graph with BFS + cycle detection via visited set
- Cross-sheet deps detected (e.g. PR→BD 48,612 formulas, PR→Purchase order sheet 5,853)
- Cross-file refs grouped by pattern (13,852 refs summarised in 4 lines vs 759 KB individual)
- Cross-sheet trace precedents working (e.g. Summary!B1 → Sales!D4 → D2:D3)

### Phase 5: Data flow map — COMPLETED ✓
1 tool: `map_data_flow`
- Automatic classification: Input (source data), Processing (transformation), Output (results), Isolated
- Sheet→sheet edges with formula counts
- External dependencies (files not open)
- Multi-workbook: `alias/` prefix when more than one workbook is open
- Tested with 2 workbooks (16 sheets): BD→PR→KPIs pipeline clearly mapped

---

## Risks and mitigations

| Risk | Mitigation |
|------|------------|
| Large files (100k+ rows) | `read_only=True` + mandatory pagination |
| Merged cells unavailable in read_only | Optional normal-mode reload, limited to one sheet |
| Cached values may be stale | Document in each tool that values reflect last save |
| Cross-file refs with relative paths | Resolve relative to source workbook directory |
| Circular references | visited set in BFS + depth cap (default 10) |
| Exotic formulas fail tokenizer | try/except + regex fallback |
| Legacy .xls not supported | Document; suggest conversion to .xlsx |

---

## Configuration (.mcp.json)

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

Note: `.mcp.json` lives at the project root (or in the client project that uses the MCP).
`--directory` points to the repository root where `pyproject.toml` lives.
`command` uses an absolute path because Claude Code starts MCPs with a minimal PATH.

## Cross-cutting principles and requirements

### R1. Efficient output for LLMs
Tools must never send full data dumps. They must send structural summaries:
headers, column types, formula patterns, and a representative sample (e.g. 5 rows).
Full data reads are opt-in and explicitly requested, with conservative limits.

### R2. Unique value threshold (auto-filters)
When `inspect_sheet` reports auto-filters:
- **Active criteria** (values selected by the user): always show
- **Column unique values**: show only if `unique_count <= 50` (default)
- Above 50: show only “N unique values (too many to list)”
- Configurable via `max_unique_values=50`

Reason: high-cardinality columns (IDs, dates) would have thousands of values — noise for the LLM.

### R3. Auto-filters in sheet inspection
`inspect_sheet` must detect and report:
- Whether an auto-filter exists and its range
- Which columns have active filters and the selected criteria
- Unique values per column (with R2 threshold)

Technical note: auto-filter is only accessible in normal mode (not read_only).
`inspect_sheet` performs selective reload in normal mode to access this information.

---

## User decisions

- **Package manager**: uv
- **Test data**: Real client files
- **Approach**: Phase by phase; test each phase before moving on

## Progress

### Phase 1: COMPLETED ✓
- 6 working tools: open/close/list + overview/read_range/read_cell
- Tested with real client files (789 KB, 12 sheets)
- Dual workbook loading working
- Cached values from Excel appear correctly
- Multi-workbook (2+ files open at once) working
- Fixed: ReadOnlyWorksheet without `.dimensions`, DefinedNameDict API

### Phase 2: COMPLETED ✓
- `inspect_sheet` with auto-filters (auto-skip >5 MB), unique value threshold (50), merged cells
- `search_values` (contains/exact/regex), `search_formulas` (regex)
- `read_named_range` with pagination
- Optimisation: row scan (`iter_rows`) instead of per-cell — inspect of 11k rows in <1s
- EmptyCell handling in read_only mode
- Empty columns filtered automatically from output
- Preamble: captures titles, metadata (Year/Month), and instructions above the header row

---

## Real-scenario validation (2026-04-08)

First test with real data from the Electrao project — As-Is mapping of administrative
processes that depend on multiple interconnected Excel files.

### Test scope
- 11 workbooks analysed (1 2026 report + 10 intermediate 2023 files)
- 76 sheets in total

### Results by tool

| Tool | Result | Highlight |
|------|--------|-----------|
| `get_formula_patterns` | 96,376 formulas → 11 patterns | Killer feature — surfaced implicit business logic |
| `map_data_flow` | 76 sheets: 21 input → 14 processing → 7 output → 34 isolated | Cross-file view impossible to build by hand |
| `inspect_sheet` | Structure of all sheets without reading data | Preamble (titles/metadata) gave immediate context |
| `read_range` (Instructions) | Manual process documented by the client | Confirmed Instructions as a priority feature |
| `get_cell_formula` | Detailed logic for critical cells | Extracted undocumented rules |

### Findings (only possible with the MCP)
- 2026 report is 97% pasted values (only YTD has formulas) — changes automation strategy
- Alpha/beta/reuse logic by prefix (PTA/PPR) — undocumented criterion
- Proportional penalty formula (€200/day excess) — looked binary
- NETWORKDAYS without holidays — possible error in delay calculation
- Non-packaging take-back: CVE 80%, CTRSU/ITVE zero — critical financial logic
- Island OTRs hardcoded as “Cost” — exception only visible in formulas
- Circular dependency RESUMO REEE ↔ RPB — risk for calculation order

### Concrete impact
- +3 new business rules (BR-14, BR-15, BR-16)
- +3 inconsistencies (IC-19, IC-20, IC-21)
- +3 questions for the client (Q-19, Q-20, Q-21)
- +1 indicator in the traceability matrix (117→118)
- 5 project documents updated in a single cycle

### Confirmed limitations
- S7 (cached values): read-only files; values may be stale
- G1 (pivot tables): does not read pivot definitions, only underlying data
- G4 (data lineage): detected indirectly (97% without formulas) but no dedicated tool

### Conclusion
The MCP fulfilled its purpose: it systematically extracted implicit logic from administrative
processes embedded in Excel formulas, without opening files one by one manually.
`get_formula_patterns` and `map_data_flow` are the highest-value tools.

---

## Verification (per phase)

1. Restart Claude Code to reload the MCP
2. Test each new tool with real Excel files from the project
3. Check that output is readable and useful for the LLM
4. Adjust formatting/pagination as needed before moving on

---

## Changelog

| Date | Change |
|------|--------|
| 2026-04-08 | Initial plan created. Phase 1 implemented and tested. |
| 2026-04-08 | Added R1 (efficient output), R2 (threshold 50 for uniques), R3 (auto-filters). |
| 2026-04-08 | Fixed `.mcp.json` with absolute `uv` path. |
| 2026-04-08 | Note: `claude mcp list` does not show servers from `.mcp.json`, only those from `claude mcp add`. |
| 2026-04-08 | Phase 2 implemented. 10 tools total. Performance optimisation for large files. |
| 2026-04-08 | Auto-filters: auto-skip for files >5 MB. Threshold 50 for unique values. |
| 2026-04-08 | Debug logging implemented (`MCP_EXCEL_DEBUG=1`). jsonl index + full response files. |
| 2026-04-08 | Phase 3 implemented. 13 tools total. `formula_parser.py` with tokenizer + normalisation. |
| 2026-04-08 | Phase 4 implemented. 17 tools total. Cross-file refs grouped for efficient output. |
| 2026-04-08 | Phase 5 implemented. 18 tools total. All phases completed. |
| 2026-04-08 | `inspect_sheet`: added preamble (rows above header with titles/metadata). |
| 2026-04-08 | MCP resource `excel://guide`, workflow hints, Instructions detection in overview. |
| 2026-04-08 | First real test: 11 workbooks, 76 sheets. +3 BR, +3 IC, +1 indicator discovered. |
| 2026-04-12 | Layout: merged `app/` into root (`pyproject.toml`, `src/`, `tests/`). `.mcp.json` uses `--directory` at root. Rules from former `app/.gitignore` at root. |
| 2026-04-12 | Reorganised `src/excel_analyzer/` into `core/` (domain logic), `tools/` (MCP handlers via `register_*(mcp, manager)`), `infra/` (formatters, debug). |
| 2026-04-12 | Added test suite: 102 tests across `unit/` (core, infra, tools), `integration/`, `e2e/`. All passing. |
