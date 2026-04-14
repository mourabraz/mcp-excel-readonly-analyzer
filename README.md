# MCP Excel Analyzer

MCP server for intelligent, read-only analysis of Excel workbooks (`.xlsx` / `.xlsm`), with structured output tuned for LLM consumption.

Built to map the **as-is** state of administrative processes that rely on multiple linked Excel files. The server runs locally and returns structured summaries instead of raw spreadsheet dumps.

## Problem

Large Excel files are awkward to send to LLMs: they are heavy, contain a lot of irrelevant detail, and lose the context of formulas and cross-sheet or cross-file references. Pasting ranges into a chat does not preserve dependency structure or repeatable formula patterns.

## Solution

A set of MCP tools that perform **selective, structural** reads: workbook and sheet overviews, header and type inference, formula inspection, dependency tracing (within sheets, across sheets, and across open workbooks), search by value or formula pattern, and a high-level **data flow** map (Input / Processing / Output). Full cell grids are opt-in via paginated reads, not the default response shape.

### Output shape

Responses are formatted as **markdown-oriented summaries** (headers, types, sample values, formula patterns, dependency trees). The design favours compact, LLM-friendly text over serialising entire sheets unless a tool explicitly requests a range.

## MCP Tools

All tools are **synchronous**. Workbooks are identified by a short **alias** after `open_workbook`, not by repeating the file path.

### Lifecycle

| Tool | Description |
|------|-------------|
| `open_workbook` | Open an `.xlsx` / `.xlsm` file and register it under an alias |
| `close_workbook` | Close a workbook and release resources |
| `list_open_workbooks` | List currently open workbooks and aliases |

### Structure

| Tool | Description |
|------|-------------|
| `get_workbook_overview` | Sheets, dimensions, named ranges, metadata |
| `inspect_sheet` | Preamble, column summary, auto-filters (when available), merged cells |

### Reading

| Tool | Description |
|------|-------------|
| `read_range` | Read a range with optional formulas; supports pagination |
| `read_cell` | Single cell value and formula |
| `read_named_range` | Resolve and read a named range |

### Formulas

| Tool | Description |
|------|-------------|
| `get_cell_formula` | Full formula text and extracted references for one cell |
| `find_formulas_in_range` | List formulas in a range |
| `get_formula_patterns` | Detect repeating formula patterns across a sheet |

### Dependencies

| Tool | Description |
|------|-------------|
| `trace_precedents` | Cells or ranges this cell depends on |
| `trace_dependents` | Cells or ranges that depend on this cell |
| `get_sheet_dependencies` | Sheet-to-sheet dependency graph with formula counts |
| `get_cross_file_references` | References to external workbooks (requires relevant files open) |

### Search

| Tool | Description |
|------|-------------|
| `search_values` | Find cells by value |
| `search_formulas` | Find formulas matching a text pattern |

### Charts

| Tool | Description |
|------|-------------|
| `get_sheet_charts` | Chart types, titles, axis titles, and series data ranges for a sheet; cross-references each series range with Excel Tables when present |

### Data flow

| Tool | Description |
|------|-------------|
| `map_data_flow` | Classify sheets as Input / Processing / Output / Isolated across open workbooks |

**Total: 19 tools.**

### MCP resources

| Resource URI | Description |
|--------------|-------------|
| `excel://guide` | Step-by-step **analysis guide** (recommended workflow, tips, and tool order) |

## Tech stack

| Layer | Choice |
|-------|--------|
| MCP SDK | `mcp` (FastMCP) |
| Excel I/O | `openpyxl` |
| Models | `pydantic` |
| Package / env | `uv` |

## System requirements

| Requirement | Notes |
|-------------|--------|
| **Python** | `>= 3.12` (see `pyproject.toml`) |
| **uv** | Install from [astral.sh/uv](https://github.com/astral-sh/uv) |

No external binaries (e.g. no `ffmpeg`) are required—only Python dependencies installed via `uv`.

## Installation

From the repository root:

```bash
uv sync
```

## Run the server

```bash
uv run mcp-excel-analyzer
```

Quick import check:

```bash
uv run python -c "from excel_analyzer.server import mcp; print(mcp.name)"
```

## Client configuration

For detailed, platform-specific instructions (macOS and Windows with or without WSL) for **Claude Desktop**, **Cursor**, **Claude Code**, and **OpenAI Codex CLI**, see:

**[docs/how-to-use.md](docs/how-to-use.md)**

Quick reference for the most common case (macOS / Linux, `uv` on PATH):

```json
{
  "mcpServers": {
    "excel-analyzer": {
      "command": "/home/<user>/.local/bin/uv",
      "args": [
        "run",
        "--directory",
        "/path/to/mcp-excel-analyzer",
        "mcp-excel-analyzer"
      ]
    }
  }
}
```

- **Claude Desktop** — add to `~/Library/Application Support/Claude/claude_desktop_config.json` (macOS) or `%APPDATA%\Claude\claude_desktop_config.json` (Windows)
- **Claude Code** — the repository ships a `.mcp.json`; update the paths for your machine
- **Cursor** — add to `~/.cursor/mcp.json` (global) or `.cursor/mcp.json` (project)
- **Codex CLI** — add to `~/.codex/config.toml`

## Project structure

```
mcp-excel-analyzer/
├── README.md
├── CLAUDE.md
├── LICENSE
├── .mcp.json                    # example Claude Code MCP config (local paths)
├── docs/
│   ├── plan.md                  # implementation plan and changelog
│   ├── debug-logging.md         # debug logging format and analysis
│   ├── nice-to-have.md          # future features (e.g. summarize_data)
│   └── simplification-risks.md  # simplification risks (S1–S8)
├── examples/                    # sample workbooks (client-provided + synthetic) for manual testing
├── pyproject.toml
├── src/excel_analyzer/
│   ├── server.py                # FastMCP entrypoint, guide resource, tool registration
│   ├── smoke.py                 # quick server import / wiring smoke check
│   ├── core/                    # domain logic and data models
│   │   ├── types.py             # Pydantic models
│   │   ├── workbook_manager.py  # dual loading + alias registry
│   │   ├── excel_reader.py      # reading, inspection, search, formulas
│   │   ├── formula_parser.py    # tokenizer + reference extraction
│   │   └── dependency_graph.py  # dependency graph + data-flow mapping
│   ├── tools/                   # MCP tool handlers grouped by capability
│   │   ├── lifecycle.py         # open, close, list workbooks
│   │   ├── structure.py         # workbook overview and sheet inspection
│   │   ├── data.py              # range, cell, and named-range reads
│   │   ├── formulas.py          # formula lookup and pattern analysis
│   │   ├── dependencies.py      # precedents, dependents, cross-file references
│   │   ├── search.py            # value and formula search
│   │   ├── flow.py              # data-flow mapping
│   │   └── charts.py            # chart inspection (type, series, table refs)
│   └── infra/                   # infrastructure helpers
│       ├── formatters.py        # markdown-oriented LLM output
│       └── debug.py             # debug logging decorator
└── tests/
    ├── unit/                    # pure unit tests
    ├── integration/             # tests using real .xlsx files
    ├── e2e/                     # tests through MCP server wiring
    └── fixtures/                # shared test data
```

## Debug mode

Set `MCP_EXCEL_DEBUG=1` to log every tool call:

```bash
MCP_EXCEL_DEBUG=1 uv run mcp-excel-analyzer
```

Logs are written under `logs/`:

- `logs/tool_calls.jsonl` — index line per call (parameters, response size, estimated tokens, duration)
- `logs/tool_responses/` — full response bodies (what the model receives), cross-linked via `response_file` in the jsonl

Details: [docs/debug-logging.md](docs/debug-logging.md).

## Design principles

1. **Efficient output** — Never default to full data dumps. Prefer structural summaries (headers, types, formula patterns, small samples). Full grids are opt-in.
2. **Unique-value threshold** — When listing unique values (e.g. auto-filter criteria), cap at **50**; above that, report counts only.
3. **Dual workbook loading** — Each file is opened twice in `openpyxl`: one workbook for **formulas**, one for **cached values** (`data_only`). Both use `read_only=True`.
4. **Alias system** — After open, refer to workbooks by **alias**, not by repeating the filesystem path.
5. **Read-only** — The server never modifies Excel files on disk.

## Technical notes

- With `read_only=True`, `openpyxl` does not fully expose merged cells, auto-filters, or charts. The implementation **reloads a single sheet in normal mode** when those features are needed (scoped to one sheet at a time, skipped for files > 5 MB).
- Cached values (`data_only=True`) reflect the **last save** in Excel; they may be empty or stale if the file was generated programmatically or not recalculated before save.
- Open **all related workbooks** before using `get_cross_file_references` or `map_data_flow` so external links resolve.
- For **large files** (roughly **> 5 MB**), auto-filter inspection may be skipped by default for performance; see tool behaviour in the server implementation.

## Documentation

| Document | Purpose |
|----------|---------|
| [docs/how-to-use.md](docs/how-to-use.md) | Client setup guide (Claude Desktop, Cursor, Claude Code, Codex CLI — macOS & Windows) |
| [docs/plan.md](docs/plan.md) | Architecture, decisions, progress, changelog |
| [docs/debug-logging.md](docs/debug-logging.md) | Enabling debug logs and interpreting them |
| [docs/nice-to-have.md](docs/nice-to-have.md) | Future features (e.g. `summarize_data`) |
| [docs/simplification-risks.md](docs/simplification-risks.md) | Risk analysis for simplifications (S1–S8) |

## Tests and linting

`pyproject.toml` defines **pytest** (with `pythonpath = ["src"]`) and **ruff**. When tests are present under `tests/`:

```bash
uv run pytest
uv run pytest -v
uv run pytest --tb=short
```

Lint and format (**`check` does not format** — run `format` when you need to apply style):

```bash
uv run ruff format .
uv run ruff check .
```

## Contributing

Contributions are welcome. Please open an issue first to discuss larger changes.

For pull requests:

- Keep changes focused — one concern per PR
- Match existing style; `uv run ruff format .` then `uv run ruff check .` should pass

## Development

Co-authored with [Claude Code](https://claude.ai/code) and [OpenAI Codex](https://openai.com/codex/).  
Every design decision was a conversation.

## License

MIT — see [LICENSE](LICENSE).
