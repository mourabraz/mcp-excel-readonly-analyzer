# MCP Excel Analyzer

This file is the **source of truth** for coding agents working in this repository. [`AGENTS.md`](AGENTS.md) points here; if anything conflicts, prefer this document.

## HIGH PRIORITY

- **Read this file** before substantive edits so layout, design rules, and the completion gate stay aligned.
- **A task that changes code is not complete** until the **full verify pipeline** passes with no failures: `uv run ruff format .`, then `uv run ruff check .`, then `uv run pytest` (see [Build & development commands](#build--development-commands)). **`ruff check` does not format code** — use **`ruff format`** for layout/line wrapping. Warnings or errors from these commands are blocking.
- **`ruff` is a blocking gate** for the repo: after formatting, `uv run ruff check .` must report **zero issues** before claiming the work is done.
- **Before relying on external APIs** (`openpyxl`, `mcp`, `pydantic`, etc.), confirm behaviour with **current documentation** (e.g. Context7 MCP for library docs — see [Code search and discovery](#code-search-and-discovery)). Avoid guessing signatures or semantics.
- **Prefer root-cause fixes** over suppressions, broad `except`, or behaviour that only masks failures in tests or tools.
- **Never use web search tools to search this repository’s source** — use **Grep** / **Glob** (or read files) for local code.
- **Do not add or bump dependencies by hand** in `pyproject.toml` — use **`uv add`** / **`uv remove`** (or `uv sync` after a deliberate edit the user asked for).

## MANDATORY REQUIREMENTS

- **Run the verify pipeline** (`ruff format`, `ruff check`, `pytest`) after any implementation that touches `src/` or `tests/`, and **before** marking the task complete.
- **Use up-to-date library documentation** when writing or changing integration code against `openpyxl`, FastMCP/`mcp`, or `pydantic` (Context7 MCP when available).
- **Respect the Git rules** in [Critical: Git commands restriction](#critical-git-commands-restriction) and [Git workflow](#git-workflow).
- **Skipping lint or tests** to “save time” invalidates completion — fix failures or ask the user how to proceed.

## Project overview

Python MCP server for intelligent, **read-only** reading of Excel files (`.xlsx` / `.xlsm`). It maps the “As-Is” of administrative processes built on interconnected workbooks. The server runs locally and returns structured, LLM-friendly output — not raw dumps.

## Package layout

| Path | Responsibility |
|------|----------------|
| `src/excel_analyzer/server.py` | FastMCP entrypoint: wiring, `excel://guide` resource, registers all tool groups |
| `src/excel_analyzer/core/types.py` | Pydantic models |
| `src/excel_analyzer/core/workbook_manager.py` | Dual loading + workbook alias registry |
| `src/excel_analyzer/core/excel_reader.py` | Reading, inspection, search, formulas |
| `src/excel_analyzer/core/formula_parser.py` | openpyxl tokenizer + reference extraction |
| `src/excel_analyzer/core/dependency_graph.py` | Dependency graph + data-flow mapping |
| `src/excel_analyzer/tools/lifecycle.py` | `open_workbook`, `close_workbook`, `list_open_workbooks` |
| `src/excel_analyzer/tools/structure.py` | `get_workbook_overview`, `inspect_sheet` |
| `src/excel_analyzer/tools/data.py` | `read_range`, `read_cell`, `read_named_range` |
| `src/excel_analyzer/tools/formulas.py` | `get_cell_formula`, `find_formulas_in_range`, `get_formula_patterns` |
| `src/excel_analyzer/tools/dependencies.py` | `trace_precedents`, `trace_dependents`, `get_sheet_dependencies`, `get_cross_file_references` |
| `src/excel_analyzer/tools/search.py` | `search_values`, `search_formulas` |
| `src/excel_analyzer/tools/flow.py` | `map_data_flow` |
| `src/excel_analyzer/infra/formatters.py` | Markdown-oriented output for LLMs |
| `src/excel_analyzer/infra/debug.py` | Debug logging decorator |
| `tests/conftest.py` | Shared fixtures (`simple_xlsx`, `cross_sheet_xlsx`) |
| `tests/unit/` | Pure unit tests — no I/O (core logic, formatters, tool handlers) |
| `tests/integration/` | Tests using real `.xlsx` files via openpyxl |
| `tests/e2e/` | End-to-end tests calling tools through the MCP server wiring |
| `docs/` | Plans, debug logging, risks, future ideas |
| `examples/` | Sample / client Excel files |
| `.mcp.json` | MCP server config for Claude Code (often needs absolute `uv` path) |

## Stack

- Python **>= 3.12** (`requires-python` in `pyproject.toml`), managed with **`uv`**
- **`mcp`** (FastMCP) for the MCP server
- **`openpyxl`** for Excel reading
- **`pydantic`** for data models
- **Dev**: `pytest`, `pytest-asyncio`, **`ruff`**

## Build & development commands

```bash
# Full verification pipeline (blocking gate before claiming a code task done)
# ruff check only lints — ruff format applies style (line length, imports layout, etc.)
uv run ruff format . && uv run ruff check . && uv run pytest

# Individual steps
uv run ruff format .
uv run ruff check .
uv run pytest
uv run pytest -v
uv run pytest --tb=short

# Run the server
uv run mcp-excel-analyzer

# Debug logging (tool calls + responses on disk)
MCP_EXCEL_DEBUG=1 uv run mcp-excel-analyzer

# Quick import smoke test
uv run python -c "from excel_analyzer.server import mcp; print(mcp.name)"

# Dependencies
uv sync
# Prefer: uv add <package>  —  do not hand-edit dependency lists without reason
```

## Critical: Git commands restriction

- **Do not** run `git restore`, `git checkout`, `git reset`, `git clean`, `git rm`, or any command that **discards or rewrites** uncommitted work **without explicit user permission**. Risk of **permanent data loss**.
- If the worktree has unexpected changes, **read and work with them**; do not revert on your own.
- **Manual staging**: the user runs `git add` for what they want to commit. Agents only commit what is **already staged** — do not run `git add` on your own initiative unless the user explicitly asks.

## Code search and discovery

**Tool order:**

1. **Grep** / **Glob** / **Read** — local project code and tests.
2. **Context7 MCP** (or equivalent) — external library / framework documentation when behaviour or APIs matter.
3. **Web search** — general web research, **not** for searching files inside this repo.

## Coding style

- Match existing patterns in `src/excel_analyzer/`; run **`uv run ruff format .`** then **`uv run ruff check .`** (rules in `pyproject.toml`: E, F, I, W; line length 88). Formatting is **not** applied by `check`.
- Prefer explicit errors and small, focused functions; avoid silent `except` and swallowed failures without justification.
- Type hints and Pydantic models should stay consistent with `core/types.py` and existing tools.
- `tools/*.py` files expose only `register_*(mcp, manager)` functions — tool handlers are closures inside them; no business logic lives in `tools/`.

## Testing

- Use **pytest**; async tests use **`pytest-asyncio`** where the code under test is async.
- Keep tests **deterministic**; use temp paths or fixtures instead of hardcoded machine paths.
- When fixing a failing test, fix the **cause** (implementation or wrong expectation), not the signal alone.
- FastMCP wraps all tool exceptions in `mcp.server.fastmcp.exceptions.ToolError` — test error paths with `pytest.raises(ToolError, match=...)`.
- `normalize_formula` strips the leading `=` (tokenizer behaviour) — the returned string does not start with `=`.

## Design and architecture

**Principles**

1. **Efficient output**: structural summaries (headers, types, formula patterns, small samples). Full grid data is **opt-in**.
2. **Unique value threshold**: when listing unique values (e.g. auto-filters), cap at **50**; above that, report **count only**.
3. **Dual workbook loading**: two openpyxl instances per file (formulas vs cached values), typically **`read_only=True`**.
4. **Alias system**: workbooks are referenced by **short alias**, not raw paths.
5. **Read-only**: never modify Excel files on disk.

**Technical notes**

- `read_only=True` limits merged cells and auto-filters; the code may **reload one sheet in normal mode** when needed.
- Cached values (`data_only=True`) reflect the **last save** in Excel; may be empty if the file was built without a full recalc/save cycle.
- `.mcp.json` often needs an **absolute path to `uv`** because some clients start MCPs with a minimal `PATH`.
- `claude mcp list` may **not** list servers defined only in `.mcp.json` — registration via `claude mcp add` can differ.

## Agent workflow (before coding and before “done”)

**1. Identify the task domain**

| Signals | Focus |
|---------|--------|
| MCP tools, FastMCP, server wiring | `server.py`, `tools/*.py`, tool contracts, structured responses |
| Excel / openpyxl / formulas | `core/excel_reader.py`, `core/formula_parser.py`, `core/workbook_manager.py` |
| Graph / cross-workbook | `core/dependency_graph.py`, alias loading order |
| Output shape for LLMs | `infra/formatters.py`, caps and samples |
| Bug / regression | Reproduce, trace, minimal fix; run **ruff format**, **ruff check**, **pytest** |
| New tests | `tests/unit/`, `tests/integration/`, `tests/e2e/` — mirror existing style |

**2. Use documentation when APIs matter**

- For **`openpyxl`**, **`mcp`**, **`pydantic`**, etc., confirm with **current docs** (Context7 MCP when configured) instead of assuming.

**3. Verify before completion**

1. `uv run ruff format .`
2. `uv run ruff check .`
3. `uv run pytest`
4. Read the full output; fix all failures.
5. Only then state that the task is complete.

## Anti-patterns for agents

1. **Claiming “done”** while `ruff format`, `ruff check`, or `pytest` still fails.
2. **Hand-editing** `dependencies` / `dev` groups in `pyproject.toml` instead of **`uv add`** / **`uv remove`**.
3. **Using web search** to find symbols or logic **inside this repo** — use Grep/Glob.
4. **Destructive git** without explicit user approval.
5. **Returning raw sheet dumps** by default — contradicts efficient-output rules.
6. **Ignoring errors** (`except: pass`, bare `except`) without a documented reason.
7. **Guessing openpyxl or MCP behaviour** — verify in docs or small experiments in tests.
8. **Running `git add`** or staging unrelated files without the user asking.

## Debug logging

Enable with **`MCP_EXCEL_DEBUG=1`**. Logs each tool call to:

- `logs/tool_calls.jsonl` — metadata (params, size, duration)
- `logs/tool_responses/` — full response payloads
- Cross-reference via **`response_file`** in the jsonl lines

## Git workflow

- Default branch: **`main`** unless agreed otherwise.
- Meaningful phases should have **dedicated commits** when the user commits.
- **Manual staging** — see [Critical: Git commands restriction](#critical-git-commands-restriction).

## Documentation

| Document | Purpose |
|----------|---------|
| `docs/plan.md` | Architecture, decisions, progress, changelog |
| `docs/debug-logging.md` | Enabling logs and interpreting them |
| `docs/nice-to-have.md` | Future features (e.g. `summarize_data`) |
| `docs/simplification-risks.md` | Simplification risks S1–S8 and mitigations |
