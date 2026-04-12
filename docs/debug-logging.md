# Debug logging — analysing tool calls

## Purpose

Analyse MCP server behaviour: what each tool receives, what it returns,
how much content is sent to the LLM, and the estimated token impact. Useful for:
- Optimising tool output (reducing unnecessary tokens)
- Identifying slow tools or oversized responses
- Comparing content sent across tool calls
- Debugging during development

## How to enable

Set the environment variable `MCP_EXCEL_DEBUG=1` before starting the server:

```bash
# In the terminal
MCP_EXCEL_DEBUG=1 uv run mcp-excel-analyzer

# In .mcp.json (for Claude Code)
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

When disabled (default), the decorator has no effect — zero overhead.

## Log layout

```
logs/
├── tool_calls.jsonl                    # Index (one line per call)
└── tool_responses/                     # Full response bodies
    ├── 2026-04-08T19-30-12_inspect_sheet.md
    ├── 2026-04-08T19-30-15_read_range.md
    └── ...
```

### tool_calls.jsonl — index

Each line is a JSON object with:

| Field | Type | Description |
|-------|------|-------------|
| `ts` | string | UTC timestamp (ISO 8601) |
| `tool` | string | Tool name invoked |
| `params` | object | Parameters received (long values truncated to 200 chars) |
| `response_chars` | int | Response size in characters |
| `estimated_tokens` | int | Token estimate (~chars/4, rough for Claude) |
| `duration_ms` | int | Execution time in milliseconds |
| `response_file` | string | Filename of the full response |
| `error` | string | Error message (only if the tool failed) |

Example:
```json
{"ts": "2026-04-08T19:57:19", "tool": "inspect_sheet", "params": {"alias": "dgr", "sheet_name": "RESUMO RE"}, "response_chars": 1697, "estimated_tokens": 424, "duration_ms": 463, "response_file": "2026-04-08T19-57-19_inspect_sheet.md"}
```

### tool_responses/ — full content

Each `.md` file contains exactly the text the tool returned — i.e.
exactly what the LLM received. Cross-reference via the
`response_file` field in the jsonl.

## Technical implementation

### `@log_tool_call` decorator

File: `src/excel_analyzer/debug.py`

Uses a Python decorator wrapping each tool function in `server.py`:

```python
@mcp.tool()
@log_tool_call("inspect_sheet")
def inspect_sheet(alias: str, sheet_name: str, ...) -> str:
    ...
```

The decorator:
1. Checks `MCP_EXCEL_DEBUG=1` — if not set, runs the function directly (zero overhead)
2. Captures kwargs (named parameters, as the MCP invokes tools)
3. Measures execution time with `time.monotonic()`
4. Writes the full response to `logs/tool_responses/`
5. Appends one line to `logs/tool_calls.jsonl`
6. If the tool raises, logs the error and re-raises

### Note on stdio

The MCP uses stdin/stdout. Logging **never** uses `print()` or stdout —
it writes directly to files so the protocol is not disturbed.

## Analysis examples

### Session summary
```bash
cat logs/tool_calls.jsonl | python3 -m json.tool --no-ensure-ascii
```

### Tools by token usage
```bash
cat logs/tool_calls.jsonl | python3 -c "
import json, sys
lines = [json.loads(l) for l in sys.stdin]
for l in sorted(lines, key=lambda x: -x['estimated_tokens']):
    print(f'{l[\"estimated_tokens\"]:>6} tokens | {l[\"duration_ms\"]:>6}ms | {l[\"tool\"]}')" 
```

### Specific response body
```bash
cat logs/tool_responses/2026-04-08T19-57-19_inspect_sheet.md
```

### Clear logs
```bash
rm -rf logs/tool_calls.jsonl logs/tool_responses/
```

## Note on `.gitignore`

The `logs/` directory is in `.gitignore` — logs are never committed.
