# How to Use MCP Excel Analyzer

This guide covers how to connect the MCP Excel Analyzer server to the three most common clients: **Claude Desktop**, **Cursor**, and **OpenAI Codex CLI**, on both **macOS** and **Windows** (with or without WSL).

## Prerequisites

- **Python >= 3.12**
- **uv** — package and environment manager ([install guide](https://github.com/astral-sh/uv))
- The repository cloned locally and dependencies installed:

```bash
uv sync
```

### Finding the uv path

Some clients start MCP servers with a minimal `PATH` and cannot resolve `uv` by name alone. Use the full path in that case.

| Platform | Typical uv path |
|----------|----------------|
| macOS / Linux | `~/.local/bin/uv` |
| Windows (PowerShell) | `$env:USERPROFILE\.local\bin\uv.exe` |
| WSL (Ubuntu) | `/home/<user>/.local/bin/uv` |

Confirm with:

```bash
which uv          # macOS / Linux / WSL
where uv          # Windows cmd
```

---

## Claude Desktop

### macOS

Config file: `~/Library/Application Support/Claude/claude_desktop_config.json`

```json
{
  "mcpServers": {
    "excel-analyzer": {
      "command": "/Users/<user>/.local/bin/uv",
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

If `uv` is reliably on your `PATH` (e.g. via Homebrew), you can use `"command": "uv"` instead of the absolute path.

### Windows — project on Windows filesystem

Config file: `%APPDATA%\Claude\claude_desktop_config.json`

```json
{
  "mcpServers": {
    "excel-analyzer": {
      "command": "uv",
      "args": [
        "run",
        "--directory",
        "C:\\Users\\<user>\\path\\to\\mcp-excel-analyzer",
        "mcp-excel-analyzer"
      ]
    }
  }
}
```

### Windows — project inside WSL

Claude Desktop is a Windows process; it needs `wsl` to reach the Linux environment.

```json
{
  "mcpServers": {
    "excel-analyzer": {
      "command": "wsl",
      "args": [
        "bash", "-c",
        "/home/<user>/.local/bin/uv run --directory /home/<user>/path/to/mcp-excel-analyzer mcp-excel-analyzer"
      ]
    }
  }
}
```

---

## Cursor

Cursor supports MCP via two locations:

| Scope | File |
|-------|------|
| Global (all projects) | `~/.cursor/mcp.json` (macOS/Linux) or `%USERPROFILE%\.cursor\mcp.json` (Windows) |
| Project-level | `.cursor/mcp.json` in the project root |

After editing the config, go to **Settings → MCP** to verify the server appears as active.

### macOS

```json
{
  "mcpServers": {
    "excel-analyzer": {
      "command": "/Users/<user>/.local/bin/uv",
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

### Windows — project on Windows filesystem

```json
{
  "mcpServers": {
    "excel-analyzer": {
      "command": "uv",
      "args": [
        "run",
        "--directory",
        "C:\\Users\\<user>\\path\\to\\mcp-excel-analyzer",
        "mcp-excel-analyzer"
      ]
    }
  }
}
```

### Windows — project inside WSL, config file in WSL path

When Cursor is connected to the WSL remote extension, the config file lives inside the WSL filesystem (e.g. `/home/<user>/.cursor/mcp.json`) and MCP commands run inside WSL. Use `uv` directly with `python main.py` as the entry point (confirmed working):

```json
{
  "mcpServers": {
    "excel-analyzer": {
      "command": "uv",
      "args": [
        "run",
        "--directory",
        "/home/<user>/path/to/mcp-excel-analyzer",
        "python",
        "main.py"
      ]
    }
  }
}
```

### Windows — project inside WSL, config file in Windows path

When the config is on the Windows side but the project is in WSL, use `wsl`:

```json
{
  "mcpServers": {
    "excel-analyzer": {
      "command": "wsl",
      "args": [
        "bash", "-c",
        "/home/<user>/.local/bin/uv run --directory /home/<user>/path/to/mcp-excel-analyzer mcp-excel-analyzer"
      ]
    }
  }
}
```

---

## Claude Code

Claude Code reads `.mcp.json` from the project root. The repository already ships a working `.mcp.json`; update the paths for your machine.

### macOS / Linux

```json
{
  "mcpServers": {
    "excel-analyzer": {
      "command": "/home/<user>/.local/bin/uv",
      "args": [
        "run",
        "--directory",
        "/home/<user>/path/to/mcp-excel-analyzer",
        "mcp-excel-analyzer"
      ]
    }
  }
}
```

### Windows with WSL

Claude Code runs inside WSL, so Linux paths work directly:

```json
{
  "mcpServers": {
    "excel-analyzer": {
      "command": "/home/<user>/.local/bin/uv",
      "args": [
        "run",
        "--directory",
        "/home/<user>/path/to/mcp-excel-analyzer",
        "mcp-excel-analyzer"
      ]
    }
  }
}
```

> **Note:** `claude mcp list` may not show servers defined only in `.mcp.json`. Use `claude mcp add` if the server does not appear.

---

## OpenAI Codex CLI

### macOS / Linux

Config file: `~/.codex/config.toml`

```toml
[mcp_servers.excel-analyzer]
command = "/Users/<user>/.local/bin/uv"
args = ["run", "--directory", "/path/to/mcp-excel-analyzer", "mcp-excel-analyzer"]
```

### Windows with WSL

```toml
[mcp_servers.excel-analyzer]
command = "wsl"
args = ["bash", "-c", "/home/<user>/.local/bin/uv run --directory /home/<user>/path/to/mcp-excel-analyzer mcp-excel-analyzer"]
```

---

## Summary

| Client | macOS | Windows (native) | Windows + WSL |
|--------|-------|-----------------|---------------|
| Claude Desktop | `uv` (absolute path) | `uv` (absolute path) | `wsl bash -c "..."` |
| Cursor (global config) | `uv` (absolute path) | `uv` (absolute path) | `wsl bash -c "..."` |
| Cursor (WSL remote, config in WSL) | — | — | `uv` directly |
| Claude Code | `uv` (absolute path) | `uv` (absolute path, WSL path) | `uv` (absolute path, WSL path) |
| Codex CLI | `uv` (absolute path) | — | `wsl bash -c "..."` |

The key distinction: clients that run as **Windows processes** (Claude Desktop, Cursor on Windows) need `wsl` to invoke commands in the Linux environment. Clients that run **inside WSL** (Claude Code, Cursor WSL remote) use Linux paths and `uv` directly.
