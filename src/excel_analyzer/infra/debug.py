"""Debug logging for MCP tool calls.

Activated by setting the environment variable MCP_EXCEL_DEBUG=1.
Logs tool call metadata to logs/tool_calls.jsonl and full response
content to logs/tool_responses/<timestamp>_<tool_name>.md.
"""

from __future__ import annotations

import functools
import json
import os
import time
from datetime import datetime, timezone
from pathlib import Path

# Resolve log directory relative to the project root (where pyproject.toml lives)
# File is at src/excel_analyzer/infra/debug.py → 4 levels up = project root
_APP_DIR = Path(__file__).resolve().parent.parent.parent.parent
_LOG_DIR = _APP_DIR / "logs"
_RESPONSES_DIR = _LOG_DIR / "tool_responses"


def is_debug_enabled() -> bool:
    """Check if debug logging is active."""
    return os.environ.get("MCP_EXCEL_DEBUG", "").strip() in ("1", "true", "yes")


def _ensure_log_dirs() -> None:
    """Create log directories if they don't exist."""
    _LOG_DIR.mkdir(exist_ok=True)
    _RESPONSES_DIR.mkdir(exist_ok=True)


def _estimate_tokens(text: str) -> int:
    """Rough token estimate for Claude (~4 chars per token)."""
    return len(text) // 4


def _safe_params(params: dict) -> dict:
    """Make params JSON-serializable (truncate large values)."""
    safe = {}
    for k, v in params.items():
        if isinstance(v, str) and len(v) > 200:
            safe[k] = v[:200] + "..."
        else:
            safe[k] = v
    return safe


def log_tool_call(tool_name: str):
    """Decorator that logs tool call metadata and full response content.

    Usage:
        @log_tool_call("read_range")
        def read_range(alias, sheet_name, range_ref, ...) -> str:
            ...
    """

    def decorator(func):
        @functools.wraps(func)
        def wrapper(*args, **kwargs):
            if not is_debug_enabled():
                return func(*args, **kwargs)

            _ensure_log_dirs()

            # Capture params from kwargs (MCP tools use keyword args)
            params = _safe_params(kwargs) if kwargs else {}

            start = time.monotonic()
            try:
                result = func(*args, **kwargs)
                error = None
            except Exception as e:
                result = None
                error = str(e)
                raise
            finally:
                duration_ms = round((time.monotonic() - start) * 1000)

                now = datetime.now(timezone.utc)
                ts = now.strftime("%Y-%m-%dT%H:%M:%S")
                ts_file = now.strftime("%Y-%m-%dT%H-%M-%S")

                response_text = (
                    result if isinstance(result, str) else str(result) if result else ""
                )
                response_chars = len(response_text)
                estimated_tokens = _estimate_tokens(response_text)

                response_filename = f"{ts_file}_{tool_name}.md"
                response_path = _RESPONSES_DIR / response_filename
                response_path.write_text(response_text, encoding="utf-8")

                entry = {
                    "ts": ts,
                    "tool": tool_name,
                    "params": params,
                    "response_chars": response_chars,
                    "estimated_tokens": estimated_tokens,
                    "duration_ms": duration_ms,
                    "response_file": response_filename,
                }
                if error:
                    entry["error"] = error

                jsonl_path = _LOG_DIR / "tool_calls.jsonl"
                with open(jsonl_path, "a", encoding="utf-8") as f:
                    f.write(json.dumps(entry, ensure_ascii=False) + "\n")

            return result

        return wrapper

    return decorator
