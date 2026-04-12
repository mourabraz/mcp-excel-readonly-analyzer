"""CLI smoke-test: verify all 18 MCP tools against real Excel files.

Usage:
    mcp-excel-smoke <path>              # single file or folder
    mcp-excel-smoke <path> --debug      # enable MCP_EXCEL_DEBUG
    mcp-excel-smoke <path> --max-files 10 --max-sheets 2
"""

from __future__ import annotations

import argparse
import asyncio
import os
import sys
import time

# Force line-buffered stdout so progress prints flush immediately in non-TTY
# contexts (e.g. WSL background shells, CI pipes).
if not sys.stdout.line_buffering:
    import io

    sys.stdout = io.TextIOWrapper(
        sys.stdout.buffer, encoding=sys.stdout.encoding, line_buffering=True
    )
from collections import defaultdict
from pathlib import Path

from mcp.server.fastmcp import FastMCP

from .core.workbook_manager import WorkbookEntry, WorkbookManager
from .tools.data import register_data
from .tools.dependencies import register_dependencies
from .tools.flow import register_flow
from .tools.formulas import register_formulas
from .tools.lifecycle import register_lifecycle
from .tools.search import register_search
from .tools.structure import register_structure

# ANSI colours
_G = "\033[92m"  # green
_R = "\033[91m"  # red
_Y = "\033[93m"  # yellow
_B = "\033[94m"  # blue
_RST = "\033[0m"

PASS = f"{_G}✓{_RST}"
FAIL = f"{_R}✗{_RST}"
SKIP = f"{_Y}~{_RST}"


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------


def find_xlsx_files(root: Path, max_files: int) -> list[Path]:
    """Find .xlsx / .xlsm files under root recursively, up to max_files."""
    found: list[Path] = []
    for ext in ("*.xlsx", "*.xlsm"):
        for p in sorted(root.rglob(ext)):
            if p.name.startswith("~$"):  # skip Excel temp files
                continue
            found.append(p)
            if len(found) >= max_files:
                return found
    return found


def _find_formula_cell(entry: WorkbookEntry, sheet_name: str) -> str | None:
    """Return coordinate of the first formula cell in a sheet, or None."""
    try:
        ws = entry.formula_wb[sheet_name]
        for row in ws.iter_rows():
            for cell in row:
                if (
                    hasattr(cell, "value")
                    and isinstance(cell.value, str)
                    and cell.value.startswith("=")
                ):
                    return cell.coordinate
    except Exception:
        pass
    return None


def _find_named_range(entry: WorkbookEntry) -> str | None:
    """Return the name of the first defined name in the workbook, or None."""
    try:
        names = list(entry.formula_wb.defined_names.keys())
        return names[0] if names else None
    except Exception:
        return None


# ---------------------------------------------------------------------------
# Runner
# ---------------------------------------------------------------------------


class SmokeRunner:
    def __init__(self, max_sheets: int) -> None:
        self.max_sheets = max_sheets
        self.mgr = WorkbookManager()

        mcp = FastMCP("smoke")
        register_lifecycle(mcp, self.mgr)
        register_structure(mcp, self.mgr)
        register_data(mcp, self.mgr)
        register_formulas(mcp, self.mgr)
        register_dependencies(mcp, self.mgr)
        register_search(mcp, self.mgr)
        register_flow(mcp, self.mgr)
        self._tools = {t.name: t for t in mcp._tool_manager.list_tools()}

        # Stats: tool → {pass, fail, skip, ms}
        self._stats: dict[str, dict] = defaultdict(
            lambda: {"pass": 0, "fail": 0, "skip": 0, "ms": []}
        )

    # ------------------------------------------------------------------
    # Low-level call
    # ------------------------------------------------------------------

    def _call(self, tool_name: str, kwargs: dict) -> tuple[bool, str, float]:
        t0 = time.monotonic()
        try:
            result = asyncio.run(self._tools[tool_name].run(kwargs))
            ms = (time.monotonic() - t0) * 1000
            return True, result or "", ms
        except Exception as exc:
            ms = (time.monotonic() - t0) * 1000
            return False, str(exc), ms

    def run(
        self,
        label: str,
        tool_name: str,
        kwargs: dict,
        *,
        indent: int = 2,
        skip_reason: str | None = None,
    ) -> str | None:
        """Run a tool call, print result, record stats. Return output or None."""
        pad = " " * indent
        if skip_reason:
            print(f"{pad}{SKIP} {label}  (skipped: {skip_reason})")
            self._stats[tool_name]["skip"] += 1
            return None

        ok, output, ms = self._call(tool_name, kwargs)
        ms_str = f"{ms:,.0f} ms"
        if ok:
            print(f"{pad}{PASS} {label}  [{ms_str}]")
            self._stats[tool_name]["pass"] += 1
            self._stats[tool_name]["ms"].append(ms)
        else:
            print(f"{pad}{FAIL} {label}  [{ms_str}]")
            # Print first line of error, indented
            first_line = output.splitlines()[0] if output else "(no message)"
            print(f"{pad}   {_R}{first_line}{_RST}")
            self._stats[tool_name]["fail"] += 1
            self._stats[tool_name]["ms"].append(ms)
        return output if ok else None

    # ------------------------------------------------------------------
    # Per-workbook tools
    # ------------------------------------------------------------------

    def run_on_workbook(self, alias: str) -> None:
        entry = self.mgr.get(alias)
        sheets = entry.sheet_names[: self.max_sheets]

        # Find a formula cell across all sheets upfront (used once for trace tools).
        # trace_precedents / trace_dependents call build_graph_for_workbook internally,
        # which iterates every cell in every sheet — so we call them only once per
        # workbook, not once per sheet.
        trace_sheet: str | None = None
        trace_cell: str | None = None
        for s in entry.sheet_names:
            fc = _find_formula_cell(entry, s)
            if fc:
                trace_sheet, trace_cell = s, fc
                break

        # Overview
        self.run(
            "get_workbook_overview",
            "get_workbook_overview",
            {"alias": alias},
        )

        # Per-sheet (lightweight tools only)
        for sheet in sheets:
            print(f"\n    {_B}Sheet: {sheet!r}{_RST}")
            self.run(
                "inspect_sheet",
                "inspect_sheet",
                {"alias": alias, "sheet_name": sheet},
                indent=6,
            )
            self.run(
                "read_range(A1:E10)",
                "read_range",
                {"alias": alias, "sheet_name": sheet, "range_ref": "A1:E10"},
                indent=6,
            )
            self.run(
                "find_formulas_in_range",
                "find_formulas_in_range",
                {"alias": alias, "sheet_name": sheet},
                indent=6,
            )
            self.run(
                "get_formula_patterns",
                "get_formula_patterns",
                {"alias": alias, "sheet_name": sheet},
                indent=6,
            )

            formula_cell = _find_formula_cell(entry, sheet)
            skip = None if formula_cell else "no formula cell in sheet"
            ref = formula_cell or "—"

            self.run(
                f"read_cell({ref})",
                "read_cell",
                {"alias": alias, "sheet_name": sheet, "cell": formula_cell or "A1"},
                indent=6,
                skip_reason=skip,
            )
            self.run(
                f"get_cell_formula({ref})",
                "get_cell_formula",
                {"alias": alias, "sheet_name": sheet, "cell": formula_cell or "A1"},
                indent=6,
                skip_reason=skip,
            )

        # Trace tools — once per workbook (graph build is expensive on large files)
        print(f"\n    {_B}Trace (once per workbook){_RST}")
        skip_trace = None if trace_cell else "no formula cells in workbook"
        ref = f"{trace_sheet}!{trace_cell}" if trace_cell else "—"
        self.run(
            f"trace_precedents({ref})",
            "trace_precedents",
            {
                "alias": alias,
                "sheet_name": trace_sheet or "",
                "cell": trace_cell or "A1",
            },
            indent=6,
            skip_reason=skip_trace,
        )
        self.run(
            f"trace_dependents({ref})",
            "trace_dependents",
            {
                "alias": alias,
                "sheet_name": trace_sheet or "",
                "cell": trace_cell or "A1",
            },
            indent=6,
            skip_reason=skip_trace,
        )

        # Workbook-level
        print()
        self.run(
            "get_sheet_dependencies",
            "get_sheet_dependencies",
            {"alias": alias},
        )
        self.run(
            "search_values(query='1')",
            "search_values",
            {"alias": alias, "query": "1"},
        )
        self.run(
            "search_formulas(pattern='SUM')",
            "search_formulas",
            {"alias": alias, "pattern": "SUM"},
        )

        nr = _find_named_range(entry)
        self.run(
            f"read_named_range({nr!r})" if nr else "read_named_range",
            "read_named_range",
            {"alias": alias, "name": nr or ""},
            skip_reason=None if nr else "no named ranges",
        )

    # ------------------------------------------------------------------
    # Global tools (all workbooks open)
    # ------------------------------------------------------------------

    def run_global(self) -> None:
        self.run("list_open_workbooks", "list_open_workbooks", {}, indent=2)
        self.run("map_data_flow", "map_data_flow", {}, indent=2)
        self.run("get_cross_file_references", "get_cross_file_references", {}, indent=2)

    # ------------------------------------------------------------------
    # Summary
    # ------------------------------------------------------------------

    def print_summary(self) -> None:
        total_pass = sum(s["pass"] for s in self._stats.values())
        total_fail = sum(s["fail"] for s in self._stats.values())
        total_skip = sum(s["skip"] for s in self._stats.values())
        total_calls = total_pass + total_fail + total_skip

        print(f"\n{'═' * 64}")
        colour = _G if total_fail == 0 else _R
        print(
            f"  {colour}{'PASSED' if total_fail == 0 else 'FAILED'}{_RST}  "
            f"{total_pass} passed · "
            f"{total_fail} failed · "
            f"{total_skip} skipped  "
            f"({total_calls} calls)"
        )
        print(f"{'═' * 64}")

        # Per-tool table
        print(
            f"\n  {'Tool':<32} {'calls':>5}  {'pass':>4}  {'fail':>4}"
            f"  {'skip':>4}  {'avg ms':>8}"
        )
        print(f"  {'─' * 32}  {'─' * 5}  {'─' * 4}  {'─' * 4}  {'─' * 4}  {'─' * 8}")

        for tool_name in sorted(self._stats):
            s = self._stats[tool_name]
            calls = s["pass"] + s["fail"] + s["skip"]
            avg_ms = sum(s["ms"]) / len(s["ms"]) if s["ms"] else 0
            fail_col = f"{_R}{s['fail']:>4}{_RST}" if s["fail"] else f"{'0':>4}"
            print(
                f"  {tool_name:<32} {calls:>5}  {s['pass']:>4}  {fail_col}"
                f"  {s['skip']:>4}  {avg_ms:>7.0f}"
            )

        # Debug log summary — only shown when MCP_EXCEL_DEBUG=1
        if os.environ.get("MCP_EXCEL_DEBUG") == "1":
            import json

            log_file = Path.cwd() / "logs" / "tool_calls.jsonl"
            if log_file.exists():
                lines = log_file.read_text().splitlines()
                calls_log = [json.loads(ln) for ln in lines if ln.strip()]
                if calls_log:
                    total_ms = sum(c.get("duration_ms", 0) for c in calls_log)
                    slowest = max(calls_log, key=lambda c: c.get("duration_ms", 0))
                    print(
                        f"\n  Debug log: {len(calls_log)} call(s)"
                        f" → logs/tool_calls.jsonl"
                    )
                    print(f"  Wall time: {total_ms / 1000:.1f}s total")
                    print(
                        f"  Slowest:   {slowest['tool']}"
                        f" — {slowest['duration_ms']:.0f} ms"
                    )


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------


def main(argv: list[str] | None = None) -> None:
    parser = argparse.ArgumentParser(
        prog="mcp-excel-smoke",
        description="Smoke-test all 18 MCP tools against Excel file(s).",
    )
    parser.add_argument(
        "path",
        type=Path,
        help="Path to a single .xlsx/.xlsm file or a directory",
    )
    parser.add_argument(
        "--debug",
        action="store_true",
        default=False,
        help="Enable MCP_EXCEL_DEBUG (writes logs/ directory)",
    )
    parser.add_argument(
        "--max-files",
        type=int,
        default=20,
        metavar="N",
        help="Max files to open when PATH is a directory (default 20)",
    )
    parser.add_argument(
        "--max-sheets",
        type=int,
        default=3,
        metavar="N",
        help="Max sheets to test per workbook (default 3)",
    )
    args = parser.parse_args(argv)

    if args.debug:
        os.environ["MCP_EXCEL_DEBUG"] = "1"
    else:
        os.environ.setdefault("MCP_EXCEL_DEBUG", "0")

    target = args.path.resolve()
    if not target.exists():
        print(f"{FAIL} Path not found: {target}", file=sys.stderr)
        sys.exit(1)

    # Collect files
    if target.is_file():
        if target.suffix.lower() not in (".xlsx", ".xlsm"):
            print(f"{FAIL} Not an Excel file: {target.name}", file=sys.stderr)
            sys.exit(1)
        files = [target]
    else:
        files = find_xlsx_files(target, args.max_files)
        if not files:
            print(f"{FAIL} No .xlsx/.xlsm files found under {target}", file=sys.stderr)
            sys.exit(1)

    runner = SmokeRunner(max_sheets=args.max_sheets)

    # --- Open all files ---
    print(f"\n{_B}Opening {len(files)} file(s)…{_RST}")
    aliases: list[str] = []
    for i, path in enumerate(files):
        alias = f"wb{i}" if len(files) > 1 else "wb"
        ok, output, ms = runner._call(
            "open_workbook", {"file_path": str(path), "alias": alias}
        )
        label = f"open {path.name!r} → {alias!r}"
        ms_str = f"{ms:,.0f} ms"
        if ok:
            print(f"  {PASS} {label}  [{ms_str}]")
            runner._stats["open_workbook"]["pass"] += 1
            runner._stats["open_workbook"]["ms"].append(ms)
            aliases.append(alias)
        else:
            first_line = output.splitlines()[0] if output else "(no message)"
            print(f"  {FAIL} {label}  [{ms_str}]")
            print(f"     {_R}{first_line}{_RST}")
            runner._stats["open_workbook"]["fail"] += 1

    if not aliases:
        print(f"\n{_R}No files opened — aborting.{_RST}", file=sys.stderr)
        sys.exit(1)

    # --- Per-workbook tests ---
    for alias in aliases:
        entry = runner.mgr.get(alias)
        print(f"\n{'─' * 64}")
        print(
            f"  {_B}{alias}{_RST}  {entry.path.name}"
            f"  ({entry.file_size_kb:.0f} KB, {len(entry.sheet_names)} sheets)"
        )
        print("─" * 64)
        runner.run_on_workbook(alias)

    # --- Global tests (all workbooks open) ---
    print(f"\n{'─' * 64}")
    print(f"  {_B}Global tools{_RST}  ({len(aliases)} workbook(s) open)")
    print("─" * 64)
    runner.run_global()

    # --- Close all ---
    print(f"\n{_B}Closing…{_RST}")
    for alias in aliases:
        ok, _, ms = runner._call("close_workbook", {"alias": alias})
        ms_str = f"{ms:,.0f} ms"
        icon = PASS if ok else FAIL
        print(f"  {icon} close {alias!r}  [{ms_str}]")
        key = "pass" if ok else "fail"
        runner._stats["close_workbook"][key] += 1
        runner._stats["close_workbook"]["ms"].append(ms)

    # --- Summary ---
    runner.print_summary()

    # Exit 1 if any failures
    failed = sum(s["fail"] for s in runner._stats.values())
    sys.exit(1 if failed else 0)


if __name__ == "__main__":
    main()
