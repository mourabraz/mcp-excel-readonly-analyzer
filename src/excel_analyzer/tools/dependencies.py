"""MCP tool handlers: dependency mapping (trace, sheet deps, cross-file refs)."""

from __future__ import annotations

from mcp.server.fastmcp import FastMCP

from ..core.dependency_graph import (
    build_graph_for_workbook,
    get_sheet_dependency_map,
)
from ..core.dependency_graph import (
    get_cross_file_references as _get_cross_file_refs,
)
from ..core.types import CrossFileRefInfo, DependencyNode, SheetDependencyEdge
from ..core.workbook_manager import WorkbookManager
from ..infra.debug import log_tool_call
from ..infra.formatters import (
    format_cross_file_references,
    format_dependency_tree,
    format_sheet_dependencies,
)


def register_dependencies(mcp: FastMCP, manager: WorkbookManager) -> None:
    """Register dependency mapping tools on the FastMCP instance."""

    @mcp.tool()
    @log_tool_call("trace_precedents")
    def trace_precedents(alias: str, sheet_name: str, cell: str, depth: int = 1) -> str:
        """Trace what a cell depends on (its precedents).

        Builds a dependency graph and traces backwards from the given cell.

        Args:
            alias: The alias of an open workbook
            sheet_name: Name of the sheet
            cell: Cell reference (e.g. "D2")
            depth: Levels to trace (1=direct, -1=full transitive, default 1)
        """
        entry = manager.get(alias)
        graph = build_graph_for_workbook(entry)
        cell_key = (alias, sheet_name, cell.upper())
        levels = graph.get_precedents(cell_key, depth)

        node_levels = [
            [
                DependencyNode(
                    alias=k[0], sheet=k[1], cell=k[2], formula=graph.get_formula(k)
                )
                for k in level
            ]
            for level in levels
        ]
        return format_dependency_tree(
            f"{sheet_name}!{cell.upper()}", node_levels, "precedents"
        )

    @mcp.tool()
    @log_tool_call("trace_dependents")
    def trace_dependents(alias: str, sheet_name: str, cell: str, depth: int = 1) -> str:
        """Trace what depends on a cell (its dependents).

        Builds a dependency graph and traces forward from the given cell.

        Args:
            alias: The alias of an open workbook
            sheet_name: Name of the sheet
            cell: Cell reference (e.g. "A1")
            depth: Levels to trace (1=direct, -1=full transitive, default 1)
        """
        entry = manager.get(alias)
        graph = build_graph_for_workbook(entry)
        cell_key = (alias, sheet_name, cell.upper())
        levels = graph.get_dependents(cell_key, depth)

        node_levels = [
            [
                DependencyNode(
                    alias=k[0], sheet=k[1], cell=k[2], formula=graph.get_formula(k)
                )
                for k in level
            ]
            for level in levels
        ]
        return format_dependency_tree(
            f"{sheet_name}!{cell.upper()}", node_levels, "dependents"
        )

    @mcp.tool()
    @log_tool_call("get_sheet_dependencies")
    def get_sheet_dependencies(alias: str) -> str:
        """Get the sheet-to-sheet dependency graph for a workbook.

        Shows which sheets reference other sheets and how many formulas
        create each connection.

        Args:
            alias: The alias of an open workbook
        """
        entry = manager.get(alias)
        dep_map = get_sheet_dependency_map(entry)

        edges = [
            SheetDependencyEdge(source_sheet=src, target_sheet=tgt, formula_count=count)
            for src, targets in dep_map.items()
            for tgt, count in targets.items()
        ]
        return format_sheet_dependencies(edges, alias)

    @mcp.tool()
    @log_tool_call("get_cross_file_references")
    def get_cross_file_references() -> str:
        """Scan all open workbooks for cross-file references.

        Finds formulas that reference external files (e.g. =[Book2.xlsx]Sheet1!A1).
        """
        entries = manager.list_all()
        if not entries:
            return "No workbooks are currently open."

        refs = _get_cross_file_refs(entries)
        ref_infos = [
            CrossFileRefInfo(
                source_alias=r.source_alias,
                source_sheet=r.source_sheet,
                source_cell=r.source_cell,
                target_file=r.target_file,
                target_sheet=r.target_sheet,
                target_range=r.target_range,
            )
            for r in refs
        ]
        return format_cross_file_references(ref_infos)
