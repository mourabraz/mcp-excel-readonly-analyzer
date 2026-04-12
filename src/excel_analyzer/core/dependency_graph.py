"""Build and query dependency graphs between cells, sheets, and files."""

from __future__ import annotations

from collections import defaultdict, deque
from dataclasses import dataclass, field

from .formula_parser import parse_formula
from .workbook_manager import WorkbookEntry

# Cell key: (alias, sheet_name, coordinate) — unique across workbooks
CellKey = tuple[str, str, str]


@dataclass
class DependencyGraph:
    """Directed graph of cell dependencies.

    forward[cell] = set of cells that `cell` depends on (precedents)
    reverse[cell] = set of cells that depend on `cell` (dependents)
    """

    forward: dict[CellKey, set[CellKey]] = field(
        default_factory=lambda: defaultdict(set)
    )
    reverse: dict[CellKey, set[CellKey]] = field(
        default_factory=lambda: defaultdict(set)
    )
    _formulas: dict[CellKey, str] = field(default_factory=dict)

    def add_dependency(self, source: CellKey, depends_on: CellKey) -> None:
        """Record that `source` depends on `depends_on`."""
        self.forward[source].add(depends_on)
        self.reverse[depends_on].add(source)

    def set_formula(self, cell: CellKey, formula: str) -> None:
        self._formulas[cell] = formula

    def get_formula(self, cell: CellKey) -> str | None:
        return self._formulas.get(cell)

    def get_precedents(self, cell: CellKey, depth: int = 1) -> list[list[CellKey]]:
        """BFS: what does this cell depend on? Returns levels grouped by depth."""
        return self._bfs(cell, self.forward, depth)

    def get_dependents(self, cell: CellKey, depth: int = 1) -> list[list[CellKey]]:
        """BFS: what depends on this cell? Returns levels grouped by depth."""
        return self._bfs(cell, self.reverse, depth)

    def _bfs(
        self,
        start: CellKey,
        adjacency: dict[CellKey, set[CellKey]],
        max_depth: int,
    ) -> list[list[CellKey]]:
        """BFS with depth limit and cycle detection."""
        if max_depth == -1:
            max_depth = 100  # Safety cap for full transitive

        visited: set[CellKey] = {start}
        queue: deque[tuple[CellKey, int]] = deque()
        levels: list[list[CellKey]] = []

        # Seed with direct neighbors
        for neighbor in adjacency.get(start, set()):
            if neighbor not in visited:
                queue.append((neighbor, 1))
                visited.add(neighbor)

        current_depth = 0
        current_level: list[CellKey] = []

        while queue:
            cell, depth = queue.popleft()
            if depth > max_depth:
                break

            if depth != current_depth:
                if current_level:
                    levels.append(current_level)
                current_level = []
                current_depth = depth

            current_level.append(cell)

            for neighbor in adjacency.get(cell, set()):
                if neighbor not in visited:
                    visited.add(neighbor)
                    queue.append((neighbor, depth + 1))

        if current_level:
            levels.append(current_level)

        return levels


def build_graph_for_workbook(entry: WorkbookEntry) -> DependencyGraph:
    """Build a dependency graph for all sheets in a workbook."""
    graph = DependencyGraph()
    alias = entry.alias

    for sheet_name in entry.sheet_names:
        ws = entry.formula_wb[sheet_name]
        max_row = ws.max_row or 0
        max_col = ws.max_column or 0

        for row in ws.iter_rows(min_row=1, max_row=max_row, min_col=1, max_col=max_col):
            for cell in row:
                if (
                    not hasattr(cell, "coordinate")
                    or not isinstance(cell.value, str)
                    or not cell.value.startswith("=")
                ):
                    continue

                source_key: CellKey = (alias, sheet_name, cell.coordinate)
                graph.set_formula(source_key, cell.value)

                refs = parse_formula(cell.value, source_sheet=sheet_name)
                for ref in refs:
                    target_sheet = ref.sheet_name or sheet_name
                    # Expand range references to individual cells? No — too expensive.
                    # Use the range as-is for the graph. This means A1:A10 is one node.
                    target_key: CellKey = (alias, target_sheet, ref.cell_range)
                    graph.add_dependency(source_key, target_key)

    return graph


def get_sheet_dependency_map(entry: WorkbookEntry) -> dict[str, dict[str, int]]:
    """Build a sheet-to-sheet dependency map with formula counts per edge.

    Returns: {source_sheet: {target_sheet: formula_count}}
    """
    deps: dict[str, dict[str, int]] = defaultdict(lambda: defaultdict(int))

    for sheet_name in entry.sheet_names:
        ws = entry.formula_wb[sheet_name]
        max_row = ws.max_row or 0
        max_col = ws.max_column or 0

        for row in ws.iter_rows(min_row=1, max_row=max_row, min_col=1, max_col=max_col):
            for cell in row:
                if (
                    not hasattr(cell, "coordinate")
                    or not isinstance(cell.value, str)
                    or not cell.value.startswith("=")
                ):
                    continue

                refs = parse_formula(cell.value, source_sheet=sheet_name)
                for ref in refs:
                    if ref.ref_type == "cross_sheet" and ref.sheet_name:
                        deps[sheet_name][ref.sheet_name] += 1

    return dict(deps)


@dataclass
class CrossFileRef:
    source_alias: str
    source_sheet: str
    source_cell: str
    target_file: str
    target_sheet: str | None
    target_range: str


def get_cross_file_references(entries: list[WorkbookEntry]) -> list[CrossFileRef]:
    """Scan all open workbooks for cross-file references."""
    results: list[CrossFileRef] = []

    for entry in entries:
        for sheet_name in entry.sheet_names:
            ws = entry.formula_wb[sheet_name]
            max_row = ws.max_row or 0
            max_col = ws.max_column or 0

            for row in ws.iter_rows(
                min_row=1, max_row=max_row, min_col=1, max_col=max_col
            ):
                for cell in row:
                    if (
                        not hasattr(cell, "coordinate")
                        or not isinstance(cell.value, str)
                        or not cell.value.startswith("=")
                    ):
                        continue

                    refs = parse_formula(cell.value, source_sheet=sheet_name)
                    for ref in refs:
                        if ref.ref_type == "cross_file" and ref.file_name:
                            results.append(
                                CrossFileRef(
                                    source_alias=entry.alias,
                                    source_sheet=sheet_name,
                                    source_cell=cell.coordinate,
                                    target_file=ref.file_name,
                                    target_sheet=ref.sheet_name,
                                    target_range=ref.cell_range,
                                )
                            )

    return results


@dataclass
class DataFlowMap:
    """Classification of sheets by their role in the data flow."""

    input_sheets: list[DataFlowSheet]
    processing_sheets: list[DataFlowSheet]
    output_sheets: list[DataFlowSheet]
    isolated_sheets: list[str]
    edges: list[DataFlowEdge]
    cross_file_summary: list[CrossFileSummary]


@dataclass
class DataFlowSheet:
    name: str
    role: str  # input, processing, output
    row_count: int
    col_count: int
    formula_count: int
    references_to: list[str]  # sheets this one references
    referenced_by: list[str]  # sheets that reference this one


@dataclass
class DataFlowEdge:
    source: str
    target: str
    formula_count: int


@dataclass
class CrossFileSummary:
    source_sheet: str
    target_file: str
    target_sheet: str | None
    ref_count: int


def build_data_flow_map(entries: list[WorkbookEntry]) -> DataFlowMap:
    """Build a complete data flow map across all open workbooks.

    Classifies sheets as input/processing/output/isolated based on
    their cross-sheet reference patterns.
    """
    # references_to[sheet] = set of sheets it references
    # referenced_by[sheet] = set of sheets that reference it
    all_sheets: dict[str, dict] = {}  # key: "alias/sheet"
    references_to: dict[str, set[str]] = defaultdict(set)
    referenced_by: dict[str, set[str]] = defaultdict(set)
    edge_counts: dict[tuple[str, str], int] = defaultdict(int)
    formula_counts: dict[str, int] = defaultdict(int)

    for entry in entries:
        dep_map = get_sheet_dependency_map(entry)

        for sheet_name in entry.sheet_names:
            key = f"{entry.alias}/{sheet_name}" if len(entries) > 1 else sheet_name
            ws = entry.formula_wb[sheet_name]
            all_sheets[key] = {
                "name": sheet_name,
                "alias": entry.alias,
                "row_count": ws.max_row or 0,
                "col_count": ws.max_column or 0,
            }

            # Count formulas in this sheet
            for row in ws.iter_rows(
                min_row=1,
                max_row=ws.max_row or 0,
                min_col=1,
                max_col=ws.max_column or 0,
            ):
                for cell in row:
                    if (
                        hasattr(cell, "value")
                        and isinstance(cell.value, str)
                        and cell.value.startswith("=")
                    ):
                        formula_counts[key] += 1

        for src_sheet, targets in dep_map.items():
            src_key = f"{entry.alias}/{src_sheet}" if len(entries) > 1 else src_sheet
            for tgt_sheet, count in targets.items():
                tgt_key = (
                    f"{entry.alias}/{tgt_sheet}" if len(entries) > 1 else tgt_sheet
                )
                references_to[src_key].add(tgt_key)
                referenced_by[tgt_key].add(src_key)
                edge_counts[(src_key, tgt_key)] = count

    # Classify sheets
    input_sheets: list[DataFlowSheet] = []
    processing_sheets: list[DataFlowSheet] = []
    output_sheets: list[DataFlowSheet] = []
    isolated_sheets: list[str] = []

    for key, info in all_sheets.items():
        refs_to = references_to.get(key, set())
        refs_by = referenced_by.get(key, set())
        has_outgoing = len(refs_to) > 0  # references other sheets
        has_incoming = len(refs_by) > 0  # referenced by other sheets

        sheet_data = DataFlowSheet(
            name=key,
            role="",
            row_count=info["row_count"],
            col_count=info["col_count"],
            formula_count=formula_counts.get(key, 0),
            references_to=sorted(refs_to),
            referenced_by=sorted(refs_by),
        )

        if has_outgoing and has_incoming:
            sheet_data.role = "processing"
            processing_sheets.append(sheet_data)
        elif has_incoming and not has_outgoing:
            sheet_data.role = "input"
            input_sheets.append(sheet_data)
        elif has_outgoing and not has_incoming:
            sheet_data.role = "output"
            output_sheets.append(sheet_data)
        else:
            isolated_sheets.append(key)

    # Build edges
    edges = [
        DataFlowEdge(source=src, target=tgt, formula_count=count)
        for (src, tgt), count in sorted(edge_counts.items(), key=lambda x: -x[1])
    ]

    # Cross-file summary
    cross_file_summary: list[CrossFileSummary] = []
    all_cross_refs = get_cross_file_references(entries)
    if all_cross_refs:
        cf_groups: dict[tuple, int] = defaultdict(int)
        for r in all_cross_refs:
            cf_key = (r.source_sheet, r.target_file, r.target_sheet)
            cf_groups[cf_key] += 1
        cross_file_summary = [
            CrossFileSummary(
                source_sheet=k[0], target_file=k[1], target_sheet=k[2], ref_count=v
            )
            for k, v in sorted(cf_groups.items(), key=lambda x: -x[1])
        ]

    return DataFlowMap(
        input_sheets=input_sheets,
        processing_sheets=processing_sheets,
        output_sheets=output_sheets,
        isolated_sheets=isolated_sheets,
        edges=edges,
        cross_file_summary=cross_file_summary,
    )
