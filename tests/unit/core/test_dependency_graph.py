"""Unit tests for core/dependency_graph.py — in-memory graph operations."""

from __future__ import annotations

from excel_analyzer.core.dependency_graph import DependencyGraph

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------


def _k(alias: str, sheet: str, coord: str) -> tuple:
    return (alias, sheet, coord)


# ---------------------------------------------------------------------------
# DependencyGraph — basic operations
# ---------------------------------------------------------------------------


class TestDependencyGraphBasic:
    def test_empty_graph_no_precedents(self):
        g = DependencyGraph()
        assert g.get_precedents(_k("wb", "Sheet1", "A1")) == []

    def test_empty_graph_no_dependents(self):
        g = DependencyGraph()
        assert g.get_dependents(_k("wb", "Sheet1", "A1")) == []

    def test_add_single_dependency(self):
        g = DependencyGraph()
        src = _k("wb", "Sheet1", "B1")
        dep = _k("wb", "Sheet1", "A1")
        g.add_dependency(src, dep)

        prec = g.get_precedents(src)
        assert len(prec) == 1
        assert dep in prec[0]

    def test_reverse_edge_created(self):
        g = DependencyGraph()
        src = _k("wb", "Sheet1", "B1")
        dep = _k("wb", "Sheet1", "A1")
        g.add_dependency(src, dep)

        deps = g.get_dependents(dep)
        assert len(deps) == 1
        assert src in deps[0]

    def test_formula_stored_and_retrieved(self):
        g = DependencyGraph()
        cell = _k("wb", "Sheet1", "C1")
        g.set_formula(cell, "=A1+B1")
        assert g.get_formula(cell) == "=A1+B1"

    def test_formula_missing_returns_none(self):
        g = DependencyGraph()
        assert g.get_formula(_k("wb", "Sheet1", "Z99")) is None


# ---------------------------------------------------------------------------
# BFS — depth and levels
# ---------------------------------------------------------------------------


class TestBFS:
    def _chain_graph(self) -> tuple[DependencyGraph, list]:
        """Build A → B → C → D."""
        g = DependencyGraph()
        cells = [_k("wb", "S", c) for c in ["A1", "B1", "C1", "D1"]]
        g.add_dependency(cells[0], cells[1])
        g.add_dependency(cells[1], cells[2])
        g.add_dependency(cells[2], cells[3])
        return g, cells

    def test_depth_1_returns_one_level(self):
        g, cells = self._chain_graph()
        prec = g.get_precedents(cells[0], depth=1)
        assert len(prec) == 1
        assert cells[1] in prec[0]

    def test_depth_2_returns_two_levels(self):
        g, cells = self._chain_graph()
        prec = g.get_precedents(cells[0], depth=2)
        assert len(prec) == 2
        assert cells[1] in prec[0]
        assert cells[2] in prec[1]

    def test_depth_unlimited_returns_all_levels(self):
        g, cells = self._chain_graph()
        prec = g.get_precedents(cells[0], depth=-1)
        # Levels: [B1], [C1], [D1]
        assert len(prec) == 3

    def test_multiple_direct_precedents_same_level(self):
        g = DependencyGraph()
        target = _k("wb", "S", "C1")
        a = _k("wb", "S", "A1")
        b = _k("wb", "S", "B1")
        g.add_dependency(target, a)
        g.add_dependency(target, b)

        prec = g.get_precedents(target, depth=1)
        assert len(prec) == 1
        assert set(prec[0]) == {a, b}

    def test_dependents_traversal(self):
        g = DependencyGraph()
        a = _k("wb", "S", "A1")
        b = _k("wb", "S", "B1")
        c = _k("wb", "S", "C1")
        g.add_dependency(b, a)
        g.add_dependency(c, b)

        # A1 is used by B1 which is used by C1
        deps = g.get_dependents(a, depth=2)
        flat = [cell for level in deps for cell in level]
        assert b in flat
        assert c in flat


# ---------------------------------------------------------------------------
# Cycle detection
# ---------------------------------------------------------------------------


class TestCycleDetection:
    def test_cycle_does_not_hang(self):
        """A → B → A cycle must terminate without infinite loop."""
        g = DependencyGraph()
        a = _k("wb", "S", "A1")
        b = _k("wb", "S", "B1")
        g.add_dependency(a, b)
        g.add_dependency(b, a)

        # Should not raise or hang
        prec = g.get_precedents(a, depth=-1)
        assert isinstance(prec, list)

    def test_self_reference_does_not_hang(self):
        g = DependencyGraph()
        a = _k("wb", "S", "A1")
        g.add_dependency(a, a)

        prec = g.get_precedents(a, depth=-1)
        assert isinstance(prec, list)

    def test_longer_cycle_terminates(self):
        """A → B → C → A cycle must terminate."""
        g = DependencyGraph()
        cells = [_k("wb", "S", c) for c in ["A1", "B1", "C1"]]
        g.add_dependency(cells[0], cells[1])
        g.add_dependency(cells[1], cells[2])
        g.add_dependency(cells[2], cells[0])

        prec = g.get_precedents(cells[0], depth=-1)
        assert isinstance(prec, list)


# ---------------------------------------------------------------------------
# Cross-sheet dependencies
# ---------------------------------------------------------------------------


class TestCrossSheetDependencies:
    def test_cross_sheet_dependency_recorded(self):
        g = DependencyGraph()
        src = _k("wb", "Calc", "A1")
        dep = _k("wb", "Source", "A1")
        g.add_dependency(src, dep)

        prec = g.get_precedents(src)
        assert len(prec) == 1
        assert dep in prec[0]

    def test_cross_workbook_dependency(self):
        g = DependencyGraph()
        src = _k("wb1", "Sheet1", "A1")
        dep = _k("wb2", "Sheet1", "B1")
        g.add_dependency(src, dep)

        prec = g.get_precedents(src)
        assert dep in prec[0]
        # The dependent in wb2 points back to wb1
        dependents = g.get_dependents(dep)
        assert src in dependents[0]

    def test_multiple_cross_sheet_deps(self):
        g = DependencyGraph()
        calc = _k("wb", "Calc", "Z1")
        src1 = _k("wb", "Source1", "A1")
        src2 = _k("wb", "Source2", "B1")
        g.add_dependency(calc, src1)
        g.add_dependency(calc, src2)

        prec = g.get_precedents(calc)
        assert len(prec) == 1
        assert set(prec[0]) == {src1, src2}
