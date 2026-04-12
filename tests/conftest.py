"""Shared pytest fixtures for all test suites."""

from __future__ import annotations

from pathlib import Path

import pytest
from openpyxl import Workbook


@pytest.fixture
def simple_xlsx(tmp_path: Path) -> Path:
    """Create a minimal .xlsx file for testing.

    Sheet 'Data':
        Row 1: headers — Name, Value, Formula
        Row 2: Alice, 10, =B2*2
        Row 3: Bob, 20, =B3*2

    Sheet 'Info':
        A1: Title
        A2: Test Workbook
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"

    ws["A1"] = "Name"
    ws["B1"] = "Value"
    ws["C1"] = "Formula"
    ws["A2"] = "Alice"
    ws["B2"] = 10
    ws["C2"] = "=B2*2"
    ws["A3"] = "Bob"
    ws["B3"] = 20
    ws["C3"] = "=B3*2"

    ws2 = wb.create_sheet("Info")
    ws2["A1"] = "Title"
    ws2["A2"] = "Test Workbook"

    path = tmp_path / "simple.xlsx"
    wb.save(str(path))
    return path


@pytest.fixture
def cross_sheet_xlsx(tmp_path: Path) -> Path:
    """Create a .xlsx with cross-sheet formulas for dependency tests.

    Sheet 'Source': A1=100, A2=200
    Sheet 'Calc': A1=Source!A1+Source!A2
    """
    wb = Workbook()
    ws_src = wb.active
    ws_src.title = "Source"
    ws_src["A1"] = 100
    ws_src["A2"] = 200

    ws_calc = wb.create_sheet("Calc")
    ws_calc["A1"] = "=Source!A1+Source!A2"

    path = tmp_path / "cross_sheet.xlsx"
    wb.save(str(path))
    return path
