"""Shared pytest fixtures for all test suites."""

from __future__ import annotations

from pathlib import Path

import pytest
from openpyxl import Workbook
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.worksheet.table import Table, TableStyleInfo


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


@pytest.fixture
def chart_xlsx(tmp_path: Path) -> Path:
    """Create a .xlsx with charts and a table for chart-reading tests.

    Sheet 'Sales':
        A1:C4 data (Month, Revenue, Target) wrapped in Table "SalesTable"
        BarChart "Monthly Revenue" with 2 series, axis titles

    Sheet 'Distribution':
        A1:B3 data (Category, Share)
        PieChart "Split" with 1 series (no axes)
    """
    wb = Workbook()

    # --- Sales sheet with BarChart + Table ---
    ws = wb.active
    ws.title = "Sales"
    ws["A1"] = "Month"
    ws["B1"] = "Revenue"
    ws["C1"] = "Target"
    for i, (m, r, t) in enumerate(
        [("Jan", 100, 120), ("Feb", 200, 180), ("Mar", 150, 160)], start=2
    ):
        ws[f"A{i}"] = m
        ws[f"B{i}"] = r
        ws[f"C{i}"] = t

    tab = Table(displayName="SalesTable", ref="A1:C4")
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium9")
    ws.add_table(tab)

    chart = BarChart()
    chart.title = "Monthly Revenue"
    chart.x_axis.title = "Month"
    chart.y_axis.title = "USD"
    data = Reference(ws, min_col=2, max_col=3, min_row=1, max_row=4)
    cats = Reference(ws, min_col=1, min_row=2, max_row=4)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    ws.add_chart(chart, "E5")

    # --- Distribution sheet with PieChart (no table) ---
    ws2 = wb.create_sheet("Distribution")
    ws2["A1"] = "Category"
    ws2["B1"] = "Share"
    ws2["A2"] = "X"
    ws2["B2"] = 40
    ws2["A3"] = "Y"
    ws2["B3"] = 60

    pie = PieChart()
    pie.title = "Split"
    pie_data = Reference(ws2, min_col=2, min_row=1, max_row=3)
    pie_cats = Reference(ws2, min_col=1, min_row=2, max_row=3)
    pie.add_data(pie_data, titles_from_data=True)
    pie.set_categories(pie_cats)
    ws2.add_chart(pie, "D1")

    path = tmp_path / "charts.xlsx"
    wb.save(str(path))
    return path
