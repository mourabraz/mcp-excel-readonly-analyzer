"""Manages open workbooks with dual loading (formulas + cached values)."""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.workbook import Workbook


@dataclass
class WorkbookEntry:
    alias: str
    path: Path
    file_size_kb: float
    formula_wb: Workbook  # data_only=False — formulas as strings
    value_wb: Workbook  # data_only=True — cached computed values
    sheet_names: list[str] = field(default_factory=list)


class WorkbookManager:
    """Manages the lifecycle of open Excel workbooks."""

    def __init__(self) -> None:
        self._workbooks: dict[str, WorkbookEntry] = {}

    def open(self, file_path: str, alias: str) -> WorkbookEntry:
        """Open an Excel file with dual loading. Returns the entry."""
        if alias in self._workbooks:
            raise ValueError(
                f"Alias '{alias}' is already in use. "
                "Close it first or use a different alias."
            )

        path = Path(file_path).resolve()
        if not path.exists():
            raise FileNotFoundError(f"File not found: {path}")
        if path.suffix.lower() not in (".xlsx", ".xlsm"):
            raise ValueError(
                f"Unsupported format '{path.suffix}'. "
                "Only .xlsx and .xlsm are supported."
            )

        file_size_kb = path.stat().st_size / 1024

        formula_wb = load_workbook(str(path), data_only=False, read_only=True)
        value_wb = load_workbook(str(path), data_only=True, read_only=True)

        entry = WorkbookEntry(
            alias=alias,
            path=path,
            file_size_kb=round(file_size_kb, 1),
            formula_wb=formula_wb,
            value_wb=value_wb,
            sheet_names=formula_wb.sheetnames,
        )
        self._workbooks[alias] = entry
        return entry

    def close(self, alias: str) -> None:
        """Close a workbook and free memory."""
        entry = self._get(alias)
        entry.formula_wb.close()
        entry.value_wb.close()
        del self._workbooks[alias]

    def get(self, alias: str) -> WorkbookEntry:
        """Get an open workbook entry by alias."""
        return self._get(alias)

    def list_all(self) -> list[WorkbookEntry]:
        """List all open workbooks."""
        return list(self._workbooks.values())

    def _get(self, alias: str) -> WorkbookEntry:
        if alias not in self._workbooks:
            open_aliases = (
                ", ".join(self._workbooks.keys()) if self._workbooks else "(none)"
            )
            raise ValueError(
                f"No workbook with alias '{alias}'. Open workbooks: {open_aliases}"
            )
        return self._workbooks[alias]
