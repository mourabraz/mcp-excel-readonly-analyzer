"""Formula tokenization, reference extraction, and pattern detection."""

from __future__ import annotations

import re
from dataclasses import dataclass

from openpyxl.formula import Tokenizer


@dataclass
class Reference:
    """A cell or range reference extracted from a formula."""

    ref_type: str  # "same_sheet", "cross_sheet", "cross_file"
    file_name: str | None
    sheet_name: str | None
    cell_range: str
    raw: str  # Original token value


def parse_formula(formula: str, source_sheet: str | None = None) -> list[Reference]:
    """Extract all cell/range references from a formula.

    Args:
        formula: The formula string (with or without leading =)
        source_sheet: The sheet the formula lives in (for context)

    Returns:
        List of Reference objects
    """
    if not formula:
        return []

    try:
        tok = Tokenizer(formula)
    except Exception:
        return _fallback_parse(formula)

    refs: list[Reference] = []
    seen: set[str] = set()

    for token in tok.items:
        if token.subtype != "RANGE":
            continue
        raw = token.value
        if raw in seen:
            continue
        seen.add(raw)

        ref = _parse_reference(raw)
        refs.append(ref)

    return refs


def extract_functions(formula: str) -> list[str]:
    """Extract function names used in a formula."""
    if not formula:
        return []
    try:
        tok = Tokenizer(formula)
        return [
            t.value.rstrip("(")
            for t in tok.items
            if t.type == "FUNC" and t.subtype == "OPEN"
        ]
    except Exception:
        # Fallback: regex
        return re.findall(r"([A-Z_][A-Z0-9_.]*)\s*\(", formula.upper())


def normalize_formula(formula: str, row_number: int) -> str:
    """Replace row numbers in a formula with {r} to detect repeating patterns.

    Example: =B2+C2 with row_number=2 → =B{r}+C{r}
    """
    if not formula:
        return formula

    # Replace the specific row number with {r}, but only in cell references
    # Match patterns like A2, $A2, A$2, $A$2, AA2, Sheet!A2 etc.
    # Avoid replacing numbers inside function args like VLOOKUP(...,3,FALSE)
    try:
        tok = Tokenizer(formula)
        result_parts: list[str] = []
        for token in tok.items:
            if token.subtype == "RANGE":
                normalized = _normalize_ref_row(token.value, row_number)
                result_parts.append(normalized)
            else:
                result_parts.append(token.value)
        return "".join(result_parts)
    except Exception:
        return formula


def _parse_reference(raw: str) -> Reference:
    """Parse a raw reference token into a Reference object.

    Handles:
        A1, A1:B10              → same_sheet
        Sheet1!A1:B10           → cross_sheet
        [Book.xlsx]Sheet1!A1    → cross_file
        'Sheet Name'!A1         → cross_sheet (quoted)
    """
    file_name = None
    sheet_name = None
    cell_range = raw

    # Cross-file: [filename]sheet!range
    cross_file_match = re.match(r"\[(.+?)\](.+?)!(.+)", raw)
    if cross_file_match:
        file_name = cross_file_match.group(1)
        sheet_name = cross_file_match.group(2).strip("'")
        cell_range = cross_file_match.group(3)
        return Reference("cross_file", file_name, sheet_name, cell_range, raw)

    # Cross-sheet: sheet!range or 'sheet name'!range
    cross_sheet_match = re.match(r"'?(.+?)'?!(.+)", raw)
    if cross_sheet_match:
        sheet_name = cross_sheet_match.group(1)
        cell_range = cross_sheet_match.group(2)
        return Reference("cross_sheet", None, sheet_name, cell_range, raw)

    # Same sheet
    return Reference("same_sheet", None, None, cell_range, raw)


def _normalize_ref_row(ref: str, row_number: int) -> str:
    """Replace a specific row number in a cell reference with {r}."""
    row_str = str(row_number)
    # Match cell refs like A2, $A$2, AA2 — replace the row part.
    # Optional $, letters, optional $, then the row number (not followed by digits).
    return re.sub(
        r"(\$?[A-Z]+\$?)" + row_str + r"(?![0-9])",
        r"\g<1>{r}",
        ref,
    )


def _fallback_parse(formula: str) -> list[Reference]:
    """Regex fallback for when the tokenizer fails."""
    refs: list[Reference] = []
    # Match cell refs: optional [file]sheet! prefix, then A1-style ref
    pattern = (
        r"(?:\[([^\]]+)\])?(?:'?([^'!]+)'?!)?"
        r"\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?"
    )
    for m in re.finditer(pattern, formula):
        file_name = m.group(1)
        sheet_name = m.group(2)
        col1, row1 = m.group(3), m.group(4)
        col2, row2 = m.group(5), m.group(6)
        cell_range = f"{col1}{row1}"
        if col2 and row2:
            cell_range += f":{col2}{row2}"
        raw = m.group(0)

        if file_name:
            ref_type = "cross_file"
        elif sheet_name:
            ref_type = "cross_sheet"
        else:
            ref_type = "same_sheet"

        refs.append(Reference(ref_type, file_name, sheet_name, cell_range, raw))
    return refs
