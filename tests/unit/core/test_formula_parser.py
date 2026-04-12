"""Unit tests for core/formula_parser.py — pure functions, no I/O."""

from __future__ import annotations

from excel_analyzer.core.formula_parser import (
    extract_functions,
    normalize_formula,
    parse_formula,
)


class TestParseFormula:
    def test_empty_string_returns_empty(self):
        assert parse_formula("") == []

    def test_simple_same_sheet_ref(self):
        refs = parse_formula("=A1+B2")
        assert len(refs) == 2
        assert all(r.ref_type == "same_sheet" for r in refs)
        cell_ranges = {r.cell_range for r in refs}
        assert cell_ranges == {"A1", "B2"}

    def test_cross_sheet_ref(self):
        refs = parse_formula("=Sheet2!A1")
        assert len(refs) == 1
        ref = refs[0]
        assert ref.ref_type == "cross_sheet"
        assert ref.sheet_name == "Sheet2"
        assert ref.cell_range == "A1"

    def test_cross_sheet_ref_with_spaces(self):
        refs = parse_formula("='My Sheet'!B5")
        assert len(refs) == 1
        ref = refs[0]
        assert ref.ref_type == "cross_sheet"
        assert ref.cell_range == "B5"

    def test_cross_file_ref(self):
        refs = parse_formula("=[Budget.xlsx]Sheet1!C3")
        assert len(refs) == 1
        ref = refs[0]
        assert ref.ref_type == "cross_file"
        assert ref.file_name == "Budget.xlsx"
        assert ref.sheet_name == "Sheet1"
        assert ref.cell_range == "C3"

    def test_range_ref(self):
        refs = parse_formula("=SUM(A1:A10)")
        assert len(refs) == 1
        assert refs[0].cell_range == "A1:A10"

    def test_duplicate_refs_deduplicated(self):
        # Same ref used twice in a formula should appear once
        refs = parse_formula("=A1+A1")
        assert len(refs) == 1

    def test_no_refs_in_constant_formula(self):
        refs = parse_formula("=42")
        assert refs == []

    def test_mixed_formula(self):
        refs = parse_formula("=SUM(A1:A5)+Sheet2!B1")
        ref_types = {r.ref_type for r in refs}
        assert "same_sheet" in ref_types
        assert "cross_sheet" in ref_types


class TestExtractFunctions:
    def test_empty_returns_empty(self):
        assert extract_functions("") == []

    def test_simple_sum(self):
        funcs = extract_functions("=SUM(A1:A10)")
        assert "SUM" in funcs

    def test_nested_functions(self):
        funcs = extract_functions("=IF(SUM(A1:A5)>0,1,0)")
        assert "IF" in funcs
        assert "SUM" in funcs

    def test_vlookup(self):
        funcs = extract_functions("=VLOOKUP(A1,B1:C10,2,FALSE)")
        assert "VLOOKUP" in funcs

    def test_networkdays(self):
        funcs = extract_functions("=NETWORKDAYS(A1,B1)")
        assert "NETWORKDAYS" in funcs

    def test_no_functions_in_simple_ref(self):
        funcs = extract_functions("=A1+B2")
        assert funcs == []


class TestNormalizeFormula:
    def test_simple_row_replaced(self):
        result = normalize_formula("=A2+B2", row_number=2)
        # The tokenizer strips the leading '='; check both refs are normalized
        assert "A{r}" in result
        assert "B{r}" in result

    def test_different_row(self):
        result = normalize_formula("=A10*B10", row_number=10)
        assert "A{r}" in result
        assert "B{r}" in result

    def test_row_not_replaced_if_wrong_row(self):
        # Row 3 should NOT be replaced when normalizing row 2
        result = normalize_formula("=A2+B3", row_number=2)
        assert "A{r}" in result
        assert "B3" in result

    def test_empty_formula_unchanged(self):
        assert normalize_formula("", 1) == ""

    def test_cross_sheet_ref_normalized(self):
        result = normalize_formula("=Sheet2!A5", row_number=5)
        # The row part of cross-sheet refs should also be normalized
        assert "{r}" in result

    def test_function_arg_not_normalized(self):
        # VLOOKUP(..., 2, FALSE) — the "2" is a column index, not a row ref
        # The tokenizer correctly ignores it (it's not a RANGE token)
        result = normalize_formula("=VLOOKUP(A2,B1:C10,2,FALSE)", row_number=2)
        # A2 should be normalized, but the "2" column arg should NOT
        assert "A{r}" in result
        # The literal 2 in VLOOKUP args should be unchanged
        assert ",2," in result
