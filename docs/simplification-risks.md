# Simplification risks — impact analysis

Critical review of simplifications in the MCP Excel Analyzer and their potential
impact on As-Is mapping of administrative processes.

---

## Risk overview

| # | Simplification | Component | Risk | Description |
|---|---|---|---|---|
| S1 | Empty columns removed | `inspect_sheet` | 1 — Low | Columns with no header and no data are omitted |
| S2 | 200-row scan for types | `inspect_sheet` | 2 — Low | Counts extrapolated; types inferred from sample |
| S3 | Auto-filters skip >5 MB | `inspect_sheet` | 3 — Medium | Active filters on large files are not detected |
| S4 | Cross-file refs grouped | `get_cross_file_references` | 2 — Low | Loses which exact cell references what |
| S5 | Formula patterns skip uniques | `get_formula_patterns` | 3 — Medium | Formulas with count=1 are omitted |
| S6 | Header detection heuristic | `read_range`, `inspect_sheet` | 2 — Low | May pick wrong header row on irregular sheets |
| S7 | Cached values may be stale | All read tools | 4 — High | Values reflect last save, not current state |
| S8 | Range refs not expanded | `dependency_graph` | 3 — Medium | `=SUM(D2:D3)` depends on block, not D2 and D3 individually |

---

## Detail per risk

### S1. Empty columns removed (risk 1)
**What is lost:** Columns that exist on the sheet but have no header and no data.
**Impact:** None for mapping — if it does not participate in the process, it does not matter.
**Note:** Columns with a header but zero data rows are kept.

### S2. 200-row scan for types/samples (risk 2)
**What is lost:** Column types that only appear after row 200. Non-empty count is an estimate (extrapolated), not exact.
**Impact:** Low — column types rarely change after row 200 in an administrative
process. Exact counts are available via `read_range`.
**Existing mitigation:** `read_range` returns exact values when needed.

### S3. Auto-filters skip for files >5 MB (risk 3)
**What is lost:** Active filters that show how the user segments data.
This can matter for understanding the process (e.g. “filter by logistics operator”).
**Impact:** Medium — active filters are clues about workflow.
**Existing mitigation:** `include_filters=True` forces analysis. User/LLM must know to ask.
**Future mitigation:** Consider raising the threshold or selective reload only for auto-filter
(without loading all cell data in normal mode).

### S4. Cross-file refs grouped by pattern (risk 2)
**What is lost:** Cell-to-cell mapping between files.
**Impact:** Low — for As-Is, knowing “column H references [4]report 10k times” is more useful
than listing 10k rows. The pattern shows logic; individual cells are noise.
**Existing mitigation:** `get_cell_formula` gives detail for any specific cell.

### S5. Formula patterns ignore one-off formulas (risk 3)
**What is lost:** Formulas that appear only once. These may be:
- Totals and subtotals (e.g. `=SUM(D2:D350)` on the last row)
- Manual overrides (e.g. a hardcoded exception)
- Special business rules
**Impact:** Medium — one-off formulas are often the most important for business logic,
not the repetitive ones.
**Existing mitigation:** `find_formulas_in_range` lists **all** formulas.
**Future mitigation:** Consider listing one-offs separately as
“special formulas” in `get_formula_patterns` output.

### S6. Header detection heuristic — 60% strings (risk 2)
**What is lost:** Wrong header row if:
- Headers are numeric (e.g. years 2023, 2024)
- More than 40% of header cells are empty
- The sheet has multiple header rows (merged cells at top)
**Impact:** Low — in tests with real files (RESUMO RE with header on row 9),
detection worked correctly.
**Existing mitigation:** `read_range` with an explicit range bypasses automatic detection.

### S7. Cached values may be stale (risk 4) ⚠️
**What is lost:** Correct values. If Excel did not recalculate before save:
- Formulas may show values from the previous save
- Values may be `None` (never calculated)
- Values may contradict formulas
**Impact:** High — the only risk that can produce **incorrect** analysis.
We do not control how the client saves files.
**Existing mitigation:** Each tool documents that values reflect the last save.
**Future mitigation:** Consider a warning in `get_workbook_overview` when
many formula cells have cached value `None` (sign of non-recalculated file).

### S8. Range refs not expanded in graph (risk 3)
**What is lost:** Dependency granularity. Example:
- D4 has `=SUM(D2:D3)` → graph records dependency on block “D2:D3”
- `trace_dependents` from D2 does not show D4 (because D4 depends on “D2:D3”, not “D2”)
**Impact:** Medium — trace misses indirect connections via ranges.
**Existing mitigation:** `get_formula_patterns` and `find_formulas_in_range` show full formulas.
**Future mitigation:** Expand small ranges (up to ~100 cells) to individual cells
in the graph. Keep large ranges as blocks to avoid memory blow-up.

---

## Mitigation priority (second round)

1. **S7** — Warning about stale cached values in overview
2. **S8** — Expand small ranges in the graph
3. **S5** — List one-off formulas as “special formulas”
4. **S3** — Selective reload of auto-filters (without loading data)

---

*Last updated: 2026-04-08*
