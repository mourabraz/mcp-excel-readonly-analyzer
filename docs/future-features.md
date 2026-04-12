# Future features — second round

Features identified while validating the MCP against the real use case (As-Is mapping
of Xpto, Lda administrative processes). Unlike `nice-to-have.md`, these complete the
MCP’s core purpose.

Note: much of this can be inferred with current tools, but dedicated features make
analysis faster, more reliable, and repeatable.

---

## F1. Pivot table detection (priority: medium)

**Problem:** Client files include sheets that are pivots (`PT_cat`, `PT_OTR_cat`,
`PT_Destino_tipo LR`). The MCP treats them as normal sheets — it loses pivot metadata,
filter/row/column/value fields.

**What the LLM can do today:** See headers and data and infer “this looks like a pivot of X by Y”.
`inspect_sheet` shows structure, and Instructions sheets often say “insert pivot table
with the following fields”.

**Proposed feature:** Tool `detect_pivot_tables` that identifies:
- Whether the sheet contains a pivot table definition (openpyxl support is partial)
- Configured filter, row, column, and value fields
- Active filters

**Complexity:** Medium — openpyxl exposes `ws._pivots` with limited support.

---

## F2. Automatic inconsistency detection (priority: medium)

**Problem:** The real process has 18 known inconsistencies (IC-01 to IC-18). Some
are detectable automatically: #REF! errors, different names for the same concept,
duplicate tables across files.

**What the LLM can do today:** Use `search_values` for #REF!, compare headers
across sheets with `inspect_sheet`.

**Proposed feature:** Tool `check_health` that detects:
- Cells with #REF!, #N/A, #VALUE!, #DIV/0!, and other Excel errors
- Duplicate columns across sheets (same header, similar data) — e.g. Tab SGRU
- Near-identical field names (fuzzy match) — e.g. “Actual arrival date” vs “Receipt date”
- Formulas referencing files that are not open (cross-file refs with unresolved target)

**Complexity:** Medium–high — error detection is simple; fuzzy header matching needs heuristics.

---

## F3. Structural diff between workbooks (priority: low)

**Problem:** Context describes evolution 2023→2026 (7→12 sheets, Cat 4→4A+4B, RPA→RPB).
Structural comparison of two workbooks helps understand what changed.

**What the LLM can do today:** Open two workbooks and compare `inspect_sheet` / `get_workbook_overview`
manually. It works but is verbose.

**Proposed feature:** Tool `diff_workbooks` that compares:
- Sheets added/removed/renamed
- Columns added/removed per sheet (from headers)
- Changes in formula structure (new/removed patterns)

**Complexity:** Medium — string comparison with fuzzy matching for renames.

---

## F4. Data lineage detection (copy-paste vs formula) (priority: high)

**Problem:** In the client process, “stitching Excels” means copying data between files.
Blue columns = manual copy-paste, green = auto-calculated. The MCP distinguishes formulas from
values but cannot tell whether a constant came from another file.

**What the LLM can do today:** See that a column has no formulas (`has_formulas=False` in
`inspect_sheet`) and infer pasted/entered data. Instructions sheets often spell out
exactly which columns are copied and from where.

**Proposed feature:** Tool `detect_data_sources` that infers:
- Columns without formulas but dense data → copy-paste candidates
- Value comparison across open workbooks → columns with identical data
- Cross-reference with formulas in other files that reference this sheet (reverse lineage)

**Complexity:** High — heuristic detection; false positives possible.

**Partial mitigation:** The Instructions sheet is the most reliable source for this.
See the section below.

---

## F5. Instructions sheet detection and prioritisation (priority: high)

**Problem:** Several client files have a sheet named “Instrucoes” (Instructions) with:
- Step-by-step manual process
- Where data comes from (POpE, SharePoint, email)
- Which columns are copy-paste (blue) vs auto-calculated (green)
- Filters to apply on pivots
- Links to external files

This information is **more reliable** than automatic inference for understanding
data lineage. The MCP does not currently highlight these sheets.

**Examples from real files:**
- emb/Instrucoes: “Copy information from file analytics_entrada UTV_2023_8_RE, sheet Monthly report”
- utv/Instrucoes: “POPE > Reports > Type: Operational > Name: UTV maps (one row per flow)”
- utv-re/Instrucoes: “blue columns” = copy-paste, “green columns” = automatic formulas

**Proposed feature:** Two improvements:
1. In `get_workbook_overview`: flag “Has instructions sheet: Instrucoes (51 rows)”
2. New tool `read_instructions` that reads and formats the instructions sheet for LLMs,
   extracting: numbered steps, references to other files/sheets, URLs, mentions of colours/columns

**Complexity:** Low (overview flag) to medium (instructions parser).

---

## Implementation priority

| # | Feature | Priority | Impact on As-Is mapping |
|---|---------|----------|-------------------------|
| F5 | Instructions detection | High | Resolves data lineage with reliable information |
| F4 | Data lineage (copy-paste) | High | Core of the “stitching Excels” problem |
| F2 | Health check (#REF!, duplicates) | Medium | Detects issues automatically |
| F1 | Pivot tables | Medium | Better understanding of intermediate sheets |
| F3 | Workbook diff | Low | Useful but the LLM can do it manually |

---

*Last updated: 2026-04-08*
