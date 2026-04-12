# Nice-to-have — future features

Ideas discussed and reviewed during development, validated for future implementation.

---

## NH1. Tool `summarize_data` — smart summary of repetitive data

### Problem
Large files (e.g. 11k rows) have repetitive structure — same formulas, same types,
only values differ. `inspect_sheet` covers structure, but when the LLM needs to understand
the **data** (validate totals, find anomalies, understand flow), sending thousands of rows
wastes context.

### Original idea
Drop ~80% of intermediate rows before sending to the LLM.

### Critical review
- A percentage cut is arbitrary — 20% of 11k rows is still 2,200 rows, too much for one LLM.
- The real value is a **representative** sample, not a fixed percentage.
- This is not an alternative to inspect — it is a smart read mode.

### Refined proposal: `summarize_data`
A tool that summarises repetitive data in an LLM-useful way:

**Parameters:**
- `alias`, `sheet_name`
- `group_by`: key columns to group by (auto-detected or specified)
- `sample_per_group`: N example rows per group (default 2)
- `include_stats`: show min/max/avg of numeric columns per group

**Output:**
1. **Grouping**: row count per group (e.g. "Algar: 245 rows, Veolia: 198 rows")
2. **Statistics**: min/max/avg/sum per numeric column, per group
3. **Transitions**: where context changes (first row of each group)
4. **Anomalies**: cells with #N/A, unexpected zeros, outlier values
5. **Sample**: first and last N rows per group

**Expected output example:**
```
## Data Summary: PR (11,221 rows)

### Groups by Column O (Logistics operator) — 5 groups
| Operator | Rows | Total weight (avg) | Total weight (sum) | Delay (avg) |
| Manuel Frexes | 2,340 | 1,250 | 2,925,000 | 3.2 |
| RDUZ - Argivai | 1,890 | 980 | 1,852,200 | 1.8 |
| Veolia - Algoz | 3,102 | 1,100 | 3,412,200 | 4.1 |
| ...

### Anomalies (23 found)
- E45: #N/A (VLOOKUP failed)
- I102: 0 (Total weight = 0, unexpected for closed orders)
- K89: 45 (Operator delay outlier, avg is 3.2)

### Transitions (first row of each group)
| Row | Operator | Order | Status |
| 2 | Manuel Frexes | PR052546 | Closed |
| 2341 | RDUZ - Argivai | PR054886 | Scheduled |
| ...
```

### Estimated complexity
Medium — requires:
- Automatic detection of key columns (heuristic: string columns with few unique values)
- Per-group statistics
- Anomaly detection (threshold-based or IQR for outliers)
- Compact formatting

### Dependencies
- No new libraries (openpyxl + Python stdlib suffice)
- May benefit from `pandas` for statistics, but not required

### Suggested phase
Implement after Phase 5 (data flow map), as an extension of group C (data reading).

---

## NH2. Automatic redaction of sensitive data (PII redaction)

### Problem
Client Excel files may contain personal names, emails, phone numbers,
tax IDs, and other personal data. When the MCP sends content to the LLM, that data
appears in context. For clients with privacy or GDPR requirements, it would be
useful to have automatic redaction before output.

### Proposal
Optional flag `redact=True` (or environment variable `MCP_EXCEL_REDACT=1`) applying
basic redaction to all tool output:
- Personal names → `[NAME]`
- Emails → `[EMAIL]`
- Phone numbers → `[PHONE]`
- Tax IDs → `[TAX_ID]`
- Other configurable PII patterns

### Notes
- Not a priority for the current client
- May help reuse the MCP with other clients
- PII detection can use simple regex or a dedicated library (e.g. Presidio)
- Redaction should happen at output (formatters), not on the raw read path

---

*Last updated: 2026-04-09*
