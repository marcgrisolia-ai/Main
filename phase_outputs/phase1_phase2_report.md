# Phase 1 + Phase 2 Report

## Scope Completed
- Phase 1: Full source audit of Word template (`.dotm`) and Excel workbook (`.xlsm`).
- Phase 2: Functional mapping from Excel `TEST PARAMETER AND RESULTS` into Word target architecture (`Test Execution` vs `Test Results`) with traceability.

## Output Artifacts
- `phase1_word_audit.json`
- `phase1_excel_audit.json`
- `phase2_excel_to_word_mapping.csv`
- `phase2_row_split_matrix.csv`
- `phase2_row_to_word_target.csv`
- `phase1_phase2_summary.json`

## Key Audit Findings
- Word template contains 28 tables, 69 paragraphs, 2 sections, and VBA macros in `ThisDocument.cls`.
- Word template uses content controls and bookmarks as the main dynamic architecture primitives.
- Word protection metadata is `edit=forms` with `enforcement=0` (not actively hard-enforced at file level).
- Excel `Registro` rows `108:182` (`TEST PARAMETER AND RESULTS`) contain 161 non-empty cells, 16 formulas, and 224 intersecting merged ranges.
- Sample-tested matrix pattern is centered on columns `Y`, `AC`, `AG` (samples 1-3).
- The fused Excel block includes both execution and results semantics and must be split in Word.

## Preservation Evidence (Phase 1)
Detected anchors for mandatory-preserve sections:
- First page title paragraph index: `0`
- Test Samples Identification paragraph index: `3`
- Enclosure dimensions paragraph index: `11`, table index: `3`
- Observations paragraph index: `47`
- Conclusion paragraph index: `49`
- Revision History paragraph index: `51`
- Annex paragraph index: `53`

## Execution/Results Split Evidence (Phase 2)
- Row-level split matrix generated in `phase2_row_split_matrix.csv` and `phase2_row_to_word_target.csv`.
- Mixed rows (must split carefully): `108, 122, 132, 147, 152`.
- Core execution branches captured:
  - IP5X Category 1: rows around `130-143`
  - IP5X Category 2: rows around `147-156`
  - IP6X: rows around `168-178`
- Core results branches captured:
  - IP5X acceptance: rows around `158-166`
  - IP6X acceptance: rows `180-181`
  - Conclusion roll-up: row `182` linkage

## Ambiguities / Implementation Flags
- `Y166/AC166/AG166` are array-formula objects in extraction and need implementation-time validation in Word logic.
- Some duration formula fallback strings differ (`"-"` vs `"---"`) across branches and should be normalized intentionally, not accidentally.
- `IP5X Category` narrative rows include evaluative markers (`P/F`) and are classified as mixed for careful split.

## Ready for Next Phase
- The mapping is implementation-ready and traceable by cell references.
- No template edits were performed yet in this phase.
