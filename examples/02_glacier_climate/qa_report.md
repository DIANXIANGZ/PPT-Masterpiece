# Gate A Evidence-Based QA Report — `Glacier_Melt_Climate_8p.pptx`

- **Mode**: `preset`
- **Status**: **GATE A AUTO-CHECK PASS — PENDING MANUAL/VISUAL REVIEW (PRESET MODE)**
- **Slides Audited**: 8
- **Shapes Inspected**: 105
- **Static Defect Summary**: `P0 (Blocker): 0` | `P1 (Major): 0` | `P2 (Minor): 5`
- **Acceptance Criteria Summary**: `PASS: 2` | `FAIL: 0` | `PENDING: 0`

## Static & Contract Findings

| Severity | Slide | Category | Details |
| :--- | :---: | :--- | :--- |
| **P2** | Slide 02 | Density | Body density 94 > soft target 85. |
| **P2** | Slide 03 | Density | Body density 96 > soft target 85. |
| **P2** | Slide 05 | Density | Body density 112 > soft target 85. |
| **P2** | Slide 06 | Density | Body density 102 > soft target 85. |
| **P2** | Slide 07 | Density | Body density 107 > soft target 85. |

## Acceptance Criteria Evidence Table (Per-Item Independent Audit)

| ID | Check | Expected | Actual | Evidence | Status |
| :--- | :--- | :--- | :--- | :--- | :---: |
| **AC1** | `slide_count` | 8 页 | 8 页 | 期望 8，实际 8，结果 PASS | **PASS** |
| **AC2** | `verbatim` | 1 条原句 | 命中 1/1 | 命中: 「267 ± 16 Gt/yr」→第04页,第07页 | **PASS** |

## Sign-Off Rule (v1.1.0)
- Only when `P0 = 0`, `P1 = 0`, `AC FAIL = 0`, `AC PENDING = 0`, AND slide-by-slide visual/manual review is complete may the deck be marked `FINAL QUALIFIED (PASS)`.
- Visual slide-by-slide review recorded: `NO (PENDING)`
