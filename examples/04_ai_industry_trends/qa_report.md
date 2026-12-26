# Gate A Evidence-Based QA Report — `AI_Industry_Trends_10p.pptx`

- **Mode**: `preset`
- **Status**: **GATE A AUTO-CHECK PASS — PENDING MANUAL/VISUAL REVIEW (PRESET MODE)**
- **Slides Audited**: 10
- **Shapes Inspected**: 149
- **Static Defect Summary**: `P0 (Blocker): 0` | `P1 (Major): 0` | `P2 (Minor): 6`
- **Acceptance Criteria Summary**: `PASS: 2` | `FAIL: 0` | `PENDING: 0`

## Static & Contract Findings

| Severity | Slide | Category | Details |
| :--- | :---: | :--- | :--- |
| **P2** | Slide 02 | Density | Body density 86 > soft target 85. |
| **P2** | Slide 04 | Density | Body density 101 > soft target 85. |
| **P2** | Slide 06 | Density | Body density 112 > soft target 85. |
| **P2** | Slide 07 | Density | Body density 104 > soft target 85. |
| **P2** | Slide 08 | Density | Body density 94 > soft target 85. |
| **P2** | Slide 09 | Density | Body density 106 > soft target 85. |

## Acceptance Criteria Evidence Table (Per-Item Independent Audit)

| ID | Check | Expected | Actual | Evidence | Status |
| :--- | :--- | :--- | :--- | :--- | :---: |
| **AC1** | `slide_count` | 10 页 | 10 页 | 期望 10，实际 10，结果 PASS | **PASS** |
| **AC2** | `verbatim` | 1 条原句 | 命中 1/1 | 命中: 「区分历史统计与预测」→第03页 | **PASS** |

## Sign-Off Rule (v1.1.0)
- Only when `P0 = 0`, `P1 = 0`, `AC FAIL = 0`, `AC PENDING = 0`, AND slide-by-slide visual/manual review is complete may the deck be marked `FINAL QUALIFIED (PASS)`.
- Visual slide-by-slide review recorded: `NO (PENDING)`
