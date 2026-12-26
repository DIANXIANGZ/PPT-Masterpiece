# Gate A Evidence-Based QA Report — `Lotus_Bionics_Custom_8p.pptx`

- **Mode**: `custom`
- **Status**: **GATE A AUTO-CHECK PASS — PENDING MANUAL/VISUAL REVIEW (CUSTOM MODE)**
- **Slides Audited**: 8
- **Shapes Inspected**: 107
- **Static Defect Summary**: `P0 (Blocker): 0` | `P1 (Major): 0` | `P2 (Minor): 5`
- **Acceptance Criteria Summary**: `PASS: 4` | `FAIL: 0` | `PENDING: 0`

## Static & Contract Findings

| Severity | Slide | Category | Details |
| :--- | :---: | :--- | :--- |
| **P2** | Slide 03 | Density | Body density 94 > soft target 90. |
| **P2** | Slide 04 | Density | Body density 112 > soft target 90. |
| **P2** | Slide 05 | Density | Body density 105 > soft target 90. |
| **P2** | Slide 06 | Density | Body density 99 > soft target 90. |
| **P2** | Slide 07 | Density | Body density 104 > soft target 90. |

## Acceptance Criteria Evidence Table (Per-Item Independent Audit)

| ID | Check | Expected | Actual | Evidence | Status |
| :--- | :--- | :--- | :--- | :--- | :---: |
| **AC1** | `slide_count` | 8 页 | 8 页 | 期望 8，实际 8，结果 PASS | **PASS** |
| **AC2** | `required_assets` | A1 | 通过 1 / 失败 0 / 待核验 0 | A1@第04页(user_asset::A1, 纵横比误差=0.0%) | **PASS** |
| **AC3** | `outline_order` | 目录与问题 → 微纳结构机理 → 仿生应用与耐久 → 结论与致谢 | 顺序一致 | 映射: 目录与问题→第02页，微纳结构机理→第04页，仿生应用与耐久→第05页，结论与致谢→第07页 | **PASS** |
| **AC4** | `verbatim` | 2 条原句 | 命中 2/2 | 命中: 「仿生界面材料实验室」→第01页,第02页,第07页,第08页；「Cassie-Baxter」→第03页,第04页 | **PASS** |

## Sign-Off Rule (v1.1.0)
- Only when `P0 = 0`, `P1 = 0`, `AC FAIL = 0`, `AC PENDING = 0`, AND slide-by-slide visual/manual review is complete may the deck be marked `FINAL QUALIFIED (PASS)`.
- Visual slide-by-slide review recorded: `NO (PENDING)`
