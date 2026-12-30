# Gate A Evidence-Based QA Report — `Domain_01_Business_Product_4p.pptx`

- **Mode**: `custom`
- **Status**: **GATE A AUTO-CHECK PASS — PENDING MANUAL/VISUAL REVIEW (CUSTOM MODE)**
- **Slides Audited**: 4
- **Shapes Inspected**: 59
- **Blueprint Visual Audit**: 已提供蓝图，按蓝图逐页核对视觉对象、裁切与数据
- **Static Defect Summary**: `P0 (Blocker): 0` | `P1 (Major): 0` | `P2 (Minor): 2`
- **Acceptance Criteria Summary**: `PASS: 4` | `FAIL: 0` | `PENDING: 0`

## Static & Contract Findings

| Severity | Slide | Category | Details |
| :--- | :---: | :--- | :--- |
| **P2** | Slide 02 | Density | Body density 105 > soft target 85. |
| **P2** | Slide 03 | Density | Body density 106 > soft target 85. |

## Acceptance Criteria Evidence Table (Per-Item Independent Audit)

| ID | Check | Expected | Actual | Evidence | Status |
| :--- | :--- | :--- | :--- | :--- | :---: |
| **AC1** | `slide_count` | 4 页 | 4 页 | 期望 4，实际 4，结果 PASS | **PASS** |
| **AC2** | `required_assets` | WALKMAN | 通过 2 / 失败 0 / 待核验 0 | WALKMAN@第01页(user_asset::WALKMAN, 纵横比误差=0.0%) \| WALKMAN@第02页(user_asset::WALKMAN, 纵横比误差=0.0%) | **PASS** |
| **AC3** | `outline_order` | 随身听外观 → 控制区交互 → 分母 → 待补拍 | 顺序一致 | 映射: 随身听外观→第01页，控制区交互→第02页，分母→第03页，待补拍→第04页 | **PASS** |
| **AC4** | `verbatim` | 1 条原句 | 命中 1/1 | 命中: 「禁止以同单位直接相加减」→第03页 | **PASS** |

## Sign-Off Rule
- Only when `P0 = 0`, `P1 = 0`, `AC FAIL = 0`, `AC PENDING = 0`, AND slide-by-slide visual/manual review is complete may the deck be marked `FINAL QUALIFIED (PASS)`.
- Visual slide-by-slide review recorded: `NO (PENDING)`
