# Gate A Evidence-Based QA Report — `Domain_02_Science_Evidence_5p.pptx`

- **Mode**: `custom`
- **Status**: **GATE A AUTO-CHECK PASS — PENDING MANUAL/VISUAL REVIEW (CUSTOM MODE)**
- **Slides Audited**: 5
- **Shapes Inspected**: 112
- **Blueprint Visual Audit**: 已提供蓝图，按蓝图逐页核对视觉对象、裁切与数据
- **Static Defect Summary**: `P0 (Blocker): 0` | `P1 (Major): 0` | `P2 (Minor): 1`
- **Acceptance Criteria Summary**: `PASS: 4` | `FAIL: 0` | `PENDING: 0`

## Static & Contract Findings

| Severity | Slide | Category | Details |
| :--- | :---: | :--- | :--- |
| **P2** | Slide 04 | Density | Body density 102 > soft target 85. |

## Acceptance Criteria Evidence Table (Per-Item Independent Audit)

| ID | Check | Expected | Actual | Evidence | Status |
| :--- | :--- | :--- | :--- | :--- | :---: |
| **AC1** | `slide_count` | 5 页 | 5 页 | 期望 5，实际 5，结果 PASS | **PASS** |
| **AC2** | `required_assets` | GLACIER_1986, GLACIER_2019 | 通过 4 / 失败 0 / 待核验 0 | GLACIER_1986@第01页(user_asset::GLACIER_1986, 纵横比误差=0.0%) \| GLACIER_1986@第02页(user_asset::GLACIER_1986, 纵横比误差=0.0%) \| GLACIER_1986@第03页(user_asset::GLACIER_1986, 纵横比误差=0.0%) \| GLACIER_2019@第02页(user_asset::GLACIER_2019, 纵横比误差=0.0%) | **PASS** |
| **AC3** | `outline_order` | 1986 → 2019 → 地貌局部 → 叠合 → 分面 | 顺序一致 | 映射: 1986→第01页，2019→第02页，地貌局部→第03页，叠合→第04页，分面→第05页 | **PASS** |
| **AC4** | `verbatim` | 1 条原句 | 命中 1/1 | 命中: 「不凭图上像素直接报告定量位移」→第02页 | **PASS** |

## Sign-Off Rule
- Only when `P0 = 0`, `P1 = 0`, `AC FAIL = 0`, `AC PENDING = 0`, AND slide-by-slide visual/manual review is complete may the deck be marked `FINAL QUALIFIED (PASS)`.
- Visual slide-by-slide review recorded: `NO (PENDING)`
