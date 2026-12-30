# Gate A Evidence-Based QA Report — `Domain_03_Art_Exhibition_16x9_4p.pptx`

- **Mode**: `custom`
- **Status**: **GATE A AUTO-CHECK PASS — PENDING MANUAL/VISUAL REVIEW (CUSTOM MODE)**
- **Slides Audited**: 4
- **Shapes Inspected**: 27
- **Blueprint Visual Audit**: 已提供蓝图，按蓝图逐页核对视觉对象、裁切与数据
- **Static Defect Summary**: `P0 (Blocker): 0` | `P1 (Major): 0` | `P2 (Minor): 1`
- **Acceptance Criteria Summary**: `PASS: 4` | `FAIL: 0` | `PENDING: 0`

## Static & Contract Findings

| Severity | Slide | Category | Details |
| :--- | :---: | :--- | :--- |
| **P2** | Slide 02 | Density | Body density 94 > soft target 85. |

## Acceptance Criteria Evidence Table (Per-Item Independent Audit)

| ID | Check | Expected | Actual | Evidence | Status |
| :--- | :--- | :--- | :--- | :--- | :---: |
| **AC1** | `slide_count` | 4 页 | 4 页 | 期望 4，实际 4，结果 PASS | **PASS** |
| **AC2** | `required_assets` | GREAT_WAVE, NY_POSTER | 通过 4 / 失败 0 / 待核验 0 | GREAT_WAVE@第01页(user_asset::GREAT_WAVE, 纵横比误差=0.0%) \| GREAT_WAVE@第02页(user_asset::GREAT_WAVE, 纵横比误差=0.0%) \| GREAT_WAVE@第03页(user_asset::GREAT_WAVE, 纵横比误差=0.0%) \| NY_POSTER@第04页(user_asset::NY_POSTER, 纵横比误差=0.0%) | **PASS** |
| **AC3** | `outline_order` | 神奈川冲浪里 → 浪腹空隙 → 浪爪 → 城市夜间海报 | 顺序一致 | 映射: 神奈川冲浪里→第01页，浪腹空隙→第02页，浪爪→第03页，城市夜间海报→第04页 | **PASS** |
| **AC4** | `verbatim` | 1 条原句 | 命中 1/1 | 命中: 「浪腹空隙中的远山完整可辨」→第02页 | **PASS** |

## Sign-Off Rule
- Only when `P0 = 0`, `P1 = 0`, `AC FAIL = 0`, `AC PENDING = 0`, AND slide-by-slide visual/manual review is complete may the deck be marked `FINAL QUALIFIED (PASS)`.
- Visual slide-by-slide review recorded: `NO (PENDING)`
