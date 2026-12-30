# Stage 2: 任务书理解、素材分析与蓝图编排协议（Intake & Blueprinting）

Agent 收到任务书或原始材料后，**严禁直接开始生成 PPT**。必须先完成“事实边界审计 → 听众任务与素材分析（F01–F04）→ 蓝图编排 → Gate 2 校验”，将需求编译为可校验、可复现的 `deck_blueprint.yaml`。

> **成品页面洁净原则**：本阶段产生的内部任务分类、质检编号、模式名称或工作流术语仅保存在工作文件与备注中，**绝不出现在成品幻灯片画布上**。

---

## 第 1 步：事实边界与缺项审计（Completeness & Epistemic Audit）

1. **硬约束优先**：先确认受众、目标页数、模板保护区、必留原文与必选素材；所有数字、单位、时间与实验条件必须能追溯至 `ground_truth_ledger`。
2. **缺少必选素材时的处理（F04）**：若用户标记为 `mandatory` 的原图缺失，明确列出缺项名称与关联页码，保持草稿状态，绝不静默跳过或用合成图冒充实拍记录。
3. **无图输入与纯数据输入（F04）**：只有数据时直接由数据图表与表格承担视觉重点；只有观点时用清晰的文字层级与结构关系表达；概念示意必须与实测结果明确区分。

---

## 第 2 步：识别页面任务与素材内容分析（F01 & F02）

### 2.1 从提纲提取听众动作（F01）
每页在蓝图中明确 `slide_task` 与阅读次序，而非机械套用同一三段式模板：
- `contextualize_scene`：建立场地、设备与人的尺度关系（保留整图环境与背景参照）。
- `inspect_object`：辨认部件位置、表面质地或安装差异（允许同页多对象并置，或整图 + 可追溯原生裁切局部）。
- `compare_conditions`：比较同一指标在不同条件/时间下的变化（锁定单位、坐标范围、对象位置与画框）。
- `trace_process`：追踪同一对象在不同阶段的变化，明确时间或状态对应关系。
- `evaluate_claim` / `data_only_evidence`：通过原始数据、明细对照与边界条件支撑判断，剔除“为了凑齐三条而硬拆正文”的填充句。

> **同图异用示例**：同一张工业设备照片用于“现场介绍”时聚焦整机与环境尺度；用于“故障/接口说明”时聚焦具体部位并可追溯回原图。若 `analyze_assets.py` 检测到目标局部像素不足或模糊（如短边 `< 220 px`），必须明确提示补充近照，严禁凭空补画裂纹或纹理。

### 2.2 读取素材真实属性（F02）
运行 `scripts/analyze_assets.py` 读取每张原图的真实尺寸、EXIF 方向、横竖比、清晰度与潜在留白区域：
- **用户标注优先**（`protected_regions`、`focus_regions`、`crop_policy`、`source_rect`）。
- 自动判断不可靠时，默认 `preserve_full` 完整保留原图，优先调整文字区位置而非贸然裁图。
- 不同样本、不同时间或不同机位的照片必须写明关系，不得将独立缩放的照片当作实物大小对照。

---

## 第 3 步：硬规则与合理内容例外（F03）

将“视觉节奏建议”与“结构硬约束”分离，支持明确标注的内容例外：

| 规则类别 | 默认做法 | 允许的明确例外 | 校验方式 |
| :--- | :--- | :--- | :--- |
| **开场与收尾** | 默认首张 `L01`、末张 `L13` | 允许按内容需要设置 `deck_meta.allow_custom_opening: true` 或 `allow_custom_closing: true`（例如直接以实拍场景开场、以结论/行动页收尾） | `validate_blueprint.py` 校验 |
| **同页多对象** | 简单页可用单主视觉 `primary_visual` | 需要多个对象共同回答同一问题时使用 `visuals: [...]`（与 `primary_visual` 互斥），每个对象配独立 `object_id` 与贴近对象的图注 | 自动校验编号、边界与同源性 |
| **连续同构页面** | 常规叙事页避免无意义重复版式 | 连续比较同一指标或递进拆解同一对象时，声明 `comparison_group`（锁定 `unit`、`axis_range`、`frame_rect_cm`）或 `continuity_exception` 放行；**若单位改变必须告警并禁止未经说明直接比较** | 自动核对单位与画框一致性 |
| **动态变化与冲突** | 正常比例按蓝图排布 | 当横图换竖图、标题加长一倍或素材减少时，`build_deck.py` 自动重排确保主体、标尺与必留文字完整；若与页数/最小字号硬冲突，直接报冲突请求取舍，绝不静默删字 | 编译期 + Gate A 校验 |

---

## 第 4 步：数据传递与 Gate 2 门禁

当页面涉及同一实验/业务口径的多次测量对比时，在对应页写入 `data_check`（记录 `label`、`value`、`unit`、`condition`），由 `qa_audit.py` 核对页面实际呈现的数值与单位；若两次测试条件不同，须在页面显式说明限制。

```bash
python3 scripts/validate_blueprint.py path/to/deck_blueprint.yaml \
  --brief path/to/brief.yaml \
  --tokens path/to/effective_tokens.yaml \
  [--template-profile path/to/template_profile.yaml]
```
只有 Gate 2 返回 `PASS` 后，才允许进入 Stage 3 生成。


---

## Three-Domain Visual & Evidence Standards (Business / Research / Art)

| Domain | Primary Audience Check | Common Pitfall Blocked by Gates |
| :--- | :--- | :--- |
| **Business & Product** | What changed, what drove it, and exact denominator/window; product silhouette + control/port location. | Unstated denominators/periods, swapped category labels vs bar heights, un-reconciled weighted totals, or claiming physical size without a shared scale reference. |
| **Scientific Evidence** | Distinguish observation, processing, inference, and unknowns; locate fixed landmark before reading change. | Comparing two different locations as before/after (`location_id` mismatch), omitting imaging dates, cropping scale bars/panel letters, or dropping outliers during multi-series simplification. |
| **Art & Curatorial** | Preserved relation between artwork, title, sightline, and space. | Treating low-variance sky/vapor/wave-gap (`uncertain_regions`) as disposable blank space and covering semantic landmarks (e.g. distant mountain or contact shadow), or splitting proper nouns across lines. |

### Counterfactual Negative-Space Rule
Before placing any text over a low-texture region of an image, ask: *"If this area is covered, does the viewer lose distance cues, sightline entry, vapor/context, or physical grounding?"* If yes (or uncertain), mark it in `protected_regions` and keep titles outside the image boundary.
