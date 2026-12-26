# Stage 1–4 自定义模式全流程规范（Custom Mode Workflow）

当用户向 Agent 提供 **自有 PPT 模版（`.pptx`）、本地图片/图表/Logo 素材、自定义格式规范（尺寸/配色/字体/字数）或自定义内容要求（固定大纲/原话保留/验收指标）** 时，激活 `mode: custom`，全程沿用同一套四阶段流水线，但以**用户自定义契约**为最高裁决标准。

---

## 0. 冲突仲裁优先级（全流程总纲）

当用户要求与本 Skill 默认标杆规范发生冲突时，严格按以下三级优先级裁决，绝不偷偷用默认值覆盖用户意图：

1. **Priority 1（最高）**：用户在 `brief.yaml` 中显式声明的 `red_lines`、`format_requirements`、`content_requirements`、`acceptance_criteria`、`user_assets` 规则。
2. **Priority 2**：用户提供的 `.pptx` 模版母版/版式/主题色/字体/固定 Logo 保护区（由 `inspect_template.py` 实测提取）。
3. **Priority 3（兜底）**：Skill 内置默认值（`resources/theme_tokens.yaml` 仅用于填补用户与模版均未指定的空白项）。

> **硬冲突拦截**：若用户自身的两项要求互斥（例如要求“单页放 400 字”同时要求“正文 ≥ 22pt 且留白 ≥ 40%”），或 `usage_rule: mandatory` 的素材文件不存在，Agent 必须在 Stage 2 暂停并给出精简折中选项请用户确认，不得擅自取舍。

---

## Stage 1（自定义模式）：PPT 开发任务书怎么写？

在原有 6 大基础区块（`meta`、`narrative`、`ground_truth_ledger`、`visual_constraints`、`references`、`red_lines`）之上，将 `mode` 设为 `custom` 并填写 **4 个自定义契约区块**（模板见 `resources/brief_template_custom.yaml` 与 `resources/brief_template_custom.md`）：

### 1.1 模版继承契约 (`template_spec`)
| 字段 | 说明 |
| :--- | :--- |
| `template_pptx` | 用户 `.pptx` 模版绝对路径；若无模版仅提自定义视觉规范则留空 `""` |
| `inheritance_policy` | `strict_master`（严格继承母版、背景、Logo 与版式，零破坏原模版）/ `layout_adapt`（继承画布、母版与主题色，内容区灵活排布）/ `style_reference`（仅继承配色字体风格） |
| `protected_elements` | 人类声明的禁止遮挡元素（如“右上角校徽”、“底部保密栏”），将与脚本自动识别的母版固定图形合并为 `protected_zones` |
| `layout_mapping_hints` | 可选，显式指定模版中哪一号 Layout 用作封面（`cover`）、章节页（`section`）、正文（`content`）、封底（`closing`） |

### 1.2 用户素材台账 (`user_assets`)
每一份用户提供的素材均需登记 `asset_id`（`A1`, `A2`...）：
- `path`：本地文件路径（Gate 1 校验存在性）
- `kind`：`figure`（实验/数据图）| `photo`（实拍图）| `logo` | `table_data` | `icon`
- `usage_rule`：`mandatory`（**必须落位**，漏放将被 Gate 2 与 Gate A 直接 `P0` 拦截）| `optional`
- `crop_policy`：`preserve_full`（**严禁裁切与拉伸变形**，如电镜图/光谱图/坐标图）| `allow_crop_fill`（允许等比裁切铺满，如背景图）
- `target_slide_hint` / `caption` / `attribution`

### 1.3 自定义格式契约 (`format_requirements`)
任何非空字段都会覆盖 `theme_tokens.yaml` 默认值，并合并写入本项目专属 `effective_tokens.yaml`：
- `aspect_ratio`：`inherit_template` | `16:9` | `4:3`
- `palette_override`：`navy` / `terracotta` / `steel` / `ink` / `muted` / `bg_color`（可填具体 HEX，或填 `inherit_template` 自动读取模版主题色）
- `typography_override`：`title_font`、`body_font`、`kpi_font`、`min_body_pt`、`min_title_pt`
- `density_override`：`max_body_chars_zh_warn`、`max_body_chars_zh_fail`、`max_body_words_en_warn`、`max_body_words_en_fail`
- `chrome_requirements`：`show_header_rule`、`show_footer_rule`、`show_page_num`、`show_takeaway`、`page_num_format`（`padded` 如 `02 / 10` 或 `simple` 如 `2`）

### 1.4 自定义内容与验收契约 (`content_requirements` & `acceptance_criteria`)
- `mandatory_outline`：必须按顺序覆盖的章节/页面清单（每条含 `section` 与期望页数或关键词）
- `verbatim_phrases`：必须一字不差出现在成品中的课题全称、定义、口号或机构名
- `acceptance_criteria`：用户自定义的逐条验收标准（`id: AC1, AC2...`、`rule`、`check_type: auto | visual | manual`），直接驱动 Stage 4 Gate C 逐条勾检签发！

---

## Stage 2（自定义模式）：Agent 看到任务书后怎么理解？

### Step 0：模版逆向解析与有效令牌合成（必跑脚本）
```bash
python3 scripts/inspect_template.py \
  --brief brief.yaml \
  --base-tokens resources/theme_tokens.yaml \
  --out-profile template_profile.yaml \
  --out-tokens effective_tokens.yaml
```
脚本自动完成 3 件硬事：
1. **剖析用户 `.pptx`**：提取精确宽高、`slide_layouts` 名称与索引、每个版式内的占位符位置、母版与版式中已有的固定图片/图形坐标（`protected_zones`，如校徽、页眉条、底纹装饰）、主题色板与字体。
2. **体检用户素材**：检查所有 `user_assets` 文件存在性、像素分辨率（`< 600px` 告警）与原始宽高比。
3. **三层合并 `effective_tokens.yaml`**：`base_tokens` ← `template_profile` ← `brief.format_requirements`，后续开发与质检统一以此文件为准。

### Step 1–4：契约蓝图编译与 Gate 2 校验
Agent 编译 `deck_blueprint.yaml` 时必须额外落实：
- `deck_meta.mode: custom` 且记录 `template_pptx` 路径；
- 为每页分配 `template_layout_index`（对照 `template_profile.yaml` 选择最匹配的模版版式，例如封面选 Title Slide、内容页选 Title & Content 或 Blank+母版）；
- 将所有 `usage_rule: mandatory` 的 `asset_id` 显式写入对应页的 `primary_visual.asset_id`；
- 确保 `mandatory_outline` 全覆盖、`verbatim_phrases` 原样出现；
- 运行 Gate 2 校验：
  ```bash
  python3 scripts/validate_blueprint.py deck_blueprint.yaml \
    --brief brief.yaml \
    --tokens effective_tokens.yaml \
    --template-profile template_profile.yaml
  ```

---

## Stage 3（自定义模式）：理解了之后怎么对照着开发制作？

运行 `scripts/build_deck.py`（传入 `--brief`、`--tokens effective_tokens.yaml`、`--template-profile template_profile.yaml`）：
1. **模版基底真继承**：若提供 `template_pptx`，直接打开用户 `.pptx`（完整保留 Slide Master、Slide Layouts、校徽 Logo、主题配色、自带装饰背景），清空原模版中的示例占位页后，按 `template_layout_index` 逐页实例化。
2. **保护区自动避让**：计算每页可用安全内容区（Safe Content Box），自动避开 `protected_zones`（例如右上角校徽、顶部机构页眉、底部版权条），杜绝遮挡模版资产。
3. **素材零畸变保真注入**：通过 `asset_id` 查表读取用户原图，凡 `crop_policy: preserve_full` 强制按原始宽高比等比缩放居中（绝不拉伸变形、绝不裁切坐标轴）；仅 `allow_crop_fill` 允许等比裁切铺满。
4. **自定义样式与备注同步**：所有标题、正文、表格、上下标（`_{...}` / `^{...}`）、页脚均遵循 `effective_tokens.yaml` 指定的用户字体、字号与色板，口播稿与扩展资料写入 Speaker Notes。

---

## Stage 4（自定义模式）：最后成品怎么确认为合格品？

自定义模式下，**“合格品”的定义不再是“像默认暖沙冰蓝模版”，而是“100% 满足用户契约 + 零结构/视觉缺陷”**！

### Gate A（动态契约静态质检 `qa_audit.py`）
传入 `--tokens effective_tokens.yaml --brief brief.yaml --template-profile template_profile.yaml`，在原有 8 项通用检查（动态适配用户画布尺寸、配色白名单、字号与密度上限）基础上，追加 **4 项自定义契约硬检**：
1. **母版保护区零侵入 (`P0`)**：检测成品中任意新增文本/图片/表格是否与模版 `protected_zones`（Logo/页眉/固定装饰）发生有效重叠。
2. **必选素材全落位与零畸变 (`P0`)**：验证 `mandatory` 用户素材 100% 写入成品，且 `preserve_full` 图片的渲染宽高比与原图宽高比误差 ≤ 3%（杜绝拉扁/拉长！）。
3. **必填短语原样保真 (`P0`)**：全文扫描验证 `verbatim_phrases` 每一条一字不差存在于成品 PPTX。
4. **自定义字体合规 (`P1`)**：若用户显式指定了强制字体，抽检全部文本框字体名是否符合要求。

### Gate B（视觉巡检 `render_slides.py`）
导出逐页预览与 `contact_sheet.png`（自动适配 4:3 / 16:9 / 任意模版比例），重点视觉核查：模版自带 Logo 与页眉是否完整可见无压字、用户原图清晰无截断、用户自定义配色的文字对比度是否清晰。

### Gate C（用户验收标准追踪矩阵签发）
`qa_audit.py` 会在 `qa_report.md` 末尾自动输出 **Custom Acceptance Criteria Matrix（`AC1`–`ACn`）**；Agent 逐条核实并标注验证页码与结论。仅当 `P0 = 0`、`P1 = 0` 且所有 `AC` 全为 `PASS` 时，签发 `FINAL STATUS: QUALIFIED (CUSTOM MODE PASS)`。
