# PPT Masterpiece — 双模式出版级 PPT 流水线 Skill 包

一套支持 **一键式标杆模式 (`preset`)** 与 **自定义契约模式 (`custom`)** 的 **四阶段、三门禁（4-Stage, 3-Gate）PPT 生产流水线**，可直接安装到 Antigravity、Claude Code、Codex、Cursor 等任意支持 Agent Skills 标准的 Skill 库中。

## 两种工作模式

| 模式 | 适用场景 | 核心能力 |
| :--- | :--- | :--- |
| **Mode A · 一键式标杆模式 (`preset`)** | 用户给主题/材料，无自有模版 | 自动套用内置“深海蓝 + 陶土橙 + 暖沙冰蓝”学术出版级设计体系、`L01`–`L13` 版式节奏与三层背景编排 |
| **Mode B · 自定义契约模式 (`custom`)** | 用户提供自有 `.pptx` 模版、本地图件素材、自定义配色/字体/比例、必填大纲或验收标准 | `inspect_template.py` 逆向剖析模版母版/Logo 保护区/主题色 → 合并生成 `effective_tokens.yaml` → 继承原模版零畸变注入素材 → 按用户自定义 `AC1..ACn` 逐条质检签发 |

## 统一四阶段流水线

1. **Stage 1 · PPT 开发任务书怎么写？** → [01_brief_spec.md](./editorial-sci-slides/references/01_brief_spec.md) · [05_custom_mode_workflow.md](./editorial-sci-slides/references/05_custom_mode_workflow.md)
   - 基础 6 区块 + 防幻觉 `ground_truth_ledger`（4 类认知标签）；自定义模式追加 `template_spec`、`user_assets`、`format_requirements`、`content_requirements`、`acceptance_criteria`。
   - Gate 1：`scripts/validate_brief.py`
2. **Stage 2 · Agent 看到任务书后怎么理解？** → [02_intake_and_blueprint.md](./editorial-sci-slides/references/02_intake_and_blueprint.md)
   - 自定义模式先运行 `scripts/inspect_template.py` 剖析模版并按 `用户要求 > 模版约束 > 默认规范` 合并生成 `effective_tokens.yaml`；再编译 `deck_blueprint.yaml` 完成素材落位、版式映射与备注分流。
   - Gate 2：`scripts/validate_blueprint.py`
3. **Stage 3 · 理解了之后怎么对照着开发制作？** → [03_design_system_and_layouts.md](./editorial-sci-slides/references/03_design_system_and_layouts.md)
   - 预设模式生成三层渐变背景；自定义模式直接以用户 `.pptx` 为基底实例化母版版式、避让 Logo/页眉保护区、零畸变嵌入 `preserve_full` 原图，支持原生 PowerPoint 上下标 XML（`_{...}` / `^{...}`）。
   - 编译脚本：`scripts/build_deck.py`
4. **Stage 4 · 最后成品怎么确认为合格品？** → [04_qa_acceptance_protocol.md](./editorial-sci-slides/references/04_qa_acceptance_protocol.md)
   - **Gate A**（`scripts/qa_audit.py`）：动态按 `effective_tokens.yaml` 审计越界、碰撞重叠、字号、密度、配色、标点、页码；自定义模式追加**母版保护区零侵入 (`P0`)、必选素材 100% 落位与零畸变 (`P0`)、必填原话保真 (`P0`)、自定义字体合规 (`P1`)**。
   - **Gate B**（`scripts/render_slides.py`）：自动导出逐页高清预览与鸟瞰缩略图墙 `contact_sheet.png`（兼容 LibreOffice / macOS Keynote / 内置免依赖 Pillow 预览）。
   - **Gate C**：输出《用户验收标准追踪矩阵 (`AC1..ACn`)》，仅当 `P0 = 0, P1 = 0` 且全 `AC` 通过时签发合格。

---

## 安装方式

1. 在 [发布页面](https://github.com/DIANXIANGZ/PPT-Masterpiece/releases/latest) 下载 PPT Masterpiece 压缩包并解压。
2. 将包含 `SKILL.md` 的 `editorial-sci-slides` 文件夹整体复制到所用 AI 工具的技能目录。具体位置请参阅该工具的安装指南。
3. 重新加载技能或重启工具，打开新对话即可使用。

首次生成 PPT 时，如果工具提示缺少 Python 依赖，可以让它帮你安装 `PyYAML`、`python-pptx` 和 `Pillow`。

安装后可以试着这样说：

> 请用 PPT Masterpiece 根据这篇论文制作一份 10 页的中文学术汇报 PPT，先给我看每页的大纲。
