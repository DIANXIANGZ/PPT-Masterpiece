# Stage 2: Agent 任务书理解与蓝图编排协议（Intake & Blueprinting）

Agent 收到任务书（或用户的原始资料 + 需求）后，**严禁直接开始写代码或画图**。必须先完成“4 步语义理解与结构化编译”，将人类语言的任务书转化为机器可校验、逐页可执行的《开发蓝图》（`deck_blueprint.yaml`）。

---

## 第 1 步：完备性与认知边界审计（Completeness & Epistemic Audit）

Agent 逐项扫描任务书，回答 4 个门禁问题：

1. **硬字段是否齐备？**
   - 是否缺少 `language`、`target_slides`、`audience`、`central_hook`、`take_home_message`？
   - 若用户只给了论文/开题报告原文而没填 YAML，Agent 应先**反向抽取**出一份草案 `brief.yaml`，再运行 `validate_brief.py`。
2. **是否存在“无源数据”或“越界结论”？**
   - 扫描所有数字、百分比、温度/压力、公式：每一项能否映射回 `ground_truth_ledger` 中的某个 `id`？
   - 若任务书声称某结论但证据标签是 `HYPOTHESIS_UNVERIFIED`，Agent 必须自动降调语言（把“显著提升”改写为“拟检验是否提升/待验证”）。
3. **素材与版权是否闭环？**
   - 封面实拍图有没有路径/来源及署名？若没有，明确标为“待生成/待检索写实概念图并在页脚标注来源”。
4. **是否有阻塞性缺口？**
   - **仅当缺失关键事实（如核心实验数据、署名、是否已有实验结果）时**，向用户提出 ≤ 3 个聚焦问题澄清；非阻塞项（如具体页数微调、版式分配）由 Agent 按规范自主决策并写入蓝图供确认。

---

## 第 2 步：叙事压缩与“一页三锚点”拆解（Story Compression）

将 `story_beats` 拆解到具体每一页，强制遵循 **Assertion-Evidence（主张-证据）三锚点法则**：

1. **标题锚点 (`title`)**：必须是**具体问题**或**完整核心主张**，严禁使用空洞名词标题（禁止“研究背景”、“实验方法”、“总结”）。
   - 好标题：`为什么反复蒸馏也得不到无水乙醇？` / `改变压力，共沸组成会移动吗？` / `Dry Air Is Not Empty Air` / `Surprise: Half the Material, More Water`
   - 长度上限：中文 ≤ 18 字（双行强调标题 ≤ 22 字），英文 ≤ 10 词。
2. **核心视觉锚点 (`primary_visual`)**：每页必须有且只有 **1 个主视觉焦点**（概念示意图 / 矢量数据图 / 3线学术表 / 巨型 KPI 数字 / 流程图 / 矩阵图），绝不允许纯文字满屏堆砌，也不允许一页塞 2 个互相打架的复杂图表。
3. **底栏结论锚点 (`takeaway`)**：核心内容页底部的**陶土橙加粗总结句**（中文 ≤ 22 字 / 英文 ≤ 12 词），用一句话把这一页的因果/判断钉死（如 `分离靠汽液组成的差别`、`先识别问题，再筛选组合，最后验证改善来自哪里`）。
4. **演讲者备注分流 (`speaker_notes`)**：
   - 把画布正文砍到“扫码一眼读完”（中文 ≤ 75 字，英文 ≤ 55 词）。
   - 将完整口播逻辑、公式推导细节、过渡衔接句、完整文献列表全部写入 `speaker_notes`，确保每页口播时长与 `duration_min / slide_count` 匹配。

---

## 第 3 步：13 种版式节奏编排（Layout Choreography）

从 `03_design_system_and_layouts.md` 定义的 13 种标准版式（`L01`–`L13`）中为每页分配 `layout_id`，并强制满足 **5 条编排律**：

| 节奏规则 | 具体约束 | 校验方式 |
| :--- | :--- | :--- |
| **首尾锁定** | Slide 1 必为 `L01`（深色渐隐实拍封面）；末页必为 `L13`（极简致谢 + 可选核心文献） | 自动校验 |
| **首正过渡** | Slide 2 优先为 `L02`（淡化漂白实拍底图 + 左概念图/右定义或公式），建立空间连续性 | 建议/校验 |
| **相邻不重样** | 任意相邻两页不得使用相同的 `layout_id`（例如禁止连续两页 `L05` 或连续两页 `L08`） | 自动拦截 |
| **重心交替** | 连续“左图右文”不超过 2 页，第 3 页起切换为“左文右图 (`L06`)”、“横轴流程 (`L10`)”、“三栏综合 (`L08`)”或“全宽表格 (`L07`)” | 自动检查 |
| **收束必合成** | 倒数第 2 页（紧邻致谢页）优先使用 `L08`（三栏顶线总结）或 `L12`（分阶段计划/行动收束），形成结构闭环 | 人工/脚本提示 |

---

## 第 4 步：输出 `deck_blueprint.yaml` 并过 Gate 2

Agent 必须将理解结果固化为一份结构化的 `deck_blueprint.yaml`（字段契约见 `resources/blueprint_schema.yaml`），包含：
- `deck_meta`（与任务书一一映射）
- `visual_plan`（背景序列规划、主视觉资产清单及生成方式）
- `slides[]`（逐页记录：`slide_number`, `layout_id`, `background_tier`, `title`, `kicker`, `primary_visual`, `content_blocks`, `takeaway`, `footer_left`, `epistemic_tags`, `evidence_ids`, `speaker_notes`）

### Gate 2 自动化门禁校验
```bash
python3 scripts/validate_blueprint.py path/to/deck_blueprint.yaml --brief path/to/brief.yaml
```
脚本自动核验：
1. 每页必填字段完整性、页码连续性、总页数是否落在任务书 `target_slides` 区间；
2. 相邻页面是否重复 `layout_id`；
3. 单页画布字数是否超标（中文 > 85 字警告 / > 110 字拦截；英文 > 65 词警告 / > 85 词拦截）；
4. 所有 `evidence_ids` 是否真实存在于任务书的 `ground_truth_ledger`（杜绝编造引用）；
5. 凡含 `CONCEPTUAL_MODEL` 或 `HYPOTHESIS_UNVERIFIED` 标签的页面，其 `footer_left` 或正文是否包含明确免责/限定词；
6. 全套标点语言一致性（英文页禁止全角标点）。

**只有 Gate 2 返回 `PASS` 后，才允许进入 Stage 3 开发制作。**
