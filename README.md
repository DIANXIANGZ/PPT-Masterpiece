# PPT Masterpiece (`editorial-sci-slides`)

把论文、笔记或一个主题做成可编辑的 PowerPoint。你可以使用内置版式，也可以上传自己的模板、指定图表和章节顺序。

[简体中文](./README.md) | [English](./README_EN.md) | [隐私与授权说明](./docs/PRIVACY_AND_LICENSE_NOTES.md) | [v1.1.0 发布说明](./releases/v1.1.0/RELEASE_NOTES_v1.1.0.md)

[下载 v1.1.0 安装包](https://github.com/DIANXIANGZ/PPT-Masterpiece/releases/download/v1.1.0/PPT-Masterpiece-v1.1.0.zip) · [查看安装方式](#安装方式)

## 四套完整示例预览（先看成品，再选模式）

以下四套演示文稿均由 `editorial-sci-slides` 流水线完整生成（含封面、目录、核心内容、图表、结论与来源，标题与正文均为原生可编辑文本框；图件注明来源与示意口径）：

<table>
  <tr>
    <td width="50%" valign="top">
      <img src="./examples/previews/01_battery_preview.png" alt="新能源电池材料研究进展预览" width="100%" />
      <br />
      <strong>1. 新能源电池材料研究进展</strong>（预设模式 · 12 页）<br />
      文件：<code>Battery_Materials_Research_12p.pptx</code> · <a href="https://github.com/DIANXIANGZ/PPT-Masterpiece/releases/download/v1.1.0/Battery_Materials_Research_12p.pptx">下载 PPTX</a> · <a href="./examples/01_battery_materials/qa_report.md">质检报告</a><br />
      <sub>亮点：横向材料对比表标明单位、0.1C 口径与出处，拒绝跨条件排名，专设待验证开放问题页。</sub>
    </td>
    <td width="50%" valign="top">
      <img src="./examples/previews/02_glacier_preview.png" alt="冰川消融与全球气候变化预览" width="100%" />
      <br />
      <strong>2. 冰川消融与全球气候变化</strong>（预设模式 · 8 页）<br />
      文件：<code>Glacier_Melt_Climate_8p.pptx</code> · <a href="https://github.com/DIANXIANGZ/PPT-Masterpiece/releases/download/v1.1.0/Glacier_Melt_Climate_8p.pptx">下载 PPTX</a> · <a href="./examples/02_glacier_climate/qa_report.md">质检报告</a><br />
      <sub>亮点：全幅极地冰川概念封面 + 遥感边界/误差带曲线，严格区分示意图与真实评估数值。</sub>
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <img src="./examples/previews/03_lotus_preview.png" alt="仿生材料与荷叶效应自定义模板预览" width="100%" />
      <br />
      <strong>3. 仿生超疏水材料与荷叶效应</strong>（自定义模板模式 · 8 页）<br />
      文件：<code>Lotus_Bionics_Custom_8p.pptx</code> · <a href="https://github.com/DIANXIANGZ/PPT-Masterpiece/releases/download/v1.1.0/Lotus_Bionics_Custom_8p.pptx">下载 PPTX</a> · <a href="./examples/03_lotus_bionics_custom/qa_report.md">质检报告</a><br />
      <sub>亮点：真实继承实验室自定义母版，保护右上角徽标与底部横条无遮挡，原图零裁切零畸变。</sub>
    </td>
    <td width="50%" valign="top">
      <img src="./examples/previews/04_ai_trends_preview.png" alt="人工智能产业发展趋势预览" width="100%" />
      <br />
      <strong>4. 人工智能产业发展趋势（2021–2026）</strong>（预设模式 · 10 页）<br />
      文件：<code>AI_Industry_Trends_10p.pptx</code> · <a href="https://github.com/DIANXIANGZ/PPT-Masterpiece/releases/download/v1.1.0/AI_Industry_Trends_10p.pptx">下载 PPTX</a> · <a href="./examples/04_ai_industry_trends/qa_report.md">质检报告</a><br />
      <sub>亮点：先限定统计窗口与口径，趋势图清晰切分历史统计区间与 2026E* 预测区间。</sub>
    </td>
  </tr>
</table>

<details>
<summary><strong>更多示例与历史参考入口</strong></summary>

- Skill 内置最小端到端示例（已脱敏）：[`editorial-sci-slides/examples/sample_ethanol_brief_to_blueprint.yaml`](./editorial-sci-slides/examples/sample_ethanol_brief_to_blueprint.yaml)
- [乙醇蒸馏与土星环示例](https://github.com/DIANXIANGZ/PPT-Masterpiece/releases/tag/v1.0.0)

</details>

---

## 核心功能与双模式对比

| 维度 | Mode A · 预设模式 (`preset`) | Mode B · 自定义模式 (`custom`) |
| :--- | :--- | :--- |
| **适用场景** | 只有主题/论文/素材，无自有模板 | 已有 `.pptx` 模板、本地原图、自定义配色/字体或必填大纲 |
| **排版与字体** | 内置暖沙-冰蓝清透体系；**中文标题黑体、正文宋体**（自动写入 `<a:ea>` 东亚字体） | 优先级：**用户明确要求 > 模板母版 > 预设默认值**；支持精密 cm 坐标与动效 |
| **素材与保护区** | 内置纯净图表引擎 + 13 种标准版式 (`L01`–`L13`) | `inspect_template.py` 自动识别校徽/页眉保护区，检查遮挡与原图裁切 |
| **验收报告 (v1.1.0)** | 8 项静态 XML 审计 + 逐页渲染复核 | 追加 **逐条证据化验收**（`slide_count`、`verbatim`、`outline_order`、`required_assets`），未知/旧规则标 `PENDING`，交由人工核验 |

---

## 安装方式

1. 下载并解压安装包，将含有 `SKILL.md` 的 `editorial-sci-slides` 文件夹复制到所用 AI 工具的技能目录。已有同名目录时请先备份。
2. 在解压目录中执行下面的命令，安装 Python 依赖。
3. 重新加载技能或开始新对话。使用 Bash 安装时可运行 `bash install.sh --help` 查看目标，升级时加 `--upgrade` 自动备份旧版。

```bash
cd editorial-sci-slides
python3 -m pip install -r requirements.txt
```

- 核心依赖：`PyYAML`、`python-pptx`、`Pillow`
- 可选高质量渲染后端（推荐用于 Gate B 视觉验收）：安装 `LibreOffice`（`soffice`）+ `PyMuPDF`（`pip install PyMuPDF`）或 `pdftoppm`；macOS 亦可使用 Keynote 导出。

---

## 首次使用示例

安装并重启/新建 Agent 对话后，可直接发送以下提示词触发完整四阶段流水线：

> “请根据这篇论文做一份 8 分钟的中文组会汇报。先给出逐页大纲，图表保留原始单位和出处，材料中没有的数据请标注待补充。”

如需使用自定义模板，在消息中附带您的 `.pptx` 模板与图片路径，Agent 会自动按 `resources/brief_template_custom.yaml` 组织任务书并逐条产出验收证据。

---

## 常见问题与已知限制

1. **为什么中文在 PowerPoint 中有时会变回默认字体？**
   v1.1.0 已在 `build_deck.py` 中为预设与自定义模式同步写入 `<a:ea>` 东亚字体属性。若打开 PPTX 的目标系统缺少指定字体（如 Linux 缺少 `SimHei`/`SimSun`），系统或渲染器会按实际可用字体回退并在 `render_notice.txt` 中明确记录。
2. **没有安装 LibreOffice 时，内置 `pillow_preview` 预览可替代 PowerPoint 检查吗？**
   **不可以。** `pillow_preview` 仅用于无外置办公软件环境下的快速版面结构预览，程序会在日志与 `render_notice.txt` 中标明限制；正式交付前请务必在 PowerPoint / Keynote 或 LibreOffice 渲染结果中完成逐页复核。
3. **为什么某条验收标准在报告中显示 `PENDING`？**
   v1.1.0 禁止对未知检查项、旧版纯文字自由规则或人工/视觉项自动放行。所有无法用结构化证据判定的规则都会明确标为 `PENDING` 交由人工核验。

---

## 许可与隐私说明

- 隐私脱敏、历史提交/旧发布包风险提示及原创示例素材授权范围详见 [docs/PRIVACY_AND_LICENSE_NOTES.md](./docs/PRIVACY_AND_LICENSE_NOTES.md)。
- 代码开源许可证由仓库所有者在仓库根目录 `LICENSE` 文件中最终确定。
