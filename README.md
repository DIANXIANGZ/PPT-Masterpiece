# PPT Masterpiece

准备课堂汇报、课题组会或论文答辩时，你可以把论文、笔记或一个初步想法交给 PPT Masterpiece。它会帮你梳理重点，列出每页要讲的内容，再做成一份可以在 PowerPoint 里继续编辑的 PPT。

## 两种模式怎么选？

**预设模式（preset）** 适合想先把内容讲清楚、没有指定版式的汇报。给出主题或材料、听众和时长，PPT Masterpiece 会安排每页的重点，从内置版式中选择适合讲解、对比或总结的页面，用深蓝和橙色突出重点。中文标题默认使用黑体，正文使用宋体。

> 请用预设模式做一份 8 分钟的课堂汇报，给第一次学蒸馏的同学解释为什么反复蒸馏也得不到无水乙醇。先用示意图讲原理，再用一页总结。

**自定义模式（custom）** 适合有指定模板、图表或内容要求的汇报。你可以上传学校的 PowerPoint 模板，沿用它的配色和版式，也可以只指定字体、页面比例、章节顺序或必须保留的原文。制作后会按这些要求逐项检查。**没有模板也能用自定义模式。**

> 同样讲乙醇蒸馏，请用学院的答辩模板，保留校徽。第 3 页放我上传的汽液平衡图，完整显示坐标轴和图例，最后一页逐字保留我的结论。

## 示例 PPT 预览

点击图片可查看大图，点击图片下方的链接可直接下载对应的 PowerPoint 文件。每份示例都保留了可编辑的文字，背景图片可替换。

| 冰川的边界 · 全幅封面 | 荷叶效应 · 图文分栏 |
| :---: | :---: |
| ![冰川的边界](docs/example-1.png) | ![水珠为什么会滚下荷叶](docs/example-2.png) |
| [下载《冰川的边界》 · PPTX · 2 页](https://github.com/DIANXIANGZ/PPT-Masterpiece/releases/download/v1.0.0/Glacier.pptx) | [下载《荷叶效应》 · PPTX · 2 页](https://github.com/DIANXIANGZ/PPT-Masterpiece/releases/download/v1.0.0/Lotus.pptx) |
| **乙醇含量 · 比例对比** | **土星环的秘密 · 天文科普** |
| ![乙醇摩尔分数与质量分数对比](docs/slide-3.png) | ![金色土星环与黑色太空背景](docs/saturn.png) |
| [下载《乙醇蒸馏》 · PPTX · 6 页](https://github.com/DIANXIANGZ/PPT-Masterpiece/releases/download/v1.0.0/Ethanol.pptx) | [下载《土星环的秘密》 · PPTX · 2 页](https://github.com/DIANXIANGZ/PPT-Masterpiece/releases/download/v1.0.0/Saturn.pptx) |

乙醇蒸馏示例使用预设模式，其他三份使用自定义模式。冰川、荷叶和土星背景由 AI 生成，仅用于演示排版。

## 它会怎样帮你做 PPT？

1. **明确需求。** 整理汇报主题、听众、时长和页数，标出还需要你补充的信息。
2. **拟定大纲。** 列出每页的标题、要点和配图建议，把适合口头讲解的内容放进演讲者备注。
3. **制作幻灯片。** 按大纲排版文字和图表，生成可编辑的 PowerPoint 文件。
4. **检查成稿。** 检查文字是否重叠、图片是否变形、指定内容是否遗漏，并生成逐页预览，方便你核对。

<details>
<summary>查看各步骤的详细说明</summary>

- [整理制作需求](./editorial-sci-slides/references/01_brief_spec.md)
- [规划每页内容](./editorial-sci-slides/references/02_intake_and_blueprint.md)
- [选择配色和版式](./editorial-sci-slides/references/03_design_system_and_layouts.md)
- [检查成稿](./editorial-sci-slides/references/04_qa_acceptance_protocol.md)
- [使用自己的模板](./editorial-sci-slides/references/05_custom_mode_workflow.md)

</details>

## 安装方式

1. 在 [发布页面](https://github.com/DIANXIANGZ/PPT-Masterpiece/releases/latest) 下载 PPT Masterpiece 压缩包并解压。
2. 将包含 `SKILL.md` 的 `editorial-sci-slides` 文件夹整体复制到所用 AI 工具的技能目录。具体位置请参阅该工具的安装指南。
3. 重新加载技能或重启工具，打开新对话即可使用。

首次生成 PPT 时，如果工具提示缺少 Python 依赖，可以让它帮你安装 `PyYAML`、`python-pptx` 和 `Pillow`。

安装后可以试着这样说：

> 请用 PPT Masterpiece 根据这篇论文制作一份 10 页的中文学术汇报 PPT，先给我看每页的大纲。
