# PPT Masterpiece

准备课堂汇报、课题组会或论文答辩时，你可以把论文、笔记或一个初步想法交给 PPT Masterpiece。它会帮你梳理重点，列出每页要讲的内容，再做成一份可以在 PowerPoint 里继续编辑的 PPT。

## 需要准备什么？

- **没有模板也可以。** 告诉它讲什么、讲给谁听、预计讲多久。它会根据这些信息安排内容，选用内置的配色和版式。
- **有指定模板时，** 把 PPT 模板和要用的图表一起发给它。你也可以指定字体、颜色，或告诉它哪些原话必须保留。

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
