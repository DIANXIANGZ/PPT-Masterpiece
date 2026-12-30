# PPT Masterpiece 视觉能力升级测试报告（A01–A08 + T01–T07 回归）

- **执行时间**: `2026-12-30 18:23:18`
- **基线参照**: `v1.1.0` 稳定版（只读快照，且 `releases/v1.1.0/` 零改动）
- **自动化用例汇总**: **8 / 8 PASS**（含 `A08` 覆盖 `v1.1.0` `T01–T07` 7/7 PASS）
- **重要未验证项（诚实声明）**: 当前运行环境未安装桌面版 Microsoft PowerPoint 或 LibreOffice，故所有缩略图与页图均由 `pillow_preview` 简化后端渲染；**桌面 PowerPoint 播放实测、A07 桌面版修改前后窗口截图、以及人工 400px 盲评终审均标记为 `PENDING`**，尚未签发正式版本号或发布包。

## 测试结果总览（A01–A08）

| 编号 | 测试场景 | 自动化状态 | v1.1.0 基线记录 | 升级版验证证据 | 人工/待补项 |
| :---: | :--- | :---: | :--- | :--- | :--- |
| **A01** | 同图异任务焦点区分 + 局部清晰度不足提示补拍 | **PASS** | v1.1.0 无 analyze_assets.py（exists=False）与 slide_task / 局部像素清晰度拦截能力。 | 第2页全貌(无srcRect)与第3页2处特写(不同原生<a:srcRect>)同源字节一致=True；137×127px 裁切触发 analyze_assets INSUFFICIENT_DETAIL=True、Gate2 补拍提示=True、QA DETAIL_RES PENDING(exit=2)=True。 | 无 |
| **A02** | 横图换竖图 + 倍增长标题自适应与冲突显式上报 | **PASS** | v1.1.0 固定标头框高 0.68in、分隔线 y=1.34in（与两行长标题相撞）、竖图居中左移至 x=2.767in。 | 升级版分隔线自动下移至 y=1.827in(>=标题底 1.747in)、竖图左栏重配至 x=1.827in 且 QA P0=0/P1=0=True；极端超长标题触发 [LAYOUT ADAPT]+[LAYOUT CONFLICT]=True 且必需文字 100% 未截断=True。 | 无 |
| **A03** | 连续指标对照 + 换算单位报警（不自动换算）+ 原文数值单位核查 | **PASS** | v1.1.0 无 comparison_group / data_check 核查（未识别单位突变 Wh/kg: True）。 | 同口径第4–5页通过；单位改为 Wh/kg 时 Gate2 明确报警不自动换算=True、QA 标 CMP_S05 PENDING(exit=2)=True、数值保持 131.8 未擅改=True；篡改原数据 199.9 命中 P0 DataMismatch(exit=1)=True。 | 无 |
| **A04** | 纯数据无图版面不编造照片 + 必选素材缺失精准报错并保持草稿状态 | **PASS** | v1.1.0 Gate1 对缺图返回 exit=1，但未说明受影响页码与草稿阻断状态。 | 纯数据 4 页样稿非背景图片数=0(True)；删除必选图 CELL_GRID.jpg 后 Gate1 返回 exit=1 并明确资产名与草稿状态=True，Gate2 精准指明受影响页 Slide 2=True。 | 无 |
| **A05** | 导出 PPTX 篡改与编组隐藏/离画布全防线（6 项对抗+合法子用例） | **PASS** | v1.1.0 对换错图(exit=1)与 hidden=1 隐藏整图(exit=1)均无法识别图像血缘与隐藏/离画布编组。 | (a)换错图P0拦截=True | (b)hidden=1整图P0+AC2 FAIL=True | (c)编组拖出画布P0+AC2 FAIL=True | (d)删图留孤立图注P0+P1=True | (e)2层合法嵌套组PASS=True | (f)旋转组退化PENDING(exit=2)=True。 | 无 |
| **A06** | 含徽标与页脚自定义模板优先级（任务书 > 模板 > 默认） | **PASS** | v1.1.0 03_lotus_bionics_custom 已通过 T04/T03 徽标保护区与字体校验。 | 升级版全链路 inspect/merge/Gate1/Gate2/build/QA 均返回 0，P0=0/P1=0/AC FAIL=0，原句、章节顺序、演讲备注与徽标保护区零遮挡全部保持通过。 | 无 |
| **A07** | 导出 PPTX 原生可编辑性（独立改字/换图，其余对象无破坏） | **PASS** | v1.1.0 原生文本框可编辑，但无原生 <a:srcRect> 局部细节与原生柱图组合编辑测试。 | 重开校验通过：第1页标题已独立修改、第2页图片已独立替换；第3页2处<a:srcRect>取景框(2)与第4页5根原生柱图(5)保持 100% 完整未受影响。 | 桌面版 Microsoft PowerPoint 实际版本号与修改前后窗口截图待人工打开 PPTX 补齐（当前沙箱无桌面 PowerPoint / LibreOffice）。 |
| **A08** | v1.1.0 全量回归（T01–T07）、旧样例兼容与 releases/v1.1.0/ 清单校验及前后零变动 | **PASS** | v1.1.0 基线 T01–T07 7/7 PASS，4 份旧样例（12/8/8/10 页）全部有效。 | 隔离副本 T01–T07 7/7 PASS=True；4 份旧样例可打开=True；发布目录独立 SHA256SUMS 校验=True（5件）、运行前后目录哈希与 Git 状态零变动=True、篡改/缺件负例拦截=True。 | 无 |

## 可复现命令
```bash
# 1. 重新生成两套跨领域样稿与同输入盲评对照（Scheme A = v1.1.0, Scheme B = 升级版）
python3 examples/build_visual_upgrade_showcases.py

# 2. 运行 A01-A08 全量自动化测试与 v1.1.0 T01-T07 回归
python3 tests/run_visual_upgrade_tests.py
```
