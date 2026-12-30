# PPT Masterpiece 工程验收与对抗测试报告（T1–T6 + 复核修订验证）

- **执行时间**: `2026-12-30 18:23:21`
- **补丁基线**: Git `d744ca8`（`v1.1.0`）；`releases/v1.1.0/` 零改动
- **自动化汇总**: **9 PASS / 0 FAIL / 1 PENDING**（`T6-UNSEEN` 诚实保持 `PENDING`，绝不用既有图录素材冒充独立未知题材）
- **技术通过 vs 视觉认可分离声明**: 自动化仅验证文件、数据绑定、裁切血缘与规则；**桌面 Microsoft PowerPoint 实际放映与 T4 窗口截图、T5 独立盲评、T6 评审新题材实测均保持 `PENDING`**。

## 一、验收总览

| 编号 | 验收项 | 状态 | 验证证据 | 待人工/环境补齐项 |
| :---: | :--- | :---: | :--- | :--- |
| **T1** | 干净环境、零个人路径、显式参数与失败保护 | **PASS** | 个人绝对路径扫描命中=0；缺依赖失败退出(exit=1)且原有成品哈希零变化=True；v1.1.0 基线解析成功=True。 | 无 |
| **T2** | 旧版全量回归（T01–T07 + A01–A08）与发布资产清单核验 | **PASS** | A01–A08（含隔离副本 T01–T07 7/7 PASS 及前后 Git/哈希零变动与篡改负例）=True；独立目录 SHA256SUMS 核验=True（5件）。 | 无 |
| **T3-D01/D02** | 商务逐项绑定 + 仅改分母表述保留数字失败（必修 1） + 汇总自洽 | **PASS** | 重排PASS=True | 互换百分比双月FAIL=True | 改标签FAIL=True | 改柱高FAIL=True | 旋转PENDING=True | 表格互换FAIL=True | 仅改分母保数字FAIL=True | 汇总11.40%FAIL=True。 | 无 |
| **T3-BIZ** | 单一产品连贯提案同图换任务构图变化（B17）与双分母隔离防线 | **PASS** | WALKMAN 外观页0局部 vs 控制区页自动生成红框+原生局部=True；第3页同单位混并不同分母拦截FAIL=True。 | 无 |
| **T3-SCI** | 连贯冰川科研 + 独立荧光夹具对抗（异地拦截/缺日期PENDING/荧光互换裁切/多序列异常值） | **PASS** | 异地拦截FAIL=True | 缺日期PENDING=True | S04互换裁切FAIL=True | 同数据叠合vs5行分面=True | 篡改异常峰88.5FAIL=True。 | 无 |
| **T3-ART** | 画廊展览海报（零汇报横线/橙条）+ 远山保护区拦截与避让 + 16:9/4:3 语义折行 | **PASS** | 误压远山P0拦截=True | 自动避开远山切分栏=True | 16:9与4:3双过QA且零汇报横线/橙条+冒号折行=True。 | 无 |
| **T4** | 编辑往返（改标题 + 换一张图 + 移动一处局部，其余裁切/图表/备注不变） | **PASS** | 改标题=True | 换图=True | 移动局部=True | 其余<a:srcRect>不变=True | 图表异常点不变=True | 5页备注100%保留=True。 | 桌面版 Microsoft PowerPoint 实际版本号、修改保存重开与实际放映截图待人工补录。 |
| **T5** | 全量 9 套样稿逐页解码核验（含缺页负例）与盲评准备 | **PASS** | 9 份 PPTX 共 38 页全尺寸页图及 18 张缩略拼版全部逐文件 PIL 解码通过=True；移走 slide_01.png 负例精准定位失败=True。 | 人工按说明书第 9 页独立完成 400px 盲评与桌面 PowerPoint 实际放映审美裁定。 |
| **T6-REG** | 竖版产品常规回归首次直出（B18 既有图录素材，非独立未知题材） | **PASS** | T6_Unseen_GameBoy_FirstPass_3p.pptx 常规回归 Gate A PASS=True；标准未知题材一键入口 run_standard_pipeline.py 就绪=True。 | 无 |
| **T6-UNSEEN** | 评审者独立提供新题材首次直出验证（待核） | **PENDING** | 当前尚未收到开发结束后评审者提供的独立未知题材；已提供标准入口脚本 scripts/run_standard_pipeline.py，待收到新材料后原样保存输入、首次直出与后续修订。 | 待评审者提供独立新题材并通过 scripts/run_standard_pipeline.py 完成实测。 |

## 二、干净环境复现与参数说明（必修 2）
1. 准备条件：在基线 `d744ca8` 仓库中覆盖本次评审包，并确保 `releases/v1.1.0/`（或显式 `--release-dir`）包含 `SHA256SUMS.txt` 所列的 5 件 `v1.1.0` 发布资产（若未携带发布目录，也可传入 `--baseline-dir <v1.1.0 源码目录或 zip>`）。
2. 保持默认 Git 配置（无需任何 `.gitignore` 忽略规则），执行：
```bash
python3 examples/build_visual_upgrade_showcases.py --release-dir releases/v1.1.0
python3 examples/build_three_domain_showcases.py
python3 tests/run_t1_t6_acceptance.py --release-dir releases/v1.1.0
```
