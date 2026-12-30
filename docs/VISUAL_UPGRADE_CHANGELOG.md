# PPT Masterpiece 视觉能力升级变更与评审交付说明（复核修订版）

- **代码基线**: `v1.1.0`（Git `d744ca8`；`releases/v1.1.0/` 5 件发布资产经 `SHA256SUMS.txt` 复核 100% 零改动；本次仍保持评审候选态，未提前定版本号或发布 Release 标签）
- **核心依据**: 《PPT Masterpiece 视觉升级开发说明书（产品设计与工程验收稿，33 页）》与首轮复核意见（`必修 1–3` + 三类场景视觉复核反馈）

---

## 一、首轮复核必修改进清单（必修 1–3）

| 复核编号 | 复核指出的根因 | 本轮实际落地改动与回归防线 |
| :--- | :--- | :--- |
| **必修 1 · 经营封面分母口径倒置与精度说明** | `upgrade_02_ops_order_returns` 第 1 页将分子（“签收后 15 日内闭环退货订单”）误写成“口径分母”，且未说明 15 日观察截尾与 `11.24855%` vs `11.248%` / `72.5%` vs `72.4%` 的展示精度差异 | 1. 改写第 1 页元数据与讲稿：显式给出 `退货率 = 签收后 15 日内完成退货的订单数 ÷ 同期已发货订单数（剔除发货前取消单）`，明确截至次年 1 月 15 日完成 15 日观察（未满期不入分母），并在讲稿与副注披露原始精确值与展示精度口径；<br>2. 在 `qa_audit.py` 新增 `denominator_spec` 语义校核，并在 `T3-D01/D02` 增设**“只改分母文字表述、保留全部数字不变”**对抗测试，实测精准拦截（`P0 DenominatorMismatch`） |
| **必修 2 · 默认 Git 配置 `A08` 误报与单包解包复现参数** | `run_t1_t6_acceptance.py` 此前未暴露 `--baseline-dir` / `--release-dir` 导致单独解包评审包直接报错；在 `d744ca8` 干净机器放入 `releases/v1.1.0/` 未跟踪资产后，旧版 `A08` 因 `git status --porcelain` 非空误报失败 | 1. 在 `run_t1_t6_acceptance.py`、`run_visual_upgrade_tests.py`、`build_visual_upgrade_showcases.py` 与 `tests/test_env_utils.py` 统一支持并透传 `--assets-dir`、`--baseline-dir`（支持目录或 `.zip`）与 `--release-dir`；<br>2. `A08` 改为比较测试前后目录文件哈希集合与 Git 状态变化（不依赖 `.gitignore` 绕过，天然兼容未跟踪的既有发布文件），并独立核验 `SHA256SUMS.txt` 5 件资产，附带 1 字节篡改负例与缺文件负例自检 |
| **必修 3 · `T5` 逐页解码完整性与 `T6` 诚实边界** | 旧版 `T5` 仅校验两张固定文件名，未按每份 PPTX 实际页数校验每页渲染图；`B18` 掌机属于既定图录素材，不应充当独立陌生题材 `T6` 通过 | 1. `T5` 升级为读取每份 PPTX 实际页数 `N`，对全部 9 份 PPTX 共 **38 张全尺寸页图 (`slide_01..slide_NN.png`) 与 18 张缩略拼版 (`contact_sheet*.png`)** 逐文件做 PIL 图像解码核验，并增设“移走 `slide_01.png` 负例”（精准点名缺失文件名并 FAIL）；<br>2. 将 `B18` 掌机诚实降级并重命名为常规回归项 **`T6-REG`**，将“评审者独立提供未知题材首次直出”诚实标为 **`T6-UNSEEN: PENDING`**，同时提供无样例定制的通用一键入口 `editorial-sci-slides/scripts/run_standard_pipeline.py` |

---

## 二、视觉复核重点重构清单（商务 / 科研 / 画廊艺术 / 盲评诚实标注）

1. **商务与产品展示（4 页连贯单一产品提案）**：`examples/domain_01_business_product/Domain_01_Business_Product_4p.pptx`
   - 彻底去除跨题材拼盘，全篇围绕 **Sony WM-FX421 随身听复刻立项** 展开：整机外观观察 → 控制区自动任务切换（整机红框定位 + 原生 `<a:srcRect>` 放大）→ 复刻市场渗透双分母（新品销量占比 vs 在用存量占比）分列隔离 → 模具评审前待补拍清单（侧面接口与标尺照片边界）。
2. **科研证据与图表（5 页连贯哥伦比亚冰川专题）**：`examples/domain_02_science_evidence/Domain_02_Science_Evidence_5p.pptx`
   - 全篇围绕 **阿拉斯加哥伦比亚冰川 1986–2019 退缩与断面动态** 展开：1986 固定岩体基准 → 1986 vs 2019 同地跨期对照（保留指北针与 5 km 标尺，严守像素位移边界）→ 1986 中碛交汇与冰舌崩解前缘原生局部细读 → 5 条模拟冰川断面流速同轴叠合视图（保留 2005 年 `88.5 m/d` 峰值）→ 同一批原数据 5 行分面降噪视图（保留灰线参照与 `0–100 m/d` 锁轴）。
   - 独立多通道荧光对抗夹具（`S04`）迁出至 `tests/fixtures/s04_fluorescence_case/`，专供 `T3-SCI` 验证“只互换裁切框”精准拦截，不破坏科研样稿的叙事连贯性。
3. **艺术展示与策展海报（4 页真画廊策展视觉，16:9 与 4:3 双版）**：`examples/domain_03_art_exhibition/Domain_03_Art_Exhibition_16x9_4p.pptx` & `Domain_03_Art_Exhibition_4x3_4p.pptx`
   - **彻底摒弃汇报式顶部灰横线与橙色结论条**（`header_rule=0`、`takeaway=0`），改为围绕《富岳三十六景·神奈川冲浪里》特展的博物馆画廊视觉体系：深普鲁士蓝 `#101A24` 入口海报 → 素雅暖白展墙全貌与右侧展签（保护浪腹远山留白区）→ 左全貌定位图 + 右双原生局部细读 → 深色画廊延伸单元海报（验证竖幅原边保护与 16:9 / 4:3 双屏长中文展名冒号处语义折行，零孤字孤标点）。
4. **经营复盘纯数据（4 页，零照片，必修 1 修复版）**：`examples/upgrade_02_ops_order_returns/Upgrade_02_Ops_Orders_Returns_4p.pptx`
5. **工业产品拆解与温升评估（6 页）**：`examples/upgrade_01_industrial_cell/Upgrade_01_Industrial_18650_Cell_6p.pptx`
6. **竖版产品常规回归基准（`T6-REG`，3 页）**：`examples/domain_04_unseen_material_t6/T6_Unseen_GameBoy_FirstPass_3p.pptx`
7. **同输入盲评对照（`v1.1.0` vs 升级版）**：`examples/upgrade_blind_comparison/`（`BLIND_REVIEW_KEY.md` 已诚实标注第 1/4 页结构像素一致、主要差异集中于第 2/3 页版式自适配）

---

## 三、复现命令（支持单评审包解包与完整仓库两种场景）

### 场景 A：完整仓库内运行（含 `releases/v1.1.0/`）
```bash
python3 tests/run_t1_t6_acceptance.py
```

### 场景 B：单独解包评审包运行（显式传入基线与发布清单目录）
```bash
python3 tests/run_t1_t6_acceptance.py \
  --baseline-dir /path/to/PPT-Masterpiece-v1.1.0.zip \
  --release-dir /path/to/releases/v1.1.0
```

### 场景 C：评审者提供独立未知题材时（`T6-UNSEEN` 通用入口）
```bash
python3 editorial-sci-slides/scripts/run_standard_pipeline.py \
  --work-dir /path/to/unseen_case \
  --output Unseen_FirstPass.pptx
```

---

## 四、测试报告与诚实边界声明（`PENDING` 项）

- **工程验收报告（T1–T6）**：`docs/T1_T6_ACCEPTANCE_REPORT.md`（9 项自动化全部 `PASS`，`T6-UNSEEN` 诚实标为 `PENDING`）
- **基线回归报告（A01–A08 + T01–T07）**：`docs/VISUAL_UPGRADE_TEST_REPORT.md`（8/8 `PASS` + 7/7 `PASS`）
- **盲评与人工复测表**：`docs/REVIEW_RECORD_TEMPLATE.md`
- **诚实待核项（`PENDING`）**：
  1. 当前沙箱未安装桌面版 Microsoft PowerPoint 与 LibreOffice，所有预览均由 `pillow_preview` 渲染；**桌面版 PowerPoint 实际放映核对与 `T4` 编辑往返窗口截图待人工补齐**。
  2. **`T5` 400px 匿名盲评与三类场景美学定版**仍保持 `PENDING`，待项目负责人审阅后拍板。
  3. **`T6-UNSEEN` 独立陌生题材首次直出**保持 `PENDING`，待收到评审者新材料后按 `run_standard_pipeline.py` 运行并原样存档首版与修订记录。
