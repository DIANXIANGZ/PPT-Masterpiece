# PPT Masterpiece v1.2.0

本版支持根据图片比例和讲解任务安排整图、局部放大及多图对照，增加商务产品、科研观测和艺术展览示例，并加强数据、裁切和预览完整性检查。

下载 PPT-Masterpiece-v1.2.0.zip 并解压，将 editorial-sci-slides 文件夹放入所用工具的技能目录。示例和测试素材的来源见 tests/fixtures/ASSET_LICENSES.md。

## 已知限制

自动检查可能漏报退货率公式的分子与分母倒置。使用前请对照原始数据人工核对公式、单位和统计口径。桌面 PowerPoint 放映、编辑往返与独立盲评仍待验证。

在 d744ca8 基线上补齐旧版发布资产后，自动检查 9 项通过，1 项待核。另以模拟库位图验证了指定区域的放大与定位。复现步骤见 docs/T1_T6_ACCEPTANCE_REPORT.md。
