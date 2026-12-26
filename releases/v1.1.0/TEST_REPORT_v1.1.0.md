# PPT Masterpiece v1.1.0 回归测试记录（T01–T07）

- **Python 实测基线**：`3.12.16`（macOS arm64）
- **总览**：`7 / 7 PASS`（零失败项）

| 编号 | 结果 | 实测结论与证据 |
| :---: | :---: | :--- |
| **T01** | **PASS** | 6 页 PPTX 同时检验 `slide_count=6`（PASS）与 `slide_count=99`（FAIL），两项独立给出准确证据且整体返回非零退出码 1。 |
| **T02** | **PASS** | 未知检查项、旧版纯文字规则与人工检查项均标记 `PENDING`（3/3），报告明确解释原因且 `--strict-final` 阻止签发最终通过。 |
| **T03** | **PASS** | 注入删除原句、章节倒序、裁切+拉伸必选图 3 项异常全部精准定位并 FAIL；恢复后 4/4 结构化验收项全绿 PASS。 |
| **T04** | **PASS** | 预设模式东亚字体 `<a:ea>` 校验通过（标题 ['SimHei'] / 正文 ['SimSun']）；自定义模式字体生效且实验室徽标保护区零遮挡。 |
| **T05** | **PASS** | 含空格路径初装、拒绝静默覆盖、模拟复制失败保护、模拟启用失败自动回滚、`--upgrade` 备份保留及兄弟目录零干扰 6/6 全通过。 |
| **T06** | **PASS** | 发布包独立解压后预设与自定义双模式均成功产出可打开 PPTX；全量扫描压缩包、4 份公开 PPTX（含 XML/属性/备注）及首页未命中配置的隐私检查规则。 |
| **T07** | **PASS** | 首页中英文全部下载与预览链接核验一致；4 份示例页数（12/8/8/10）、1600×900 预览图、原生可编辑文本框与 SHA-256 清单全部吻合。 |

## SHA-256 校验值
```text
6b9c37f672a8102979f9502f605dece825b29f33910610f7a905642de3e40c0e  examples/01_battery_materials/Battery_Materials_Research_12p.pptx
8fa1d6f67a5dff84a272add0de003bd703c8a7d75d838161af9e5c559bab4d83  examples/02_glacier_climate/Glacier_Melt_Climate_8p.pptx
526dac93ec82aa3e36edbdea8a60eabb1b7a4f5ceaa2077cbb7f188370d941c7  examples/03_lotus_bionics_custom/Lotus_Bionics_Custom_8p.pptx
730eba4c1b00bce6481ea7c6b93e2d700e202138a9438194197503552997a515  examples/04_ai_industry_trends/AI_Industry_Trends_10p.pptx
7d0b0c891c7e8a2699a35d9bca18c390d9d88e3984b7e9127374e8c3edfa665f  releases/v1.1.0/PPT-Masterpiece-v1.1.0.zip
```
