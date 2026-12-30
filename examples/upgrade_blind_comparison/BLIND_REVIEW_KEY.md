# 同输入盲评对照说明（先看缩略图，再看揭晓表）

## 建议评审顺序
1. 先打开 `preview_A/contact_sheet_400px.png` 与 `preview_B/contact_sheet_400px.png`（约 400 px 缩略图，隐藏版本标识），对照第 2 页「竖版实尺照 + 倍增长度标题」的整体版面重心、标题是否压横线、左右栏留白平衡。
2. 再打开全尺寸页图 `preview_A/slide_02.png` 与 `preview_B/slide_02.png` 核查细节。
3. 最后查阅下方映射表确认对应版本。

## 版本映射揭晓
| 盲评编号 | 对应代码基线 | 可编辑文件 | 400px 缩略图 |
| :---: | :--- | :--- | :--- |
| **Scheme A** | `v1.1.0` 稳定版（自 `releases/v1.1.0/PPT-Masterpiece-v1.1.0.zip` 解压复现） | `scheme_A.pptx` | `preview_A/contact_sheet_400px.png` |
| **Scheme B** | 当前视觉能力升级候选版 | `scheme_B.pptx` | `preview_B/contact_sheet_400px.png` |

## 输入一致性与页间差异说明
- 两份输出均由**同一份** `shared_input/brief.yaml`、`shared_input/deck_blueprint.yaml` 与原始照片直接编译，未修改任何输入文字、图片或 Schema 字段。
- 第 1 页（标准封面）与第 4 页（标准收尾）在两套版本中保持像素一致（验证旧版标准页零退化）；第 2 页（竖图 + 倍增长标题）与第 3 页用于聚焦比较局部排版自适应与阅读体验。
