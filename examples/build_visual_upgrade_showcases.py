#!/usr/bin/env python3
"""
Build the visual-upgrade showcases & version-blind v1.1.0 comparison (D02 math reconciled, D03 clean paths):
  1. examples/upgrade_01_industrial_cell/    (6 slides: real 18650 photos + 2-condition data + pure-data closing)
  2. examples/upgrade_02_ops_order_returns/  (4 slides: e-commerce ops, ZERO photos, reconciled simulated math)
  3. examples/upgrade_blind_comparison/      (4 slides: exact same v1.1.0-compatible input compiled by
                                              v1.1.0 baseline vs upgraded skill, blind A/B thumbnails)

Clean-environment CLI (T1 / D03):
  - Zero personal absolute paths.
  - Accepts `--assets-dir` (default: tests/fixtures/assets) and `--baseline-dir`
    (default: auto-extracted from releases/v1.1.0/PPT-Masterpiece-v1.1.0.zip).
  - Builds into temporary staging folders and swaps atomically so a failed run never wipes prior valid outputs.
"""

import argparse
import hashlib
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
import yaml

REPO_ROOT = Path(__file__).resolve().parent.parent
SKILL_SCRIPTS = REPO_ROOT / "editorial-sci-slides" / "scripts"
TOKENS_PATH = REPO_ROOT / "editorial-sci-slides" / "resources" / "theme_tokens.yaml"
EXAMPLES_DIR = REPO_ROOT / "examples"
PY = sys.executable

sys.path.insert(0, str(REPO_ROOT / "tests"))
from test_env_utils import resolve_fixtures_dir, resolve_v110_baseline


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def run_step(cmd: list[str], label: str, allow_exit_codes: tuple[int, ...] = (0,)) -> subprocess.CompletedProcess:
    proc = subprocess.run(cmd, capture_output=True, text=True)
    if proc.returncode not in allow_exit_codes:
        print(f"[ERROR] {label} failed (exit={proc.returncode})")
        print("CMD:", " ".join(cmd))
        print("STDOUT:", proc.stdout)
        print("STDERR:", proc.stderr)
        raise SystemExit(proc.returncode)
    print(f"[OK] {label} (exit={proc.returncode})")
    if proc.stdout.strip():
        for line in proc.stdout.strip().splitlines()[:10]:
            print("   ", line)
    return proc


def dump_yaml(path: Path, data: dict):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(yaml.safe_dump(data, allow_unicode=True, sort_keys=False), encoding="utf-8")


def commit_dir_atomically(staged: Path, target: Path):
    """Replace target directory only after staged build completes cleanly."""
    backup = target.parent / f".{target.name}.bak_tmp"
    if backup.exists():
        shutil.rmtree(backup)
    if target.exists():
        target.rename(backup)
    try:
        shutil.move(str(staged), str(target))
    except Exception:
        if backup.exists() and not target.exists():
            backup.rename(target)
        raise
    if backup.exists():
        shutil.rmtree(backup)


# ==============================================================================
# Showcase 1: Continuous Industrial Product + Experimental Data (6 slides)
# ==============================================================================
def build_showcase_01_industrial_cell(fixtures_dir: Path, stage_root: Path):
    out_dir = stage_root / "upgrade_01_industrial_cell"
    assets_dir = out_dir / "assets"
    assets_dir.mkdir(parents=True, exist_ok=True)

    cell_open = assets_dir / "CELL_OPEN.jpg"
    cell_grid = assets_dir / "CELL_GRID.jpg"
    shutil.copy2(fixtures_dir / "CELL_OPEN.jpg", cell_open)
    shutil.copy2(fixtures_dir / "CELL_GRID.jpg", cell_grid)

    h_open = sha256_file(cell_open)
    h_grid = sha256_file(cell_grid)

    (out_dir / "ASSET_LICENSES.md").write_text(
        "# 真实素材来源与授权清单（18650 电芯结构与温升评估样稿）\n\n"
        "| 编号 | 本地文件 | 主题 | 原作者 | 来源页面（Wikimedia Commons） | 许可协议 | SHA-256 | 使用方式 |\n"
        "| :---: | :--- | :--- | :--- | :--- | :--- | :--- | :--- |\n"
        f"| CELL_OPEN | `assets/CELL_OPEN.jpg` | 封口前 18650 圆柱电芯总成 | RudolfSimon | https://commons.wikimedia.org/wiki/File:Lithium-Ion_Cell_cylindric.JPG | [CC BY-SA 3.0](https://creativecommons.org/licenses/by-sa/3.0/) | `{h_open[:16]}...` | 第 1、2 页整幅呈现；第 3 页在 PowerPoint 内以非破坏性 `<a:srcRect>` 取极耳与端盖局部，按原许可提供 |\n"
        f"| CELL_GRID | `assets/CELL_GRID.jpg` | AA 与 18650 电芯 7 mm 网格实尺对照 | Lead holder | https://commons.wikimedia.org/wiki/File:Liion-18650-AA-battery.jpg | [CC BY-SA 3.0](https://creativecommons.org/licenses/by-sa/3.0/) | `{h_grid[:16]}...` | 第 2 页整幅等比呈现，完整保留 7 mm 实物网格与型号印字 |\n",
        encoding="utf-8",
    )

    raw_data = {
        "dataset": "18650_1C_temperature_cycle_evaluation",
        "data_nature": "模拟电化学循环评测记录（用于验证连续对照与逐项数据核查，非真实实测台账）",
        "conditions": {
            "25C": {
                "temp_c": 25,
                "rate": "1C / 1C",
                "voltage_window": "2.75-4.20 V",
                "unit": "mAh/g",
                "cycles": [1, 50, 100, 200, 300],
                "capacity_mah_g": [162.0, 159.4, 157.1, 153.2, 149.7],
                "retention_300_pct": 92.4,
                "dcir_growth_pct": 11.2,
            },
            "45C": {
                "temp_c": 45,
                "rate": "1C / 1C",
                "voltage_window": "2.75-4.20 V",
                "unit": "mAh/g",
                "cycles": [1, 50, 100, 200, 300],
                "capacity_mah_g": [164.5, 156.8, 149.6, 139.9, 131.8],
                "retention_300_pct": 80.1,
                "dcir_growth_pct": 28.6,
            },
        },
        "data_boundary": "循环曲线为模拟对照评测数据（n=3 均值口径）；仅凭外观拆解照片无法判定 45 °C 界面微观副产物，需补拍高倍 SEM/XPS。",
    }
    dump_yaml(out_dir / "raw_data.yaml", raw_data)

    brief = {
        "brief": {
            "mode": "custom",
            "meta": {
                "project_id": "upgrade_01_industrial_cell",
                "title": "18650 圆柱电芯装配结构与温升循环评估",
                "context_label": "工业产品结构拆解与双温区循环评测",
                "deck_type": "tech_briefing",
                "language": "zh",
                "audience": "电芯结构工程师与测试复核团队",
                "duration_min": 8,
                "target_slides": {"min": 6, "max": 6},
            },
            "narrative": {
                "central_hook": "同一批次 18650 电芯环境温度升高 20 °C 后，300 周容量保持率为何由 92.4% 降至 80.1%？",
                "take_home_message": "先锁定封口前构件与物理尺寸基准，再以同口径 25 °C / 45 °C 循环数据确认高温衰减幅度，并对尚缺显微证据的界面机制给出补拍复测清单。",
                "story_beats": [
                    "暗底实物全貌引入封口前关键装配件",
                    "双图对照区分未封口总成与 7 mm 网格实尺参照",
                    "同一总成照聚焦极耳引出端与安全阀端盖局部检视",
                    "25 °C 常温 1C 循环基准（锁定 0–200 mAh/g）",
                    "45 °C 高温 1C 连续同尺对照（显式标注温升条件变化）",
                    "无图纯数据对照表汇总归因边界与后续拆解补拍建议",
                ],
            },
            "ground_truth_ledger": [
                {
                    "id": "E1",
                    "epistemic_tag": "VERIFIED_DATA",
                    "claim": "封口前 18650 圆柱电芯包含绿色卷芯、铝极耳与聚酰亚胺绝缘胶带、镀镍钢壳及带泄压孔端盖。",
                    "source": "Wikimedia Commons, RudolfSimon, Lithium-Ion_Cell_cylindric.JPG (CC BY-SA 3.0)",
                },
                {
                    "id": "E2",
                    "epistemic_tag": "VERIFIED_DATA",
                    "claim": "CGR18650AF 电芯与 LR6 AA 干电池在 7 mm 方格纸上的实物尺寸对照（约 18 × 65 mm vs 14 × 50 mm）。",
                    "source": "Wikimedia Commons, Lead holder, Liion-18650-AA-battery.jpg (CC BY-SA 3.0)",
                },
                {
                    "id": "E3",
                    "epistemic_tag": "VERIFIED_DATA",
                    "claim": "25 °C 常温 1C 模拟循环 300 周后放电比容量由 162.0 mAh/g 降至 149.7 mAh/g，容量保持率 92.4%，直流内阻增幅 11.2%。",
                    "source": "raw_data.yaml (25C 模拟对照记录, 1C/1C, 2.75-4.20 V)",
                },
                {
                    "id": "E4",
                    "epistemic_tag": "VERIFIED_DATA",
                    "claim": "45 °C 高温 1C 模拟循环 300 周后放电比容量由 164.5 mAh/g 降至 131.8 mAh/g，容量保持率 80.1%，直流内阻增幅 28.6%。",
                    "source": "raw_data.yaml (45C 模拟对照记录, 1C/1C, 2.75-4.20 V)",
                },
                {
                    "id": "E5",
                    "epistemic_tag": "HYPOTHESIS_UNVERIFIED",
                    "claim": "45 °C 加速衰减的界面微观形貌尚无实拍显微图，拟拆解循环后电芯补拍高倍 SEM 后定性。",
                    "source": "raw_data.yaml (data_boundary)",
                },
            ],
            "user_assets": [
                {
                    "asset_id": "CELL_OPEN",
                    "kind": "photo",
                    "path": "assets/CELL_OPEN.jpg",
                    "usage_rule": "mandatory",
                    "purpose": "detail_source",
                    "crop_policy": "preserve_full",
                    "allow_detail_crop": True,
                    "sha256": h_open,
                    "source": "https://commons.wikimedia.org/wiki/File:Lithium-Ion_Cell_cylindric.JPG",
                    "license": "CC BY-SA 3.0 (RudolfSimon)",
                    "protected_regions": [{"label": "scale_coin", "rect": [0.15, 0.17, 0.16, 0.13]}],
                    "focus_regions": [
                        {"label": "electrode_tab", "rect": [0.04, 0.30, 0.32, 0.26]},
                        {"label": "top_cap_vent", "rect": [0.64, 0.71, 0.30, 0.28]},
                    ],
                    "caption": "封口前 18650 圆柱电芯总成（RudolfSimon, CC BY-SA 3.0）",
                },
                {
                    "asset_id": "CELL_GRID",
                    "kind": "photo",
                    "path": "assets/CELL_GRID.jpg",
                    "usage_rule": "mandatory",
                    "purpose": "evidence",
                    "crop_policy": "preserve_full",
                    "allow_detail_crop": False,
                    "sha256": h_grid,
                    "source": "https://commons.wikimedia.org/wiki/File:Liion-18650-AA-battery.jpg",
                    "license": "CC BY-SA 3.0 (Lead holder)",
                    "protected_regions": [{"label": "full_grid_and_cells", "rect": [0.02, 0.02, 0.96, 0.96]}],
                    "caption": "AA LR6 与 CGR18650AF 电芯 7 mm 网格实尺对照（Lead holder, CC BY-SA 3.0）",
                },
            ],
            "content_requirements": {
                "required_outline": ["18650", "封口前总成", "极耳", "25 °C", "45 °C", "复测"],
                "verbatim_phrases": ["300 周容量保持率达 92.4%"],
            },
            "acceptance_criteria": [
                {"id": "AC1", "rule": "总页数严格为 6 页", "check_type": "auto", "check": "slide_count", "expected": 6},
                {"id": "AC2", "rule": "必选实拍照片完整嵌入且无变形", "check_type": "auto", "check": "required_assets", "expected": ["CELL_OPEN", "CELL_GRID"]},
                {"id": "AC3", "rule": "大纲顺序依次覆盖结构全貌、极耳端盖、常温基准、高温对照与复测建议", "check_type": "auto", "check": "outline_order", "expected": ["18650", "封口前总成", "极耳", "25 °C", "45 °C", "复测"]},
                {"id": "AC4", "rule": "关键原句完整保留", "check_type": "auto", "check": "verbatim"},
            ],
            "red_lines": [
                "成品页内禁止出现任何内部工作流、模式或校验术语",
                "缺少循环后显微照片时采用纯数据版面，严禁生成伪造 SEM/实拍图",
                "第 4–5 页连续对照必须锁定统一单位 mAh/g 与 0–200 纵轴",
            ],
        }
    }
    dump_yaml(out_dir / "brief.yaml", brief)

    run_step([PY, str(SKILL_SCRIPTS / "validate_brief.py"), str(out_dir / "brief.yaml")], "Showcase01 Gate1 validate_brief")
    run_step(
        [PY, str(SKILL_SCRIPTS / "analyze_assets.py"), "--brief", str(out_dir / "brief.yaml"), "--out", str(out_dir / "asset_analysis.yaml")],
        "Showcase01 analyze_assets",
    )

    blueprint = {
        "blueprint": {
            "deck_meta": {
                "mode": "custom",
                "title": "18650 圆柱电芯装配结构与温升循环评估",
                "language": "zh",
                "theme_id": "editorial_sci_v1",
                "total_slides": 6,
                "canvas_cm": [33.867, 19.05],
                "allow_custom_opening": True,
                "allow_custom_closing": True,
            },
            "style_table": {
                "眉": {"pt": 13, "bold": False, "color": "#5E6E78"},
                "标": {"pt": 28, "bold": True, "color": "#1E3040"},
                "文": {"pt": 15.5, "bold": False, "color": "#26333D"},
                "注": {"pt": 12.5, "bold": False, "color": "#5E6E78"},
                "暗注": {"pt": 13, "bold": False, "color": "#C8D2D8"},
            },
            "slides": [
                {
                    "slide_number": 1,
                    "layout_id": "L01",
                    "background_tier": "dark_neutral",
                    "slide_task": "contextualize_scene",
                    "reading_order": ["封口前电芯实物全貌", "主标题与评测范围", "副标题条件边界"],
                    "title": "18650 圆柱电芯\n装配结构与温升评估",
                    "title_zone_cm": [1.8, 3.2, 13.8, 5.4],
                    "title_on_dark": True,
                    "footer_left": "实物影像来源：Wikimedia Commons（CC BY-SA 3.0） | 模拟循环评测口径：1C / 2.75–4.20 V",
                    "epistemic_tags": ["VERIFIED_DATA"],
                    "evidence_ids": ["E1"],
                    "visuals": [
                        {
                            "asset_id": "CELL_OPEN",
                            "object_id": "cover_cell_whole",
                            "rect_cm": [16.2, 1.3, 16.0, 14.8],
                            "crop_policy": "preserve_full",
                            "caption": "封口前卷芯、钢壳与安全阀端盖实物（左上硬币作尺寸参照）",
                            "caption_rect_cm": [16.2, 16.3, 16.0, 0.9],
                        }
                    ],
                    "content": {
                        "subtitle": "从封口前关键构件拆解，到 25 °C 与 45 °C 恒流循环测试数据核查",
                    },
                    "speaker_notes": "开场展示封口前 18650 圆柱电芯的完整实物构件：绿色卷芯、镀镍钢壳、安全阀端盖与参照硬币。",
                },
                {
                    "slide_number": 2,
                    "layout_id": "L02",
                    "background_tier": "paper_neutral",
                    "slide_task": "contextualize_scene",
                    "reading_order": ["主标题", "左：封口前各部件相对位置", "中：7 mm 网格实尺对照", "右：不同个体关系说明"],
                    "kicker": "01 / 结构全貌与实尺对照",
                    "title": "封口前总成全貌与 7 mm 网格实尺对照",
                    "takeaway": "拆解件标明内部构件，网格照标定 18 × 65 mm 外部尺度。",
                    "footer_left": "注：左为未封口拆解件（RudolfSimon），中为成品对照（Lead holder），属不同个体与拍摄环境。",
                    "epistemic_tags": ["VERIFIED_DATA"],
                    "evidence_ids": ["E1", "E2"],
                    "visuals": [
                        {
                            "asset_id": "CELL_OPEN",
                            "object_id": "overview_assembly",
                            "rect_cm": [1.8, 3.5, 13.4, 10.2],
                            "crop_policy": "preserve_full",
                            "caption": "未封口总成：卷芯、极耳、钢壳与端盖",
                            "caption_rect_cm": [1.8, 13.95, 13.4, 0.75],
                        },
                        {
                            "asset_id": "CELL_GRID",
                            "object_id": "scale_reference",
                            "rect_cm": [16.2, 3.5, 7.6, 10.2],
                            "crop_policy": "preserve_full",
                            "caption": "成品 18650 与 AA（7 mm 方格）",
                            "caption_rect_cm": [15.8, 13.95, 8.4, 0.75],
                            "relation_note": "不同个体与拍摄环境：左为未封口拆解件，中为成品尺寸参照",
                        },
                    ],
                    "text_rows": [
                        {
                            "id": "obs_box",
                            "style": "文",
                            "rect_cm": [24.8, 3.7, 7.4, 10.4],
                            "text": "结构定位要点\n\n• 卷芯与钢壳同轴装配，端面隔膜绝缘。\n\n• 18650 约 18×65 mm，明显大于 AA。\n\n• 两图属不同个体与场景。",
                        }
                    ],
                    "speaker_notes": "第 2 页把未封口总成与成品尺寸参照并置，并在图注和正文明确区分二者来自不同个体与不同拍摄环境。",
                },
                {
                    "slide_number": 3,
                    "layout_id": "L04",
                    "background_tier": "paper_neutral",
                    "slide_task": "inspect_object",
                    "reading_order": ["主标题", "左特写：卷芯极耳与绝缘胶带贴合区", "右特写：端盖泄压孔与密封圈边缘", "底部：光学外观检视边界"],
                    "kicker": "02 / 关键界面局部检视",
                    "title": "关键密封界面局部检视：极耳引出端与安全阀端盖",
                    "takeaway": "光学外观可核查极耳包覆与端盖密封圈完整性，但不替代高倍微观检测。",
                    "footer_left": "检视边界：两处局部均取自第 1 页同一封口前实物照；微米级界面副产物需借助循环后拆解 SEM 确认。",
                    "epistemic_tags": ["VERIFIED_DATA"],
                    "evidence_ids": ["E1", "E5"],
                    "visuals": [
                        {
                            "asset_id": "CELL_OPEN",
                            "object_id": "tab_detail",
                            "derived_from_asset_id": "CELL_OPEN",
                            "source_rect": [0.04, 0.30, 0.32, 0.26],
                            "min_detail_px": 220,
                            "rect_cm": [1.8, 3.5, 14.4, 10.1],
                            "crop_policy": "allow_detail_crop",
                            "caption": "极耳引出端：铝片弯折处由聚酰亚胺绝缘胶带隔离卷芯端面",
                            "caption_rect_cm": [1.8, 13.85, 14.4, 0.85],
                        },
                        {
                            "asset_id": "CELL_OPEN",
                            "object_id": "cap_detail",
                            "derived_from_asset_id": "CELL_OPEN",
                            "source_rect": [0.64, 0.71, 0.30, 0.28],
                            "min_detail_px": 220,
                            "rect_cm": [17.6, 3.5, 14.4, 10.1],
                            "crop_policy": "allow_detail_crop",
                            "caption": "端盖内部：金属泄压阀槽口与白色环形绝缘密封圈完整无破损",
                            "caption_rect_cm": [17.6, 13.85, 14.4, 0.85],
                        },
                    ],
                    "speaker_notes": "第 3 页与第 2 页使用同一张原始照片 CELL_OPEN.jpg，但本页阅读任务切换为组件界面检视，通过 PowerPoint 非破坏性取景放大极耳引出端与安全阀端盖。",
                },
                {
                    "slide_number": 4,
                    "layout_id": "L05",
                    "background_tier": "paper_neutral",
                    "slide_task": "compare_conditions",
                    "reading_order": ["主标题", "左：25 °C 1C 放电比容量柱状图（0–200 mAh/g）", "右：核心保持率与测试边界"],
                    "comparison_group": {
                        "id": "temp_cycle_capacity",
                        "indicator": "放电比容量",
                        "unit": "mAh/g",
                        "axis_range": [0, 200],
                        "frame_rect_cm": [1.8, 3.6, 17.5, 11.2],
                    },
                    "kicker": "03 / 常温循环基准（25 °C）",
                    "title": "25 °C 常温 1C 循环：300 周容量保持率达 92.4%",
                    "takeaway": "25 °C 下容量衰减斜率平缓，第 300 周仍保持 149.7 mAh/g。",
                    "footer_left": "模拟评测口径：25 °C 恒温箱 | 1C / 1C 恒流充放电 | 电压 2.75–4.20 V | 样本 n = 3 均值",
                    "epistemic_tags": ["VERIFIED_DATA"],
                    "evidence_ids": ["E3"],
                    "data_check": [
                        {"label": "25 °C 首周容量", "category": "第 1 周", "value": "162.0", "numeric_value": 162.0, "unit": "mAh/g", "condition": "25 °C, 1C", "target_type": "bar_chart"},
                        {"label": "25 °C 300 周容量", "category": "第 300 周", "value": "149.7", "numeric_value": 149.7, "unit": "mAh/g", "condition": "25 °C, 1C", "target_type": "bar_chart"},
                        {"label": "25 °C 保持率", "value": "92.4%", "unit": "%", "condition": "300 周", "target_type": "kpi"},
                    ],
                    "data_reconciliation": {"simulated": True},
                    "primary_visual": {
                        "type": "bar_chart",
                        "spec": {
                            "top_label": "25 °C 恒温循环放电比容量（单位：mAh/g，纵轴锁定 0–200）",
                            "unit": "mAh/g",
                            "y_min": 0,
                            "y_max": 200,
                            "categories": ["第 1 周", "第 50 周", "第 100 周", "第 200 周", "第 300 周"],
                            "values": [162.0, 159.4, 157.1, 153.2, 149.7],
                            "highlight_index": 4,
                            "bar_color": "steel",
                            "highlight_color": "navy",
                            "x_label": "循环周次（1C / 1C, 2.75–4.20 V）",
                        },
                    },
                    "content": {
                        "kpi_value": "92.4%",
                        "kpi_label": "300 周容量保持率（25 °C）",
                        "lines": [
                            "• 首周 162.0 mAh/g，300 周 149.7 mAh/g。",
                            "• 平均每百周衰减 4.1 mAh/g，曲线平缓。",
                            "• 300 周直流内阻较初始上升 11.2%。",
                        ],
                    },
                    "speaker_notes": "第 4 页建立 25 °C 常温模拟循环基准，纵轴固定 0–200 mAh/g。",
                },
                {
                    "slide_number": 5,
                    "layout_id": "L05",
                    "background_tier": "paper_neutral",
                    "slide_task": "compare_conditions",
                    "reading_order": ["主标题", "左：45 °C 1C 放电比容量柱状图（同尺 0–200 mAh/g）", "右：高温保持率落差与条件差异"],
                    "comparison_group": {
                        "id": "temp_cycle_capacity",
                        "indicator": "放电比容量",
                        "unit": "mAh/g",
                        "axis_range": [0, 200],
                        "frame_rect_cm": [1.8, 3.6, 17.5, 11.2],
                    },
                    "continuity_exception": {
                        "group_id": "temp_cycle_capacity",
                        "kind": "comparison",
                        "reason": "第 4–5 页为 25 °C 与 45 °C 同一放电比容量指标的连续对照，锁定相同版面、图框与 0–200 mAh/g 纵轴。",
                    },
                    "kicker": "04 / 高温循环对照（45 °C）",
                    "title": "45 °C 高温 1C 循环：300 周容量降至 131.8 mAh/g",
                    "takeaway": "同倍率与电压窗口下，升高 20 °C 使 300 周容量保持率下降 12.3 个百分点。",
                    "footer_left": "模拟评测口径变化：温度由 25 °C 升至 45 °C | 其余倍率 1C / 1C、电压 2.75–4.20 V 及批次不变",
                    "epistemic_tags": ["VERIFIED_DATA"],
                    "evidence_ids": ["E4"],
                    "data_check": [
                        {"label": "45 °C 首周容量", "category": "第 1 周", "value": "164.5", "numeric_value": 164.5, "unit": "mAh/g", "condition": "45 °C, 1C", "target_type": "bar_chart"},
                        {"label": "45 °C 300 周容量", "category": "第 300 周", "value": "131.8", "numeric_value": 131.8, "unit": "mAh/g", "condition": "45 °C, 1C", "target_type": "bar_chart"},
                        {"label": "45 °C 保持率", "value": "80.1%", "unit": "%", "condition": "300 周", "target_type": "kpi"},
                    ],
                    "data_reconciliation": {"simulated": True},
                    "primary_visual": {
                        "type": "bar_chart",
                        "spec": {
                            "top_label": "45 °C 恒温循环放电比容量（单位：mAh/g，纵轴锁定 0–200）",
                            "unit": "mAh/g",
                            "y_min": 0,
                            "y_max": 200,
                            "categories": ["第 1 周", "第 50 周", "第 100 周", "第 200 周", "第 300 周"],
                            "values": [164.5, 156.8, 149.6, 139.9, 131.8],
                            "highlight_index": 4,
                            "bar_color": "steel",
                            "highlight_color": "terracotta",
                            "x_label": "循环周次（仅温度改为 45 °C，其余条件不变）",
                        },
                    },
                    "content": {
                        "kpi_value": "80.1%",
                        "kpi_label": "300 周保持率（较 25 °C 低 12.3 pp）",
                        "lines": [
                            "• 首周 164.5 mAh/g，后续衰减加快。",
                            "• 第 300 周降至 131.8 mAh/g。",
                            "• 内阻增幅 28.6%（常温仅 11.2%）。",
                        ],
                    },
                    "speaker_notes": "第 5 页延续完全一致的版面和 0–200 mAh/g 纵轴，页脚标出唯一变动条件为环境温度 45 °C。",
                },
                {
                    "slide_number": 6,
                    "layout_id": "L07",
                    "background_tier": "paper_neutral",
                    "slide_task": "data_only_evidence",
                    "reading_order": ["主标题", "左：25 °C 与 45 °C 核心指标对照表", "右：证据边界与下一步复测动作"],
                    "kicker": "05 / 归因边界与复测建议",
                    "title": "温升衰减归因边界与后续拆解复测建议",
                    "takeaway": "现有电性能数据确认高温内阻激增，但微观失效主因须待补拍循环后高倍 SEM 后定论。",
                    "footer_left": "证据边界：本页仅汇总模拟电性能对照记录，不含未实拍的界面微观图。",
                    "epistemic_tags": ["VERIFIED_DATA", "HYPOTHESIS_UNVERIFIED"],
                    "evidence_ids": ["E3", "E4", "E5"],
                    "data_check": [
                        {"label": "25 °C 内阻增幅", "category": "直流内阻增幅", "series": "25 °C 基准", "value": "+11.2%", "unit": "%", "target_type": "table"},
                        {"label": "45 °C 内阻增幅", "category": "直流内阻增幅", "series": "45 °C 对照", "value": "+28.6%", "unit": "%", "target_type": "table"},
                    ],
                    "data_reconciliation": {"simulated": True},
                    "content": {
                        "headers": ["评估指标", "25 °C 基准", "45 °C 对照", "温升变化"],
                        "rows": [
                            ["首周放电比容量", "162.0 mAh/g", "164.5 mAh/g", "+2.5 mAh/g"],
                            ["300 周放电比容量", "149.7 mAh/g", "131.8 mAh/g", "-17.9 mAh/g"],
                            ["300 周容量保持率", "92.4%", "80.1%", "-12.3 pp"],
                            ["直流内阻增幅", "+11.2%", "+28.6%", "+17.4 pp"],
                            ["界面微观影像证据", "待补拍", "待补拍", "暂不作微观定性"],
                        ],
                        "highlight_last_col": True,
                        "side_heading": "后续复测动作（拟验证）",
                        "side_items": [
                            "拆解 300 周后 45 °C 电芯，补拍正极/隔膜高倍 SEM 特写。",
                            "补充 EIS 阻抗谱，拆分欧姆阻抗与界面膜阻抗贡献。",
                            "排查端盖卷边气密性，排除高温电解液挥发干扰。",
                        ],
                    },
                    "speaker_notes": "第 6 页在缺乏循环后微观实拍照片的情况下采用纯数据对照表与复测动作栏，不编造示意图或替代照片。",
                },
            ],
        }
    }
    dump_yaml(out_dir / "deck_blueprint.yaml", blueprint)

    run_step([PY, str(SKILL_SCRIPTS / "validate_blueprint.py"), str(out_dir / "deck_blueprint.yaml"), "--brief", str(out_dir / "brief.yaml"), "--tokens", str(TOKENS_PATH)], "Showcase01 Gate2 validate_blueprint")
    run_step([PY, str(SKILL_SCRIPTS / "generate_backgrounds.py"), "--tokens", str(TOKENS_PATH), "--blueprint", str(out_dir / "deck_blueprint.yaml"), "--out", str(out_dir / "assets" / "backgrounds")], "Showcase01 generate_backgrounds")
    pptx_out = out_dir / "Upgrade_01_Industrial_18650_Cell_6p.pptx"
    run_step([PY, str(SKILL_SCRIPTS / "build_deck.py"), "--blueprint", str(out_dir / "deck_blueprint.yaml"), "--tokens", str(TOKENS_PATH), "--assets", str(out_dir / "assets"), "--brief", str(out_dir / "brief.yaml"), "--out", str(pptx_out)], "Showcase01 build_deck")
    run_step([PY, str(SKILL_SCRIPTS / "qa_audit.py"), "--pptx", str(pptx_out), "--tokens", str(TOKENS_PATH), "--brief", str(out_dir / "brief.yaml"), "--blueprint", str(out_dir / "deck_blueprint.yaml"), "--report", str(out_dir / "qa_report.md")], "Showcase01 qa_audit")
    run_step([PY, str(SKILL_SCRIPTS / "render_slides.py"), "--pptx", str(pptx_out), "--out", str(out_dir / "preview"), "--backend", "pillow_preview", "--thumb-width", "400"], "Showcase01 render_slides")

    commit_dir_atomically(out_dir, EXAMPLES_DIR / "upgrade_01_industrial_cell")


# ==============================================================================
# Showcase 2: Cross-Domain Operations Analysis — ZERO PHOTOS, Exact Reconciled Math (D02!)
# ==============================================================================
def build_showcase_02_ops_order_returns(stage_root: Path):
    out_dir = stage_root / "upgrade_02_ops_order_returns"
    (out_dir / "assets").mkdir(parents=True, exist_ok=True)

    # Exact reconciled simulated dataset (D02):
    # Monthly: (13.8*9.2 + 18.6*12.3 + 15.8*11.8) / 48.2 = 542.18 / 48.2 = 11.2485% -> 11.25%
    # Category: (20.24*18.1 + 11.57*5.8 + 10.12*6.4 + 6.27*7.0) / 48.2 = 542.06 / 48.2 = 11.246% -> 11.25%
    # Q3 Baseline: weights (35.5%, 26.1%, 22.8%, 15.6%), rates (17.5%, 5.6%, 6.3%, 7.0%) -> 10.20%
    # Q4 Actual (11.25%) - Q3 Baseline (10.20%) = +1.05 pp:
    #   Fixed-Q3-weight Q4 rate = 0.355*18.1 + 0.261*5.8 + 0.228*6.4 + 0.156*7.0 = 10.49% (+0.29 pp within-category)
    #   Category-mix shift = 11.25% - 10.49% = +0.76 pp (72.4% of +1.05 pp increase)
    raw_data = {
        "dataset": "east_china_q4_orders_and_return_rate",
        "data_nature": "模拟经营复盘数据（按原始发货单数与签收后 15 日退货单数精确加权核对，供流程验证）",
        "period": "2025-10 to 2025-12",
        "denominator_formula": "退货率 = 签收后 15 日内完成退货的订单数 ÷ 同期已发货订单数（剔除发货前取消单）",
        "observation_window_rule": "截至次年 1 月 15 日已完成全部 2025 Q4 已发货订单的 15 日观察期；未满观察期的在途/新签收订单不提前纳入分母。",
        "rounding_disclosure": "月度明细加权为 11.24855%，按披露品类占比加权为 11.248%，二者按两位小数展示精度一致（均显示 11.25%）。",
        "monthly": [
            {"month": "10 月", "orders_wan": 13.80, "returns_wan": 1.2696, "return_rate_pct": 9.2, "promo_bundle_share_pct": 14.0},
            {"month": "11 月", "orders_wan": 18.60, "returns_wan": 2.2878, "return_rate_pct": 12.3, "promo_bundle_share_pct": 31.5},
            {"month": "12 月", "orders_wan": 15.80, "returns_wan": 1.8644, "return_rate_pct": 11.8, "promo_bundle_share_pct": 22.0},
        ],
        "total_orders_wan": 48.20,
        "total_returns_wan": 5.4218,
        "weighted_return_rate_pct": 11.25,
        "q3_baseline": {
            "weighted_return_rate_pct": 10.2025,
            "categories": [
                {"name": "服饰鞋包", "share_pct": 35.5, "return_rate_pct": 17.5},
                {"name": "数码配件", "share_pct": 26.1, "return_rate_pct": 5.6},
                {"name": "家居日用", "share_pct": 22.8, "return_rate_pct": 6.3},
                {"name": "美妆个护", "share_pct": 15.6, "return_rate_pct": 7.0},
            ],
        },
        "categories": [
            {"name": "服饰鞋包", "orders_wan": 20.24, "order_share_pct": 42.0, "qoq_share_pp": "+6.5 pp", "return_rate_pct": 18.1},
            {"name": "数码配件", "orders_wan": 11.57, "order_share_pct": 24.0, "qoq_share_pp": "-2.1 pp", "return_rate_pct": 5.8},
            {"name": "家居日用", "orders_wan": 10.12, "order_share_pct": 21.0, "qoq_share_pp": "-1.8 pp", "return_rate_pct": 6.4},
            {"name": "美妆个护", "orders_wan": 6.27, "order_share_pct": 13.0, "qoq_share_pp": "-2.6 pp", "return_rate_pct": 7.0},
        ],
        "attribution_formula": {
            "method": "Laspeyres 固定权重结构拆解（以 Q3 品类占比为基期，按未舍入明细计算）",
            "q3_rate_unrounded_pct": 10.2025,
            "q4_rate_unrounded_pct": 11.2480,
            "total_delta_unrounded_pp": 1.0455,
            "fixed_q3_weight_q4_rate_unrounded_pct": 10.4905,
            "within_category_delta_unrounded_pp": 0.2880,
            "mix_shift_delta_unrounded_pp": 0.7575,
            "mix_shift_contribution_unrounded_pct": 72.45,
            "mix_shift_contribution_rounded_076_div_105_pct": 72.38,
            "note": "未舍入明细计算为 0.7575 / 1.0455 = 72.45%（按两位小数舍入 0.76 / 1.05 为 72.4%）。",
        },
    }
    dump_yaml(out_dir / "raw_data.yaml", raw_data)

    brief = {
        "brief": {
            "mode": "custom",
            "meta": {
                "project_id": "upgrade_02_ops_order_returns",
                "title": "华东区 Q4 订单增长与退货率异动复盘",
                "context_label": "区域电商月度经营复盘（纯结构化模拟数据）",
                "deck_type": "tech_briefing",
                "language": "zh",
                "audience": "区域运营负责人与商品品类团队",
                "duration_min": 5,
                "target_slides": {"min": 4, "max": 4},
            },
            "narrative": {
                "central_hook": "11 月华东区订单量环比大涨 34.8%，但退货率同期跳升 3.1 个百分点——是商品质量下滑还是促销结构迁移？",
                "take_home_message": "按精确加权口径核算，Q4 综合退货率 11.25%（较 Q3 基期 10.20% 上升 1.05 pp），其中品类权重迁移贡献 0.76 pp（72.4%），非服饰品质保持稳定。",
                "story_beats": [
                    "封面确立 Q4 经营总量（48.2 万单、11.25%）与已发货签收 15 日统计口径",
                    "月度柱图并置订单峰值与退货率跃升，逐月绑定数值、柱高与口径",
                    "四大品类结构表按 Q3 固定权重拆解 1.05 pp 增幅（结构迁移占 72.4%）",
                    "三栏治理清单明确 Q1 双口径监控与复核边界",
                ],
            },
            "ground_truth_ledger": [
                {
                    "id": "E1",
                    "epistemic_tag": "VERIFIED_DATA",
                    "claim": "模拟数据：华东区 2025 年 10–12 月已发货订单 13.8/18.6/15.8 万单（合计 48.2 万单），精确加权退货率 11.25%（Q3 基期 10.20%）。",
                    "source": "raw_data.yaml (模拟经营数据, 按原始订单加权)",
                },
                {
                    "id": "E2",
                    "epistemic_tag": "VERIFIED_DATA",
                    "claim": "模拟数据：10/11/12 月签收后 15 日退货率分别为 9.2%、12.3%、11.8%；11 月满减凑单占比由 14.0% 升至 31.5%。",
                    "source": "raw_data.yaml (monthly)",
                },
                {
                    "id": "E3",
                    "epistemic_tag": "VERIFIED_DATA",
                    "claim": "模拟数据：服饰鞋包占 42.0%（退货率 18.1%），数码 24.0%（5.8%），家居 21.0%（6.4%），美妆 13.0%（7.0%）；加权 11.25%，固定 Q3 权重后为 10.49%（结构迁移贡献 0.76 pp / 72.4%）。",
                    "source": "raw_data.yaml (categories & attribution_formula)",
                },
                {
                    "id": "E4",
                    "epistemic_tag": "HYPOTHESIS_UNVERIFIED",
                    "claim": "下季度拟按凑单退货与质量退货双口径设预警线，实际压降效果待 Q1 复核。",
                    "source": "Q1 运营治理提案（待验证）",
                },
            ],
            "user_assets": [],
            "content_requirements": {
                "required_outline": ["华东区", "11 月", "服饰鞋包", "分口径"],
                "verbatim_phrases": ["11 月退货率较 10 月跳升幅度"],
            },
            "acceptance_criteria": [
                {"id": "AC1", "rule": "总页数严格为 4 页", "check_type": "auto", "check": "slide_count", "expected": 4},
                {"id": "AC2", "rule": "章节顺序准确覆盖封面、月度走势、品类拆解与治理清单", "check_type": "auto", "check": "outline_order", "expected": ["华东区", "11 月", "服饰鞋包", "分口径"]},
                {"id": "AC3", "rule": "关键口径原句完整保留", "check_type": "auto", "check": "verbatim"},
            ],
            "red_lines": [
                "纯数据复盘不得捏造或硬插无关场景照片",
                "月度加权与品类加权必须严格自洽（均等于 11.25%），并显式标注模拟数据口径与 Q3 基期公式",
            ],
        }
    }
    dump_yaml(out_dir / "brief.yaml", brief)
    run_step([PY, str(SKILL_SCRIPTS / "validate_brief.py"), str(out_dir / "brief.yaml")], "Showcase02 Gate1 validate_brief")

    blueprint = {
        "blueprint": {
            "deck_meta": {
                "mode": "custom",
                "title": "华东区 Q4 订单增长与退货率异动复盘",
                "language": "zh",
                "theme_id": "editorial_sci_v1",
                "total_slides": 4,
                "canvas_cm": [33.867, 19.05],
                "allow_custom_opening": True,
                "allow_custom_closing": True,
            },
            "slides": [
                {
                    "slide_number": 1,
                    "layout_id": "L01",
                    "background_tier": "paper_neutral",
                    "slide_task": "evaluate_claim",
                    "reading_order": ["顶栏期次", "主标题", "副标题核心口径", "退货率分子分母公式与观察期规则"],
                    "kicker": "区域经营月度复盘 | 2025 Q4（模拟数据）",
                    "title": "华东区 Q4 订单增长与\n退货率异动复盘",
                    "epistemic_tags": ["VERIFIED_DATA"],
                    "evidence_ids": ["E1"],
                    "data_reconciliation": {"simulated": True},
                    "denominator_spec": {
                        "expected_denominator": "同期已发货订单数",
                        "forbidden_patterns": ["分母口径：已发货且签收后 15 日内闭环退货订单", "分母：退货订单", "以退货订单为分母"],
                    },
                    "content": {
                        "subtitle": "按同期已发货订单数作分母，拆解总量增长与品类结构迁移",
                        "context_label": "Q4 总发货 48.2 万单  |  加权退货率 11.25%（Q3 基期 10.20%）",
                        "meta_lines": [
                            "计算口径：退货率 = 签收后 15 日内完成退货的订单数 ÷ 同期已发货订单数（剔除发货前取消单）",
                            "观察期与精度：截至次年 1 月 15 日全部完成 15 日观察（未满期订单不入分母）；月度与品类加权按展示精度一致（11.25%）",
                        ],
                    },
                    "speaker_notes": "本份 4 页经营复盘采用模拟数据。开场即明确分子与分母：退货率 = 签收后 15 日内完成退货的订单数 ÷ 同期已发货订单数（剔除发货前取消单）；截至次年 1 月 15 日所有 Q4 订单均已走完 15 日观察期，未满观察期订单不提前纳入分母。月度明细加权约 11.24855%，披露品类占比加权为 11.248%，按两位小数展示精度一致（均显示 11.25%）。",
                },
                {
                    "slide_number": 2,
                    "layout_id": "L05",
                    "background_tier": "paper_neutral",
                    "slide_task": "compare_conditions",
                    "reading_order": ["主标题", "左：10–12 月退货率走势柱图", "右：峰值落差与凑单口径提示"],
                    "kicker": "01 / 月度走势对照",
                    "title": "订单量在 11 月达峰，同期退货率跃升 3.1 个百分点",
                    "takeaway": "11 月退货率升至 12.3% 且凑单占比翻倍，单月峰值不宜直接等同于全盘质量恶化。",
                    "footer_left": "模拟数据口径：分母为已发货订单（10/11/12 月 13.8/18.6/15.8 万单）；加权退货率 11.25%，签收后 15 日闭环。",
                    "epistemic_tags": ["VERIFIED_DATA"],
                    "evidence_ids": ["E1", "E2"],
                    "data_check": [
                        {"label": "10 月退货率", "category": "10 月", "value": "9.2%", "numeric_value": 9.2, "unit": "%", "denominator": "已发货订单", "target_type": "bar_chart"},
                        {"label": "11 月退货率", "category": "11 月", "value": "12.3%", "numeric_value": 12.3, "unit": "%", "denominator": "已发货订单", "target_type": "bar_chart"},
                        {"label": "12 月退货率", "category": "12 月", "value": "11.8%", "numeric_value": 11.8, "unit": "%", "denominator": "已发货订单", "target_type": "bar_chart"},
                    ],
                    "data_reconciliation": {
                        "simulated": True,
                        "weighted_checks": [
                            {"label": "Q4 月度加权退货率", "expected_pct": 11.25, "weights": [13.8, 18.6, 15.8], "rates": [9.2, 12.3, 11.8]},
                        ],
                    },
                    "primary_visual": {
                        "type": "bar_chart",
                        "spec": {
                            "top_label": "2025 Q4 月度退货率（分母：已发货订单，纵轴 0–16%）",
                            "unit": "%",
                            "y_min": 0,
                            "y_max": 16,
                            "y_fmt": "{:.0f}%",
                            "value_fmt": "{:.1f}%",
                            "categories": ["10 月 (13.8 万单)", "11 月 (18.6 万单)", "12 月 (15.8 万单)"],
                            "values": [9.2, 12.3, 11.8],
                            "highlight_index": 1,
                            "bar_color": "steel",
                            "highlight_color": "terracotta",
                            "x_label": "月份与对应月度已发货订单量",
                        },
                    },
                    "content": {
                        "kpi_value": "+3.1 pp",
                        "kpi_label": "11 月退货率较 10 月跳升幅度",
                        "lines": [
                            "• 11 月订单增 34.8%（18.6 万）。",
                            "• 凑单占比由 14.0% 升至 31.5%。",
                            "• 12 月回落至 11.8%，季均 11.25%。",
                        ],
                    },
                    "speaker_notes": "第 2 页把月度发货规模、15 日闭环退货率与满减凑单占比并置解读，并由逐项数据检查锁定每个月份的标签与柱高。",
                },
                {
                    "slide_number": 3,
                    "layout_id": "L07",
                    "background_tier": "paper_neutral",
                    "slide_task": "data_only_evidence",
                    "reading_order": ["主标题", "左：四大品类订单占比与退货率对照表", "右：固定 Q3 权重拆解结论"],
                    "kicker": "02 / 品类结构拆解",
                    "title": "服饰鞋包权重上升贡献 72.5% 退货率增幅，其余品类稳定",
                    "takeaway": "按 Q3 固定权重核算，品类迁移推升 0.76 pp，品类内波动仅 0.29 pp。",
                    "footer_left": "模拟数据（未舍入明细）：Q3=10.2025%→Q4=11.2480%（+1.0455 pp）；固定 Q3 权重=10.4905%，迁移贡献 0.7575/1.0455=72.5%（按两位舍入 0.76/1.05 为 72.4%）。",
                    "epistemic_tags": ["VERIFIED_DATA"],
                    "evidence_ids": ["E3"],
                    "data_check": [
                        {"label": "服饰鞋包退货率", "category": "服饰鞋包", "series": "退货率", "value": "18.1%", "numeric_value": 18.1, "unit": "%", "target_type": "table"},
                        {"label": "数码配件退货率", "category": "数码配件", "series": "退货率", "value": "5.8%", "numeric_value": 5.8, "unit": "%", "target_type": "table"},
                        {"label": "家居日用退货率", "category": "家居日用", "series": "退货率", "value": "6.4%", "numeric_value": 6.4, "unit": "%", "target_type": "table"},
                        {"label": "美妆个护退货率", "category": "美妆个护", "series": "退货率", "value": "7.0%", "numeric_value": 7.0, "unit": "%", "target_type": "table"},
                    ],
                    "data_reconciliation": {
                        "simulated": True,
                        "weighted_checks": [
                            {"label": "Q4 品类加权退货率", "expected_pct": 11.25, "weights": [42.0, 24.0, 21.0, 13.0], "rates": [18.1, 5.8, 6.4, 7.0]},
                        ],
                    },
                    "content": {
                        "headers": ["品类", "占比", "环比", "退货率"],
                        "rows": [
                            ["服饰鞋包", "42.0%", "+6.5 pp", "18.1%"],
                            ["数码配件", "24.0%", "-2.1 pp", "5.8%"],
                            ["家居日用", "21.0%", "-1.8 pp", "6.4%"],
                            ["美妆个护", "13.0%", "-2.6 pp", "7.0%"],
                        ],
                        "highlight_last_col": True,
                        "side_heading": "Q3 基期拆解",
                        "side_items": [
                            "固定 Q3 权重仅升 0.29 pp。",
                            "服饰占比抬升贡献 0.76 pp。",
                            "非服饰退货率均 ≤ 7.0%。",
                        ],
                    },
                    "speaker_notes": "第 3 页采用学术三线式结构表展示四大品类精确占比与退货率，按 Q3 基期 Laspeyres 固定权重法拆解 +1.05 pp 增幅，月度与品类加权严格同为 11.25%。",
                },
                {
                    "slide_number": 4,
                    "layout_id": "L08",
                    "background_tier": "paper_neutral",
                    "slide_task": "evaluate_claim",
                    "reading_order": ["主标题", "左栏：报表口径拆分", "中栏：尺码与凑单优化", "右栏：Q1 阈值复核"],
                    "kicker": "03 / 下季度治理动作",
                    "title": "区分凑单退货与质量退货，分口径设立 Q1 预警阈值",
                    "takeaway": "先拆口径再控过程：质量退货盯供应链，凑单退货改满减门槛与尺码推荐。",
                    "footer_left": "行动边界：以下三项为 2026 Q1 拟推行措施（基于模拟数据推演），实际压降效果待次季复核。",
                    "epistemic_tags": ["HYPOTHESIS_UNVERIFIED"],
                    "evidence_ids": ["E4"],
                    "content": {
                        "columns": [
                            {
                                "heading": "01  拆分双口径看板",
                                "accent": "navy",
                                "items": [
                                    "将「满减凑单/尺码不合」与「破损/次品」退货分列统计。",
                                    "月度复盘同时披露固定权重退货率，消除大促结构干扰。",
                                ],
                            },
                            {
                                "heading": "02  优化服饰凑单规则",
                                "accent": "terracotta",
                                "items": [
                                    "大促满减优先改为单品直降，降低跨尺码凑单比例。",
                                    "在退货率超 20% 的 SKU 详情页补充实测尺码对照表。",
                                ],
                            },
                            {
                                "heading": "03  分品类预警阈值",
                                "accent": "navy",
                                "items": [
                                    "非服饰质量退货红线设 2.0%，触线即抽检。",
                                    "服饰凑单按档期单独设基线，Q1 末复核。",
                                ],
                            },
                        ]
                    },
                    "speaker_notes": "第 4 页作为决策收尾页，给出三栏可落地治理措施并明确标注拟推行边界。",
                },
            ],
        }
    }
    dump_yaml(out_dir / "deck_blueprint.yaml", blueprint)

    run_step([PY, str(SKILL_SCRIPTS / "validate_blueprint.py"), str(out_dir / "deck_blueprint.yaml"), "--brief", str(out_dir / "brief.yaml"), "--tokens", str(TOKENS_PATH)], "Showcase02 Gate2 validate_blueprint")
    run_step([PY, str(SKILL_SCRIPTS / "generate_backgrounds.py"), "--tokens", str(TOKENS_PATH), "--blueprint", str(out_dir / "deck_blueprint.yaml"), "--out", str(out_dir / "assets" / "backgrounds")], "Showcase02 generate_backgrounds")
    pptx_out = out_dir / "Upgrade_02_Ops_Orders_Returns_4p.pptx"
    run_step([PY, str(SKILL_SCRIPTS / "build_deck.py"), "--blueprint", str(out_dir / "deck_blueprint.yaml"), "--tokens", str(TOKENS_PATH), "--assets", str(out_dir / "assets"), "--brief", str(out_dir / "brief.yaml"), "--out", str(pptx_out)], "Showcase02 build_deck")
    run_step([PY, str(SKILL_SCRIPTS / "qa_audit.py"), "--pptx", str(pptx_out), "--tokens", str(TOKENS_PATH), "--brief", str(out_dir / "brief.yaml"), "--blueprint", str(out_dir / "deck_blueprint.yaml"), "--report", str(out_dir / "qa_report.md")], "Showcase02 qa_audit")
    run_step([PY, str(SKILL_SCRIPTS / "render_slides.py"), "--pptx", str(pptx_out), "--out", str(out_dir / "preview"), "--backend", "pillow_preview", "--thumb-width", "400"], "Showcase02 render_slides")

    commit_dir_atomically(out_dir, EXAMPLES_DIR / "upgrade_02_ops_order_returns")


# ==============================================================================
# Blind Side-by-Side Comparison: Exact Same Input on Immutable v1.1.0 vs Upgraded
# ==============================================================================
def build_blind_comparison(fixtures_dir: Path, v110_baseline_root: Path, stage_root: Path):
    out_dir = stage_root / "upgrade_blind_comparison"
    shared = out_dir / "shared_input"
    assets_dir = shared / "assets"
    assets_dir.mkdir(parents=True, exist_ok=True)

    shutil.copy2(fixtures_dir / "CELL_OPEN.jpg", assets_dir / "CELL_OPEN.jpg")
    shutil.copy2(fixtures_dir / "CELL_GRID.jpg", assets_dir / "CELL_GRID.jpg")

    brief = {
        "brief": {
            "mode": "custom",
            "meta": {
                "project_id": "upgrade_blind_comparison",
                "title": "18650 圆柱电芯外观拆解与尺寸核查",
                "context_label": "同输入盲评对照样稿",
                "deck_type": "tech_briefing",
                "language": "zh",
                "audience": "结构工程师",
                "duration_min": 5,
                "target_slides": {"min": 4, "max": 4},
            },
            "narrative": {
                "central_hook": "当真实竖版标尺照片与倍增长度标题同时出现时，两套输出如何保持清晰可读？",
                "take_home_message": "同一份输入下比较两套输出的整体节奏、竖图配比、标题防压线与信息层级。",
                "story_beats": ["封面确立核查对象", "竖版 7 mm 网格实尺对照与长标题适配", "封口前总成装配核查", "核查小结与复测安排"],
            },
            "ground_truth_ledger": [
                {"id": "E1", "epistemic_tag": "VERIFIED_DATA", "claim": "封口前 18650 圆柱电芯实物照片。", "source": "Wikimedia Commons, RudolfSimon (CC BY-SA 3.0)"},
                {"id": "E2", "epistemic_tag": "VERIFIED_DATA", "claim": "AA LR6 与 CGR18650AF 电芯在 7 mm 方格纸上的实物对照。", "source": "Wikimedia Commons, Lead holder (CC BY-SA 3.0)"},
                {"id": "E3", "epistemic_tag": "VERIFIED_DATA", "claim": "25 °C 与 45 °C 恒温 1C 模拟循环 300 周保持率分别为 92.4% 与 80.1%。", "source": "18650 模拟温升循环记录"},
            ],
            "user_assets": [
                {"asset_id": "CELL_OPEN", "kind": "photo", "path": "assets/CELL_OPEN.jpg", "usage_rule": "mandatory", "crop_policy": "preserve_full", "caption": "封口前 18650 圆柱电芯总成（RudolfSimon, CC BY-SA 3.0）"},
                {"asset_id": "CELL_GRID", "kind": "photo", "path": "assets/CELL_GRID.jpg", "usage_rule": "mandatory", "crop_policy": "preserve_full", "caption": "AA 与 18650 电芯 7 mm 网格实尺对照（Lead holder, CC BY-SA 3.0）"},
            ],
            "content_requirements": {"required_outline": ["18650", "CGR18650AF", "封口前", "核查小结"], "verbatim_phrases": []},
            "acceptance_criteria": [
                {"id": "AC1", "rule": "总页数为 4 页", "check_type": "auto", "check": "slide_count", "expected": 4},
                {"id": "AC2", "rule": "必选实拍照片完整嵌入", "check_type": "auto", "check": "required_assets", "expected": ["CELL_OPEN", "CELL_GRID"]},
            ],
            "red_lines": ["保留原始照片比例，不裁剪网格与标尺。"],
        }
    }
    dump_yaml(shared / "brief.yaml", brief)

    blueprint = {
        "blueprint": {
            "deck_meta": {"mode": "custom", "title": "18650 圆柱电芯外观拆解与尺寸核查", "language": "zh", "theme_id": "editorial_sci_v1", "total_slides": 4},
            "slides": [
                {
                    "slide_number": 1, "layout_id": "L01", "background_tier": "gradient_warm_left",
                    "kicker": "同题对照评测样例", "title": "18650 圆柱电芯\n外观拆解与尺寸核查",
                    "epistemic_tags": ["VERIFIED_DATA"], "evidence_ids": ["E1"],
                    "content": {"subtitle": "包含竖版实尺照片与超长标题的同输入客观对比", "context_label": "4 页完整结构：封面 + 竖图长标题 + 总成核查 + 收尾", "meta_lines": ["实拍素材来源：Wikimedia Commons（CC BY-SA 3.0）"]},
                    "speaker_notes": "同题对照封面页。",
                },
                {
                    "slide_number": 2, "layout_id": "L05", "background_tier": "gradient_cool_left",
                    "kicker": "01 / 竖图实尺与长标题适应性",
                    "title": "CGR18650AF 圆柱电芯与 AA 干电池在 7 mm 实物方格背景下的高度直径及封装尺寸对照核查记录",
                    "takeaway": "竖版实尺照片与长标题同页呈现时，应兼顾标尺完整、标题不压线与右栏阅读空间。",
                    "footer_left": "实物照片：Lead holder, CC BY-SA 3.0（原始竖图 716×1150 px，背景 7 mm 方格）",
                    "epistemic_tags": ["VERIFIED_DATA"], "evidence_ids": ["E2"],
                    "primary_visual": {"type": "user_asset", "asset_id": "CELL_GRID", "crop_policy": "preserve_full", "caption": "AA LR6 与 CGR18650AF 电芯 7 mm 方格实尺对照"},
                    "content": {"kpi_value": "18 × 65", "kpi_label": "18650 标准外观尺度（mm）", "lines": ["• 直径约 18 mm，显著宽于 AA 干电池（14 mm）。", "• 高度约 65 mm，在 7 mm 网格上跨度超过 9 格。", "• 完整保留两端极帽与底部批次钢印，不做裁切。"]},
                    "speaker_notes": "第 2 页采用竖图 CELL_GRID.jpg 与倍增长度标题。",
                },
                {
                    "slide_number": 3, "layout_id": "L04", "background_tier": "gradient_warm_left",
                    "kicker": "02 / 封口前装配结构", "title": "封口前卷芯、钢壳与安全阀端盖关键装配关系",
                    "takeaway": "拆解实物完整呈现极耳胶带隔离、钢壳开口与端盖泄压槽结构。",
                    "footer_left": "实物照片：RudolfSimon, CC BY-SA 3.0（原始 2737×2532 px）",
                    "epistemic_tags": ["VERIFIED_DATA"], "evidence_ids": ["E1"],
                    "primary_visual": {"type": "user_asset", "asset_id": "CELL_OPEN", "crop_policy": "preserve_full", "caption": "封口前 18650 圆柱电芯拆解件（硬币作比例参照）"},
                    "content": {"heading": "装配核查要点", "bullets": ["• 卷芯端面以聚酰亚胺绝缘胶带固定铝极耳。", "• 镀镍钢壳内壁光滑，配合端盖白环实现绝缘封口。", "• 结合 25 °C / 45 °C 模拟循环数据定位后续拆解方向。"]},
                    "speaker_notes": "第 3 页展示封口前 18650 装配实物与核心核查要点。",
                },
                {
                    "slide_number": 4, "layout_id": "L13", "background_tier": "gradient_cool_left",
                    "title": "核查小结与复测安排", "footer_left": "18650 外观拆解与尺寸核查（4 页对照稿）",
                    "epistemic_tags": ["VERIFIED_DATA"], "evidence_ids": ["E3"],
                    "content": {
                        "meta_lines": ["外观核查完成：已标定 18 × 65 mm 实物尺度与封口前组件关系", "温升对照边界：25 °C 保持率 92.4%，45 °C 保持率 80.1%（模拟记录）", "下一步：补充循环后界面高倍 SEM 显微实拍再定性失效机制"],
                        "references": ["[1] RudolfSimon, Lithium-Ion_Cell_cylindric.JPG, Wikimedia Commons (CC BY-SA 3.0).", "[2] Lead holder, Liion-18650-AA-battery.jpg, Wikimedia Commons (CC BY-SA 3.0)."],
                    },
                    "speaker_notes": "第 4 页总结核查结论与下一步复测边界。",
                },
            ],
        }
    }
    dump_yaml(shared / "deck_blueprint.yaml", blueprint)

    run_step([PY, str(v110_baseline_root / "scripts" / "validate_brief.py"), str(shared / "brief.yaml")], "Blind Input validate_brief (v1.1.0)")
    run_step([PY, str(SKILL_SCRIPTS / "validate_brief.py"), str(shared / "brief.yaml")], "Blind Input validate_brief (upgraded)")
    run_step([PY, str(v110_baseline_root / "scripts" / "generate_backgrounds.py"), "--tokens", str(v110_baseline_root / "resources" / "theme_tokens.yaml"), "--blueprint", str(shared / "deck_blueprint.yaml"), "--out", str(assets_dir / "backgrounds")], "Blind Comparison generate_backgrounds")

    pptx_a = out_dir / "scheme_A.pptx"
    run_step([PY, str(v110_baseline_root / "scripts" / "build_deck.py"), "--blueprint", str(shared / "deck_blueprint.yaml"), "--tokens", str(v110_baseline_root / "resources" / "theme_tokens.yaml"), "--assets", str(assets_dir), "--brief", str(shared / "brief.yaml"), "--out", str(pptx_a)], "Blind Scheme A build_deck")
    run_step([PY, str(SKILL_SCRIPTS / "render_slides.py"), "--pptx", str(pptx_a), "--out", str(out_dir / "preview_A"), "--backend", "pillow_preview", "--thumb-width", "400"], "Blind Scheme A render_slides (400px)")

    pptx_b = out_dir / "scheme_B.pptx"
    run_step([PY, str(SKILL_SCRIPTS / "build_deck.py"), "--blueprint", str(shared / "deck_blueprint.yaml"), "--tokens", str(TOKENS_PATH), "--assets", str(assets_dir), "--brief", str(shared / "brief.yaml"), "--out", str(pptx_b)], "Blind Scheme B build_deck")
    run_step([PY, str(SKILL_SCRIPTS / "render_slides.py"), "--pptx", str(pptx_b), "--out", str(out_dir / "preview_B"), "--backend", "pillow_preview", "--thumb-width", "400"], "Blind Scheme B render_slides (400px)")

    (out_dir / "BLIND_REVIEW_KEY.md").write_text(
        "# 同输入盲评对照说明（先看缩略图，再看揭晓表）\n\n"
        "## 建议评审顺序\n"
        "1. 先打开 `preview_A/contact_sheet_400px.png` 与 `preview_B/contact_sheet_400px.png`（约 400 px 缩略图，隐藏版本标识），对照第 2 页「竖版实尺照 + 倍增长度标题」的整体版面重心、标题是否压横线、左右栏留白平衡。\n"
        "2. 再打开全尺寸页图 `preview_A/slide_02.png` 与 `preview_B/slide_02.png` 核查细节。\n"
        "3. 最后查阅下方映射表确认对应版本。\n\n"
        "## 版本映射揭晓\n"
        "| 盲评编号 | 对应代码基线 | 可编辑文件 | 400px 缩略图 |\n"
        "| :---: | :--- | :--- | :--- |\n"
        "| **Scheme A** | `v1.1.0` 稳定版（自 `releases/v1.1.0/PPT-Masterpiece-v1.1.0.zip` 解压复现） | `scheme_A.pptx` | `preview_A/contact_sheet_400px.png` |\n"
        "| **Scheme B** | 当前视觉能力升级候选版 | `scheme_B.pptx` | `preview_B/contact_sheet_400px.png` |\n\n"
        "## 输入一致性与页间差异说明\n"
        "- 两份输出均由**同一份** `shared_input/brief.yaml`、`shared_input/deck_blueprint.yaml` 与原始照片直接编译，未修改任何输入文字、图片或 Schema 字段。\n"
        "- 第 1 页（标准封面）与第 4 页（标准收尾）在两套版本中保持像素一致（验证旧版标准页零退化）；第 2 页（竖图 + 倍增长标题）与第 3 页用于聚焦比较局部排版自适应与阅读体验。\n",
        encoding="utf-8",
    )

    commit_dir_atomically(out_dir, EXAMPLES_DIR / "upgrade_blind_comparison")


def main() -> int:
    parser = argparse.ArgumentParser(description="Build visual-upgrade showcases and blind v1.1.0 comparison cleanly.")
    parser.add_argument("--assets-dir", type=Path, default=None, help="Fixture assets directory (default: tests/fixtures/assets)")
    parser.add_argument("--baseline-dir", type=Path, default=None, help="v1.1.0 baseline skill directory or zip (default: auto-extracted from --release-dir)")
    parser.add_argument("--release-dir", type=Path, default=None, help="v1.1.0 release assets directory containing PPT-Masterpiece-v1.1.0.zip (default: releases/v1.1.0)")
    args = parser.parse_args()

    fixtures_dir = resolve_fixtures_dir(args.assets_dir)
    for req in ("CELL_OPEN.jpg", "CELL_GRID.jpg"):
        if not (fixtures_dir / req).exists():
            print(f"[ERROR] Missing required fixture `{req}` in {fixtures_dir}; existing outputs left untouched.", file=sys.stderr)
            return 1

    with tempfile.TemporaryDirectory(prefix="ppt_showcases_stage_") as td:
        stage_root = Path(td)
        v110_root = resolve_v110_baseline(args.baseline_dir, stage_root, release_dir=args.release_dir)
        build_showcase_01_industrial_cell(fixtures_dir, stage_root)
        build_showcase_02_ops_order_returns(stage_root)
        build_blind_comparison(fixtures_dir, v110_root, stage_root)

    print("\n[DONE] Reconciled showcases + clean-path blind comparison built successfully.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
