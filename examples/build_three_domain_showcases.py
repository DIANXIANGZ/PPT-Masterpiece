#!/usr/bin/env python3
"""
Build the Cohesive Three-Domain Visual Upgrade Showcases + S04 Fluorescence Fixture + Portrait First-Pass Regression:
  1. examples/domain_01_business_product/      (4 slides: cohesive single-product Sony WM-FX421 proposal — whole -> control inspect -> dual-denominator market share -> missing-angle photo checklist)
  2. examples/domain_02_science_evidence/      (5 slides: cohesive Columbia Glacier research deck — 1986 baseline -> 1986 vs 2019 cross-time -> 1986 moraine/terminus details -> 5-transect overlay -> 5-transect small multiples)
  3. examples/domain_03_art_exhibition/        (4 slides in 16:9 + 4:3 narrow screen: true gallery poster & monograph — Prussian-blue entrance poster, full artwork wall-label spread, return-to-whole dual close-ups, and long-title dark gallery poster variant — ZERO report header/orange takeaway chrome!)
  4. examples/domain_04_unseen_material_t6/    (3 slides: portrait Game Boy first-pass standard-pipeline regression sample — honestly labeled as catalog regression baseline, NOT independent unseen T6)
  5. tests/fixtures/s04_fluorescence_case/     (2 slides: standalone S04 fluorescence multi-channel fixture deck for 研测 2 adversarial tests)

Zero personal paths; builds into temporary staging directories and commits atomically.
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
FIXTURES_OUT = REPO_ROOT / "tests" / "fixtures"
PY = sys.executable

sys.path.insert(0, str(REPO_ROOT / "tests"))
from test_env_utils import resolve_fixtures_dir


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def dump_yaml(path: Path, data: dict):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(yaml.safe_dump(data, allow_unicode=True, sort_keys=False), encoding="utf-8")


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
        for line in proc.stdout.strip().splitlines()[:8]:
            print("   ", line)
    return proc


def commit_dir_atomically(staged: Path, target: Path):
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


def run_full_pipeline(
    work_dir: Path,
    pptx_name: str,
    label_prefix: str,
    blueprint_name: str = "deck_blueprint.yaml",
    preview_subdir: str = "preview",
    qa_name: str = "qa_report.md",
):
    brief_p = work_dir / "brief.yaml"
    bp_p = work_dir / blueprint_name
    assets_p = work_dir / "assets"
    pptx_p = work_dir / pptx_name

    run_step([PY, str(SKILL_SCRIPTS / "validate_brief.py"), str(brief_p)], f"{label_prefix} Gate1")
    run_step([PY, str(SKILL_SCRIPTS / "analyze_assets.py"), "--brief", str(brief_p), "--out", str(work_dir / "asset_analysis.yaml")], f"{label_prefix} analyze_assets")
    run_step([PY, str(SKILL_SCRIPTS / "validate_blueprint.py"), str(bp_p), "--brief", str(brief_p), "--tokens", str(TOKENS_PATH)], f"{label_prefix} Gate2")
    run_step([PY, str(SKILL_SCRIPTS / "generate_backgrounds.py"), "--tokens", str(TOKENS_PATH), "--blueprint", str(bp_p), "--out", str(assets_p / "backgrounds")], f"{label_prefix} backgrounds")
    run_step([PY, str(SKILL_SCRIPTS / "build_deck.py"), "--blueprint", str(bp_p), "--tokens", str(TOKENS_PATH), "--assets", str(assets_p), "--brief", str(brief_p), "--out", str(pptx_p)], f"{label_prefix} build_deck")
    run_step([PY, str(SKILL_SCRIPTS / "qa_audit.py"), "--pptx", str(pptx_p), "--tokens", str(TOKENS_PATH), "--brief", str(brief_p), "--blueprint", str(bp_p), "--report", str(work_dir / qa_name)], f"{label_prefix} qa_audit")
    run_step([PY, str(SKILL_SCRIPTS / "render_slides.py"), "--pptx", str(pptx_p), "--out", str(work_dir / preview_subdir), "--backend", "pillow_preview", "--thumb-width", "400"], f"{label_prefix} render_slides")


# ==============================================================================
# Domain 1: Cohesive Single-Product Business Proposal (Sony WM-FX421 Walkman, 4 slides)
# ==============================================================================
def build_domain_01_business_product(fixtures_dir: Path, stage_root: Path):
    out_dir = stage_root / "domain_01_business_product"
    assets_dir = out_dir / "assets"
    assets_dir.mkdir(parents=True, exist_ok=True)
    shutil.copy2(fixtures_dir / "B17_sony_walkman.jpg", assets_dir / "B17_sony_walkman.jpg")
    h17 = sha256_file(assets_dir / "B17_sony_walkman.jpg")

    brief = {
        "brief": {
            "mode": "custom",
            "meta": {
                "project_id": "domain_01_business_product",
                "title": "便携随身听复刻立项：形态交互核查与市场渗透口径评估",
                "context_label": "单一产品连贯商务提案（4 页）",
                "deck_type": "tech_briefing",
                "language": "zh",
                "audience": "产品立项委员会与工业设计团队",
                "duration_min": 6,
                "target_slides": {"min": 4, "max": 4},
            },
            "narrative": {
                "central_hook": "围绕经典便携随身听复刻方案，如何在一份连贯提案中先后交代整机外形、控制区交互、市场渗透双分母口径与待补拍角度？",
                "take_home_message": "先以整机原图确立外形材质与自动定位控制区按键，再用分母隔离表核算复刻细分市场边界，最后诚实列出待补拍侧面接口与标尺清单。",
                "story_beats": [
                    "随身听整机外观轮廓与材质主次（不虚构场景与未测尺寸）",
                    "同一实物切换为控制区交互检视（自动生成整机锚点 + 控制区局部放大）",
                    "便携音频复刻市场渗透双分母评估（严格隔离年度新品销量分母与在用存量分母）",
                    "工业设计立项边界与待补拍多角度清单（缺侧面接口与实物尺照片时明确指出需补拍）",
                ],
            },
            "ground_truth_ledger": [
                {"id": "E1", "epistemic_tag": "VERIFIED_DATA", "claim": "Sony WM-FX421 随身听正面整机与银色控制区照片（Evan-Amos, Wikimedia Commons, Public Domain / CC0）。", "source": "https://commons.wikimedia.org/wiki/File:Sony-wm-fx421-walkman.jpg"},
                {"id": "E2", "epistemic_tag": "VERIFIED_DATA", "claim": "模拟市场立项口径：便携音频复刻款预计占年度新品销量 28.0%（分母：年度便携音频新品销量），占在用存量设备 14.5%（分母：在用便携播放机存量），分母不同禁止直接相加减。", "source": "模拟立项测算表（双分母口径边界演示）"},
                {"id": "E3", "epistemic_tag": "HYPOTHESIS_UNVERIFIED", "claim": "当前仅掌握正面实物图，尚缺侧面 3.5 mm 耳机口、电池仓厚度及带标尺实拍，拟在模具评审前补拍确认。", "source": "工业设计资料缺口清单（待补拍）"},
            ],
            "user_assets": [
                {
                    "asset_id": "WALKMAN",
                    "kind": "photo",
                    "path": "assets/B17_sony_walkman.jpg",
                    "usage_rule": "mandatory",
                    "purpose": "detail_source",
                    "crop_policy": "preserve_full",
                    "allow_detail_crop": True,
                    "sha256": h17,
                    "source": "https://commons.wikimedia.org/wiki/File:Sony-wm-fx421-walkman.jpg",
                    "license": "Evan-Amos (Public Domain / CC0)",
                    "focus_regions": [
                        {"label": "control_panel", "rect": [0.22, 0.34, 0.50, 0.40], "caption": "银色控制区：液晶窗、调频键与 1–5 预置按键", "min_detail_px": 160},
                    ],
                    "caption": "Sony WM-FX421 便携随身听正面实物（Evan-Amos, CC0）",
                },
            ],
            "content_requirements": {
                "required_outline": ["随身听外观", "控制区交互", "分母", "待补拍"],
                "verbatim_phrases": ["禁止以同单位直接相加减"],
            },
            "acceptance_criteria": [
                {"id": "AC1", "rule": "总页数严格为 4 页", "check_type": "auto", "check": "slide_count", "expected": 4},
                {"id": "AC2", "rule": "产品原图完整嵌入无变形", "check_type": "auto", "check": "required_assets", "expected": ["WALKMAN"]},
                {"id": "AC3", "rule": "贯穿同一产品依次覆盖外观、控制区、双分母口径与补拍清单", "check_type": "auto", "check": "outline_order", "expected": ["随身听外观", "控制区交互", "分母", "待补拍"]},
                {"id": "AC4", "rule": "双分母底线原句完整保留", "check_type": "auto", "check": "verbatim"},
            ],
            "red_lines": ["整份提案贯穿同一随身听产品与立项问题", "缺少侧面接口与标尺照片时明确指出待补拍角度，严禁猜测尺寸"],
        }
    }
    dump_yaml(out_dir / "brief.yaml", brief)

    blueprint = {
        "blueprint": {
            "deck_meta": {
                "mode": "custom",
                "title": "便携随身听复刻立项：形态交互核查与市场渗透口径评估",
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
                    "layout_id": "L04",
                    "background_tier": "paper_neutral",
                    "slide_task": "contextualize_scene",
                    "reading_order": ["轮廓", "表面材质与高光", "整机结构判断"],
                    "continuity_exception": {"group_id": "walkman_task_pair", "kind": "progression", "reason": "同产品由整机外形切入控制区操作定位。"},
                    "kicker": "01 / 复刻机型整机外观",
                    "title": "随身听外观：深灰机身与银色中控区自然分出主次",
                    "takeaway": "整机先交代材质、顶部按键位与底缘投影，不虚构使用场景或未测尺寸。",
                    "footer_left": "实物照片：Evan-Amos (Wikimedia Commons, CC0) | 本图无实物标尺，不作尺寸估算。",
                    "epistemic_tags": ["VERIFIED_DATA"],
                    "evidence_ids": ["E1"],
                    "primary_visual": {"type": "user_asset", "asset_id": "WALKMAN", "crop_policy": "preserve_full", "caption": "正面整机轮廓与表面质感（保持原始纵横比）"},
                    "content": {
                        "heading": "外观与形体观察",
                        "bullets": [
                            "• 深灰哑光机身与银色拉丝中控板自然分层。",
                            "• 顶部机械键标明盲操位置，右侧可见耳机口。",
                            "• 仅凭正面照不推导整机厚度与毫米级尺寸。",
                        ],
                    },
                    "speaker_notes": "第 1 页聚焦同一便携随身听产品的整机外形认识（contextualize_scene），不虚构场景与标尺。",
                },
                {
                    "slide_number": 2,
                    "layout_id": "L04",
                    "background_tier": "paper_neutral",
                    "slide_task": "inspect_object",
                    "reading_order": ["整机", "控制区", "操作说明"],
                    "continuity_exception": {"group_id": "walkman_task_pair", "kind": "progression", "reason": "同产品由整机外形切入控制区操作定位，自动切换为整机锚点+控制区放大。"},
                    "kicker": "02 / 控制区交互定位",
                    "title": "控制区交互：先由整机找位置，再核对银色面板按键",
                    "takeaway": "由整机红框指向放大控制区，观众无需仿绘按钮即可读清按键排布。",
                    "footer_left": "实物来源同第 1 页（Evan-Amos, CC0）；局部取自同一原片并保持回看整机定位。",
                    "epistemic_tags": ["VERIFIED_DATA"],
                    "evidence_ids": ["E1"],
                    "primary_visual": {"type": "user_asset", "asset_id": "WALKMAN", "crop_policy": "preserve_full", "caption": "银色控制区：液晶窗、调频键与 1–5 预置键"},
                    "content": {
                        "heading": "操作路径要点",
                        "bullets": [
                            "• 液晶窗居中，两侧对称布置功能键。",
                            "• 下排 1–5 预置键等距横向排布。",
                            "• 放大区直取原片，可回溯整机位置。",
                        ],
                    },
                    "speaker_notes": "第 2 页使用同一 WALKMAN 资产切换为 inspect_object 任务，自动生成整机定位红框与控制区非破坏性放大。",
                },
                {
                    "slide_number": 3,
                    "layout_id": "L07",
                    "background_tier": "paper_neutral",
                    "slide_task": "compare_conditions",
                    "reading_order": ["主标题", "左表：销量占比与存量占比双分母对照", "右栏：口径边界底线"],
                    "separate_denominator_panels": True,
                    "kicker": "03 / 复刻市场渗透双分母口径",
                    "title": "同为百分比但分母不同：销量占比与存量占比须分列解读",
                    "takeaway": "销量占比（28.0%）与存量占比（14.5%）分母不同，禁止以同单位直接相加减。",
                    "footer_left": "模拟立项数据：分母分别为「年度便携音频新品销量」与「在用便携播放机存量」，统计周期 2027 年预测。",
                    "epistemic_tags": ["VERIFIED_DATA"],
                    "evidence_ids": ["E2"],
                    "data_check": [
                        {"label": "新品销量占比", "category": "新品销量占比", "series": "模拟值", "value": "28.0%", "numeric_value": 28.0, "unit": "%", "denominator": "年度便携音频新品销量", "target_type": "table"},
                        {"label": "在用存量占比", "category": "在用存量占比", "series": "模拟值", "value": "14.5%", "numeric_value": 14.5, "unit": "%", "denominator": "在用便携播放机存量", "target_type": "table"},
                    ],
                    "data_reconciliation": {"simulated": True},
                    "content": {
                        "headers": ["指标", "模拟值", "统计分母"],
                        "rows": [
                            ["新品销量占比", "28.0%", "年度便携音频新品销量"],
                            ["在用存量占比", "14.5%", "在用便携播放机存量"],
                        ],
                        "highlight_last_col": True,
                        "side_heading": "口径底线",
                        "side_items": [
                            "销量为流量，存量为保有量。",
                            "同用 % 但分母完全不同。",
                            "严禁直接相加减或作差。",
                        ],
                    },
                    "speaker_notes": "第 3 页围绕同一便携随身听复刻立项测算，演示同单位（%）但不同分母的严格隔离。",
                },
                {
                    "slide_number": 4,
                    "layout_id": "L08",
                    "background_tier": "paper_neutral",
                    "slide_task": "evaluate_claim",
                    "reading_order": ["主标题", "左栏：已核实正面依据", "中栏：待补拍多角度清单", "右栏：立项放行前提"],
                    "kicker": "04 / 立项资料边界与待补拍清单",
                    "title": "模具评审前待补拍清单：明确缺少侧面接口与标尺照片",
                    "takeaway": "现有正面照仅支持外观与按键布局核查，接口兼容性与厚度须待补拍实照确认。",
                    "footer_left": "资料边界：以下补拍项为拟定立项前核查动作，未补齐实照前不凭推测定稿尺寸。",
                    "epistemic_tags": ["HYPOTHESIS_UNVERIFIED"],
                    "evidence_ids": ["E1", "E3"],
                    "content": {
                        "columns": [
                            {
                                "heading": "01  已核实内容",
                                "accent": "navy",
                                "items": [
                                    "正面外壳材质分层与顶部机械键布局已清晰可见。",
                                    "银色面板液晶窗与 1–5 预置键排布可直接用于交互评审。",
                                ],
                            },
                            {
                                "heading": "02  待补拍角度",
                                "accent": "terracotta",
                                "items": [
                                    "补拍右侧面直视近照，核对 3.5 mm 耳机口与外接供电口。",
                                    "补拍背面与卡带仓开盖照，确认电池仓厚度与卡扣。",
                                ],
                            },
                            {
                                "heading": "03  尺度实测前提",
                                "accent": "navy",
                                "items": [
                                    "须与标准毫米标尺同框拍摄，方可在图纸标注外廓尺寸。",
                                    "拟于下周样机评审前补齐上述照片后再定型结构。",
                                ],
                            },
                        ]
                    },
                    "speaker_notes": "第 4 页总结单一产品提案的证据边界，主动指出缺少侧面接口与标尺照片，严格遵循缺图说明需补拍角度而不凭推测补齐的原则。",
                },
            ],
        }
    }
    dump_yaml(out_dir / "deck_blueprint.yaml", blueprint)
    run_full_pipeline(out_dir, "Domain_01_Business_Product_4p.pptx", "Domain01")
    commit_dir_atomically(out_dir, EXAMPLES_DIR / "domain_01_business_product")


# ==============================================================================
# Domain 2: Cohesive 5-Slide Columbia Glacier Scientific Briefing
# ==============================================================================
def build_domain_02_science_evidence(fixtures_dir: Path, stage_root: Path):
    out_dir = stage_root / "domain_02_science_evidence"
    assets_dir = out_dir / "assets"
    assets_dir.mkdir(parents=True, exist_ok=True)
    for fn in ("S01_columbia_glacier_1986.jpg", "S02_columbia_glacier_2019.jpg"):
        shutil.copy2(fixtures_dir / fn, assets_dir / fn)

    h_s01 = sha256_file(assets_dir / "S01_columbia_glacier_1986.jpg")
    h_s02 = sha256_file(assets_dir / "S02_columbia_glacier_2019.jpg")

    # Shared raw 5-transect simulated Columbia Glacier ice-flux/velocity dataset WITH outlier
    raw_ms = {
        "dataset": "columbia_glacier_5_transect_velocity_simulated",
        "data_nature": "模拟哥伦比亚冰川 5 条观测断面流速序列（含单断面峰值异常，用于对比同轴叠合与分面降噪视图）",
        "unit": "m/d",
        "y_min": 0,
        "y_max": 100,
        "x_labels": ["1990", "1995", "2000", "2005", "2010", "2015", "2019"],
        "series": [
            {"name": "西支断面 A", "values": [24.0, 26.5, 29.0, 31.2, 30.8, 32.1, 33.0], "highlight": False},
            {"name": "主支中段 B", "values": [28.0, 31.0, 35.5, 88.5, 42.0, 39.2, 38.0], "highlight": True, "outlier_index": 3},
            {"name": "东支断面 C", "values": [45.0, 44.2, 46.1, 47.5, 46.8, 45.9, 46.4], "highlight": False},
            {"name": "上游冰源 D", "values": [58.0, 56.5, 55.2, 54.0, 53.6, 52.8, 52.0], "highlight": False},
            {"name": "岩体侧翼 E", "values": [18.5, 19.2, 20.4, 21.8, 22.1, 23.0, 23.5], "highlight": False},
        ],
    }
    dump_yaml(out_dir / "raw_multi_series.yaml", raw_ms)

    brief = {
        "brief": {
            "mode": "custom",
            "meta": {
                "project_id": "domain_02_science_evidence",
                "title": "阿拉斯加哥伦比亚冰川 1986–2019 跨期退缩与断面动态评估",
                "context_label": "连续科研汇报样稿（5 页同一冰川专题）",
                "deck_type": "paper_talk",
                "language": "zh",
                "audience": "地学与遥感评审专家",
                "duration_min": 8,
                "target_slides": {"min": 5, "max": 5},
            },
            "narrative": {
                "central_hook": "1986 至 2019 年哥伦比亚冰川沿固定岩体地标如何退缩，且同一批断面流速曲线如何既看共性波动又追踪单断面异常？",
                "take_home_message": "先锁定固定岩体地标与 5 km 标尺，再完成 1986/2019 同地跨期对照与地貌局部细读，最后用同轴叠合与分面降噪呈现断面异常峰并严守测量边界。",
                "story_beats": [
                    "1986 年基准影像定位固定岩体（Great Nunatak）与左下 5 km 标尺",
                    "1986 vs 2019 同地跨期对照（锁定 location_id 与双日期，不凭像素报位移）",
                    "1986 基准影像关键地貌局部细读（全貌回溯 + 中碛交汇与冰舌末端原生局部）",
                    "5 断面模拟流速原值叠合视图（检验共同波动与 2005 年 88.5 m/d 异常峰）",
                    "同一批原数据切换分面降噪视图（逐行追踪主支 B，保留灰线背景对照与锁轴）",
                ],
            },
            "ground_truth_ledger": [
                {"id": "E1", "epistemic_tag": "VERIFIED_DATA", "claim": "NASA Earth Observatory / USGS Landsat 1986-07-28 哥伦比亚冰川假彩色遥感影像（含 5 km 标尺与指北针）。", "source": "https://science.nasa.gov/earth/earth-observatory/world-of-change/columbia-glacier/"},
                {"id": "E2", "epistemic_tag": "VERIFIED_DATA", "claim": "NASA Earth Observatory / USGS Landsat 2019-08-04 哥伦比亚冰川同地遥感影像（深色水面退入原冰舌主干区）。", "source": "https://science.nasa.gov/earth/earth-observatory/world-of-change/columbia-glacier/"},
                {"id": "E3", "epistemic_tag": "VERIFIED_DATA", "claim": "模拟哥伦比亚冰川 5 断面流速序列：主支中段 B 在 2005 年出现 88.5 m/d 加速峰值，其余 4 断面维持在 18.5–58.0 m/d 区间。", "source": "raw_multi_series.yaml (模拟断面流速数据, 单位 m/d, 轴范围 0–100)"},
            ],
            "user_assets": [
                {
                    "asset_id": "GLACIER_1986",
                    "kind": "photo",
                    "path": "assets/S01_columbia_glacier_1986.jpg",
                    "usage_rule": "mandatory",
                    "purpose": "detail_source",
                    "crop_policy": "preserve_full",
                    "allow_detail_crop": True,
                    "sha256": h_s01,
                    "location_id": "columbia_glacier_alaska",
                    "observation_date": "1986-07-28",
                    "source": "https://science.nasa.gov/earth/earth-observatory/world-of-change/columbia-glacier/",
                    "license": "NASA Earth Observatory / USGS Landsat (Public Domain)",
                    "protected_regions": [{"label": "north_arrow_and_5km_scale", "rect": [0.00, 0.88, 0.22, 0.12]}],
                    "caption": "1986-07-28 哥伦比亚冰川起点（含指北针与 5 km 标尺）",
                },
                {
                    "asset_id": "GLACIER_2019",
                    "kind": "photo",
                    "path": "assets/S02_columbia_glacier_2019.jpg",
                    "usage_rule": "mandatory",
                    "purpose": "evidence",
                    "crop_policy": "preserve_full",
                    "allow_detail_crop": False,
                    "sha256": h_s02,
                    "location_id": "columbia_glacier_alaska",
                    "observation_date": "2019-08-04",
                    "source": "https://science.nasa.gov/earth/earth-observatory/world-of-change/columbia-glacier/",
                    "license": "NASA Earth Observatory / USGS Landsat (Public Domain)",
                    "protected_regions": [{"label": "north_arrow_and_5km_scale", "rect": [0.00, 0.88, 0.22, 0.12]}],
                    "caption": "2019-08-04 同地遥感影像（深色水面进入原冰舌区）",
                },
            ],
            "content_requirements": {
                "required_outline": ["1986", "2019", "地貌局部", "叠合", "分面"],
                "verbatim_phrases": ["不凭图上像素直接报告定量位移"],
            },
            "acceptance_criteria": [
                {"id": "AC1", "rule": "总页数严格为 5 页", "check_type": "auto", "check": "slide_count", "expected": 5},
                {"id": "AC2", "rule": "全部观测原图完整嵌入无裁剪变形", "check_type": "auto", "check": "required_assets", "expected": ["GLACIER_1986", "GLACIER_2019"]},
                {"id": "AC3", "rule": "连续围绕同一哥伦比亚冰川展开", "check_type": "auto", "check": "outline_order", "expected": ["1986", "2019", "地貌局部", "叠合", "分面"]},
                {"id": "AC4", "rule": "定量测量边界声明完整保留", "check_type": "auto", "check": "verbatim"},
            ],
            "red_lines": ["跨期对照必须锁定相同 location_id 与明确拍摄日期", "多序列切换视图不得删去 88.5 m/d 异常峰或更改 0–100 纵轴"],
        }
    }
    dump_yaml(out_dir / "brief.yaml", brief)

    blueprint = {
        "blueprint": {
            "deck_meta": {
                "mode": "custom",
                "title": "阿拉斯加哥伦比亚冰川 1986–2019 跨期退缩与断面动态评估",
                "language": "zh",
                "theme_id": "editorial_sci_v1",
                "total_slides": 5,
                "canvas_cm": [33.867, 19.05],
                "allow_custom_opening": True,
                "allow_custom_closing": True,
            },
            "slides": [
                {
                    "slide_number": 1,
                    "layout_id": "L04",
                    "background_tier": "paper_neutral",
                    "slide_task": "contextualize_scene",
                    "reading_order": ["固定岩体地标 Great Nunatak", "冰舌末端 Terminus", "左下指北针与 5 km 标尺"],
                    "kicker": "01 / 冰川观测起点（1986）",
                    "title": "先认出固定岩体地标：1986 年哥伦比亚冰川遥感基准",
                    "takeaway": "以左侧山脊与中部 Great Nunatak 为不移动参照，左下指北针与 5 km 标尺完整保留。",
                    "footer_left": "来源：NASA Earth Observatory / USGS Landsat（1986-07-28，假彩色遥感编码，Public Domain）。",
                    "epistemic_tags": ["VERIFIED_DATA"],
                    "evidence_ids": ["E1"],
                    "primary_visual": {"type": "user_asset", "asset_id": "GLACIER_1986", "crop_policy": "preserve_full", "caption": "1986-07-28 观测起点（保留指北针、5 km 标尺与原始地名）"},
                    "content": {
                        "heading": "读图锚点与边界",
                        "bullets": [
                            "• 先沿左侧绿褐色山脊锁定中部 Great Nunatak 岩体。",
                            "• 再向下找到 1986 年冰舌末端（Terminus）位置。",
                            "• 假彩色用于区分冰雪（浅蓝）与植被（绿），非肉眼真彩。",
                        ],
                    },
                    "speaker_notes": "第 1 页建立 1986 年哥伦比亚冰川基准与固定岩体参照。",
                },
                {
                    "slide_number": 2,
                    "layout_id": "L02",
                    "background_tier": "paper_neutral",
                    "slide_task": "compare_conditions",
                    "reading_order": ["固定岩体位置对齐", "左：1986-07-28 冰舌", "右：2019-08-04 深色水面退缩", "底部测量边界"],
                    "comparison_group": {"id": "columbia_glacier_pair", "kind": "same_location_over_time", "indicator": "冰缘位置变化", "unit": "km"},
                    "kicker": "02 / 同地跨期对照（1986 vs 2019）",
                    "title": "同地跨期对照：2019 年深色水面已退入原冰舌主干区",
                    "takeaway": "沿相同岩体可见冰舌退缩，但不凭图上像素直接报告定量位移，定量仍需原始数据。",
                    "footer_left": "地点：Columbia Glacier, Alaska | 左 1986-07-28、右 2019-08-04（NASA / USGS Landsat，方向与 5 km 标尺均保留）。",
                    "epistemic_tags": ["VERIFIED_DATA"],
                    "evidence_ids": ["E1", "E2"],
                    "visuals": [
                        {
                            "asset_id": "GLACIER_1986",
                            "object_id": "glacier_1986",
                            "location_id": "columbia_glacier_alaska",
                            "observation_date": "1986-07-28",
                            "rect_cm": [1.8, 3.6, 14.5, 9.8],
                            "crop_policy": "preserve_full",
                            "caption": "1986-07-28：冰舌末端延伸至下方峡湾入口",
                            "caption_rect_cm": [1.8, 13.6, 14.5, 0.8],
                        },
                        {
                            "asset_id": "GLACIER_2019",
                            "object_id": "glacier_2019",
                            "location_id": "columbia_glacier_alaska",
                            "observation_date": "2019-08-04",
                            "rect_cm": [17.5, 3.6, 14.5, 9.8],
                            "crop_policy": "preserve_full",
                            "caption": "2019-08-04：深色海水进入原冰舌主干与西支交汇处",
                            "caption_rect_cm": [17.5, 13.6, 14.5, 0.8],
                            "relation_note": "同一地点不同成像年份（1986-07-28 vs 2019-08-04）",
                        },
                    ],
                    "speaker_notes": "第 2 页同地跨期并列 1986 与 2019 影像，保留各自指北针与 5 km 标尺。",
                },
                {
                    "slide_number": 3,
                    "layout_id": "L04",
                    "background_tier": "paper_neutral",
                    "slide_task": "inspect_object",
                    "reading_order": ["左：1986 全幅定位", "中：中碛交汇带", "右：冰舌末端崩解前缘"],
                    "kicker": "03 / 1986 关键地貌局部细读",
                    "title": "地貌局部定位：中碛交汇带与 1986 年冰舌崩解前缘",
                    "takeaway": "两处地貌局部均取自左侧 1986 年同一遥感原图，确保局部观察可随时回溯全景标尺。",
                    "footer_left": "来源同第 1 页（NASA / USGS Landsat, 1986-07-28）；中、右局部直接源自左侧原幅。",
                    "epistemic_tags": ["VERIFIED_DATA"],
                    "evidence_ids": ["E1"],
                    "visuals": [
                        {
                            "asset_id": "GLACIER_1986",
                            "object_id": "glacier_ref",
                            "rect_cm": [1.8, 4.0, 11.4, 9.6],
                            "crop_policy": "preserve_full",
                            "caption": "1986 全景定位（含左下 5 km 标尺）",
                            "caption_rect_cm": [1.8, 13.8, 11.4, 0.8],
                        },
                        {
                            "asset_id": "GLACIER_1986",
                            "object_id": "moraine_detail",
                            "derived_from_asset_id": "GLACIER_1986",
                            "source_rect": [0.32, 0.22, 0.38, 0.38],
                            "min_detail_px": 150,
                            "rect_cm": [14.2, 4.0, 8.6, 9.4],
                            "crop_policy": "allow_detail_crop",
                            "caption": "局部 A：主支与西支中碛交汇带",
                            "caption_rect_cm": [14.2, 13.7, 8.6, 0.85],
                        },
                        {
                            "asset_id": "GLACIER_1986",
                            "object_id": "terminus_detail",
                            "derived_from_asset_id": "GLACIER_1986",
                            "source_rect": [0.36, 0.62, 0.38, 0.36],
                            "min_detail_px": 150,
                            "rect_cm": [23.6, 4.0, 8.6, 9.4],
                            "crop_policy": "allow_detail_crop",
                            "caption": "局部 B：1986 年冰舌入海崩解前缘",
                            "caption_rect_cm": [23.6, 13.7, 8.6, 0.85],
                        },
                    ],
                    "speaker_notes": "第 3 页保持在同一哥伦比亚冰川专题内，结合 1986 全景定位放大中碛交汇带与冰舌崩解前缘。",
                },
                {
                    "slide_number": 4,
                    "layout_id": "L05",
                    "background_tier": "paper_neutral",
                    "slide_task": "evaluate_claim",
                    "reading_order": ["主标题", "左：5 断面流速同轴叠合曲线（0–100 m/d）", "右：主支峰值与读法边界"],
                    "comparison_group": {"id": "multi_series_pair", "kind": "multi_series", "indicator": "断面流速", "unit": "m/d", "axis_range": [0, 100]},
                    "kicker": "04 / 断面流速叠合（检验同步波动）",
                    "title": "叠合视图：5 条冰川断面同轴对照，识别 2005 年 88.5 m/d 峰值",
                    "takeaway": "叠合图便于快速判断各断面是否同步加速，但交叉区不易单独追踪某一条断面轨迹。",
                    "footer_left": "模拟断面流速数据（单位：m/d，纵轴锁定 0–100）；保留全部原始点与异常峰，未做平滑截断。",
                    "epistemic_tags": ["VERIFIED_DATA"],
                    "evidence_ids": ["E3"],
                    "data_check": [
                        {"label": "主支 B 异常峰值", "series": "主支中段 B", "value": "88.5", "numeric_value": 88.5, "unit": "m/d", "target_type": "multi_series"},
                        {"label": "东支 C 参照值", "series": "东支断面 C", "value": "47.5", "unit": "m/d", "target_type": "text"},
                    ],
                    "data_reconciliation": {"simulated": True},
                    "primary_visual": {
                        "type": "multi_series_overlay",
                        "spec": {
                            "top_label": "哥伦比亚冰川 5 断面模拟流速叠合（单位：m/d，纵轴锁定 0–100）",
                            "y_min": 0,
                            "y_max": 100,
                            "x_labels": raw_ms["x_labels"],
                            "series": raw_ms["series"],
                        },
                    },
                    "content": {
                        "kpi_value": "88.5 m/d",
                        "kpi_label": "主支中段 B 在 2005 年模拟峰值",
                        "lines": [
                            "• 其余断面未同步跳升（东支 C 为 47.5 m/d）。",
                            "• 曲线末端直标断面名称，免去反复查图例。",
                            "• 逐条追踪各断面趋势见下一页分面视图。",
                        ],
                    },
                    "speaker_notes": "第 4 页围绕同一哥伦比亚冰川退缩机制，以叠合图呈现 5 条模拟断面流速并保留 88.5 m/d 峰值。",
                },
                {
                    "slide_number": 5,
                    "layout_id": "L05",
                    "background_tier": "paper_neutral",
                    "slide_task": "compare_conditions",
                    "reading_order": ["主标题", "左：5 断面同轴分面高亮（保留灰线参照）", "右：单断面追踪结论"],
                    "comparison_group": {"id": "multi_series_pair", "kind": "multi_series", "indicator": "断面流速", "unit": "m/d", "axis_range": [0, 100]},
                    "continuity_exception": {"group_id": "multi_series_pair", "kind": "comparison", "reason": "同一批 5 断面原数据切换为分面降噪视图，保持完全一致的 0–100 m/d 纵轴与异常点。"},
                    "kicker": "05 / 断面流速分面降噪（单线追踪）",
                    "title": "分面视图：逐行突出单断面并保留背景参照，原值与轴范围不变",
                    "takeaway": "同一批原数据拆成同尺分面后，可无干扰追踪任一断面，同时保留它与其余 4 断面的相对位置。",
                    "footer_left": "同第 4 页模拟断面数据（单位：m/d，每行纵轴锁定 0–100）；浅灰底线为其余 4 条断面，峰值 88.5 m/d 完整保留。",
                    "epistemic_tags": ["VERIFIED_DATA"],
                    "evidence_ids": ["E3"],
                    "data_check": [
                        {"label": "主支 B 异常峰值", "series": "主支中段 B", "value": "88.5", "numeric_value": 88.5, "unit": "m/d", "target_type": "multi_series"},
                        {"label": "上游 D 末端值", "series": "上游冰源 D", "value": "52.0", "unit": "m/d", "target_type": "text"},
                    ],
                    "data_reconciliation": {"simulated": True},
                    "primary_visual": {
                        "type": "small_multiples",
                        "spec": {
                            "top_label": "同数据分面高亮（每行纵轴锁定 0–100 m/d，灰线为其余 4 断面）",
                            "y_min": 0,
                            "y_max": 100,
                            "x_labels": raw_ms["x_labels"],
                            "series": raw_ms["series"],
                        },
                    },
                    "content": {
                        "kpi_value": "5×",
                        "kpi_label": "同轴分面：单线可读且不丢相对位置",
                        "lines": [
                            "• 主支 B（橙线）2005 年冲高至 88.5 m/d 后回落。",
                            "• 上游冰源 D 由 58.0 平缓回落至 52.0 m/d。",
                            "• 保持原始断面身份、单位与 0–100 m/d 量程。",
                        ],
                    },
                    "speaker_notes": "第 5 页延续同一哥伦比亚冰川数据切换为分面降噪视图，结束整套 5 页连贯科研汇报。",
                },
            ],
        }
    }
    dump_yaml(out_dir / "deck_blueprint.yaml", blueprint)
    run_full_pipeline(out_dir, "Domain_02_Science_Evidence_5p.pptx", "Domain02")
    commit_dir_atomically(out_dir, EXAMPLES_DIR / "domain_02_science_evidence")


# ==============================================================================
# Domain 3: True Gallery & Poster Exhibition Deck (16:9 + 4:3 — ZERO report chrome!)
# ==============================================================================
def build_domain_03_art_exhibition(fixtures_dir: Path, stage_root: Path):
    out_dir = stage_root / "domain_03_art_exhibition"
    assets_dir = out_dir / "assets"
    assets_dir.mkdir(parents=True, exist_ok=True)
    for fn in ("A14_great_wave_kanagawa.jpg", "A02_new_york_twa.jpg"):
        shutil.copy2(fixtures_dir / fn, assets_dir / fn)

    h14 = sha256_file(assets_dir / "A14_great_wave_kanagawa.jpg")
    h02 = sha256_file(assets_dir / "A02_new_york_twa.jpg")

    brief = {
        "brief": {
            "mode": "custom",
            "meta": {
                "project_id": "domain_03_art_exhibition",
                "title": "富岳三十六景·神奈川冲浪里：入口海报、全貌与局部细读特展",
                "context_label": "美术馆策展海报与作品细读体系（无汇报式横线与橙色结论条）",
                "deck_type": "tech_briefing",
                "language": "zh",
                "audience": "展览观众与策展视觉评审",
                "duration_min": 5,
                "target_slides": {"min": 4, "max": 4},
            },
            "narrative": {
                "central_hook": "当展名与艺术品共同构成主画面时，如何抛弃汇报式标题横线，既让缩略图一眼可读展名与主体，又在放大细读时可返回原作位置？",
                "take_home_message": "以普鲁士蓝画廊海报开场，经全貌展签与双局部回溯细读，再以长展名窄屏海报检验语义断行与画幅边界保护。",
                "story_beats": [
                    "入口海报：普鲁士蓝展墙上巨幅展名与《神奈川冲浪里》构成统一视觉场",
                    "全貌赏析：无干扰纯画廊纸面展示整幅作品与浪腹远山关系",
                    "局部细读：小全貌定位 + 浪爪笔触与远山双局部回溯原作位置",
                    "长展名海报变体：深色展墙竖幅海报检验长中文展名语义折行与 4:3 窄屏",
                ],
            },
            "ground_truth_ledger": [
                {"id": "E1", "epistemic_tag": "VERIFIED_DATA", "claim": "葛饰北斋《富岳三十六景·神奈川冲浪里》（大都会艺术博物馆 Open Access, CC0），浪腹空隙框出远方富士山。", "source": "https://www.metmuseum.org/art/collection/search/45434"},
                {"id": "E2", "epistemic_tag": "VERIFIED_DATA", "claim": "David Klein《New York / Fly TWA》现代旅行海报（美国国会图书馆，无已知版权限制），街道透视收束向远端亮点。", "source": "https://www.loc.gov/resource/ds.06845/"},
            ],
            "user_assets": [
                {
                    "asset_id": "GREAT_WAVE",
                    "kind": "photo",
                    "path": "assets/A14_great_wave_kanagawa.jpg",
                    "usage_rule": "mandatory",
                    "purpose": "artwork",
                    "crop_policy": "preserve_full",
                    "allow_detail_crop": True,
                    "sha256": h14,
                    "source": "https://www.metmuseum.org/art/collection/search/45434",
                    "license": "Katsushika Hokusai, Met Museum Open Access (CC0)",
                    "protected_regions": [
                        {"label": "distant_fuji_and_wave_gap", "rect": [0.42, 0.24, 0.36, 0.52]},
                        {"label": "title_cartouche", "rect": [0.01, 0.05, 0.10, 0.28]},
                    ],
                    "focus_regions": [
                        {"label": "wave_claw_crest", "rect": [0.16, 0.12, 0.44, 0.42]},
                        {"label": "distant_fuji_focus", "rect": [0.46, 0.44, 0.36, 0.38]},
                    ],
                    "caption": "葛饰北斋《富岳三十六景·神奈川冲浪里》（CC0）",
                },
                {
                    "asset_id": "NY_POSTER",
                    "kind": "photo",
                    "path": "assets/A02_new_york_twa.jpg",
                    "usage_rule": "mandatory",
                    "purpose": "artwork",
                    "crop_policy": "preserve_full",
                    "allow_detail_crop": False,
                    "sha256": h02,
                    "source": "https://www.loc.gov/resource/ds.06845/",
                    "license": "David Klein / Library of Congress (Public Domain)",
                    "protected_regions": [{"label": "street_vanishing_glow", "rect": [0.32, 0.42, 0.36, 0.45]}],
                    "caption": "David Klein《New York》旅行海报原幅（竖幅完整留边）",
                },
            ],
            "content_requirements": {
                "required_outline": ["神奈川冲浪里", "浪腹空隙", "浪爪", "城市夜间海报"],
                "verbatim_phrases": ["浪腹空隙中的远山完整可辨"],
            },
            "acceptance_criteria": [
                {"id": "AC1", "rule": "总页数严格为 4 页", "check_type": "auto", "check": "slide_count", "expected": 4},
                {"id": "AC2", "rule": "参展藏品原幅完整嵌入无变形", "check_type": "auto", "check": "required_assets", "expected": ["GREAT_WAVE", "NY_POSTER"]},
                {"id": "AC3", "rule": "依次覆盖入口海报、全貌赏析、局部细读与长展名海报变体", "check_type": "auto", "check": "outline_order", "expected": ["神奈川冲浪里", "浪腹空隙", "浪爪", "城市夜间海报"]},
                {"id": "AC4", "rule": "远山保护观察语完整保留", "check_type": "auto", "check": "verbatim"},
            ],
            "red_lines": ["展名与作品共同构成画廊主画面，不使用汇报式灰横线与橙色结论条", "绝不遮挡浪腹远山与左题签"],
        }
    }
    dump_yaml(out_dir / "brief.yaml", brief)

    def make_gallery_blueprint(canvas_cm: list[float], narrow: bool = False) -> dict:
        if not narrow:
            # 16:9 (33.867 x 19.05 cm)
            s1_title = [1.8, 2.5, 11.4, 5.2]
            s1_placard = [1.8, 9.2, 11.2, 5.8]
            s1_img = [13.8, 1.8, 18.4, 14.8]
            s1_cap = [13.8, 16.7, 18.4, 0.7]

            s2_img = [1.6, 1.6, 21.8, 15.0]
            s2_cap = [1.6, 16.8, 21.8, 0.7]
            s2_title = [24.2, 2.4, 8.2, 3.2]
            s2_note = [24.2, 6.2, 8.2, 9.6]

            s3_title = [1.8, 1.2, 30.2, 1.6]
            s3_ref = [1.8, 3.4, 9.0, 6.4]
            s3_ref_cap = [1.8, 10.0, 9.0, 0.9]
            s3_note = [1.8, 11.4, 9.0, 5.2]
            s3_det1 = [11.6, 4.4, 10.0, 7.6]
            s3_det1_cap = [11.6, 12.3, 10.0, 0.9]
            s3_det2 = [22.4, 4.4, 9.8, 7.6]
            s3_det2_cap = [22.4, 12.3, 9.8, 0.9]

            s4_img = [2.2, 1.4, 10.6, 14.6]
            s4_cap = [2.2, 16.2, 10.6, 0.7]
            s4_title = [14.0, 3.0, 18.2, 4.2]
            s4_placard = [14.0, 8.2, 18.0, 7.6]
        else:
            # 4:3 Narrow Screen (25.4 x 19.05 cm)
            s1_title = [1.4, 2.2, 8.4, 4.8]
            s1_placard = [1.4, 8.2, 8.4, 6.6]
            s1_img = [10.4, 2.2, 13.8, 13.6]
            s1_cap = [10.4, 16.0, 13.8, 0.8]

            s2_img = [1.4, 1.6, 14.8, 13.4]
            s2_cap = [1.4, 15.2, 14.8, 0.8]
            s2_title = [16.8, 2.0, 7.6, 3.4]
            s2_note = [16.8, 5.8, 7.6, 10.2]

            s3_title = [1.4, 1.0, 22.6, 1.8]
            s3_ref = [1.4, 3.2, 6.8, 5.2]
            s3_ref_cap = [1.4, 8.6, 6.8, 1.0]
            s3_note = [1.4, 10.0, 6.8, 6.4]
            s3_det1 = [8.8, 4.4, 7.4, 6.0]
            s3_det1_cap = [8.8, 10.8, 7.4, 1.1]
            s3_det2 = [16.8, 4.4, 7.4, 6.0]
            s3_det2_cap = [16.8, 10.8, 7.4, 1.1]

            s4_img = [1.6, 1.4, 8.2, 14.2]
            s4_cap = [1.6, 15.8, 8.2, 0.8]
            s4_title = [10.4, 2.4, 14.0, 4.8]
            s4_placard = [10.4, 8.2, 14.0, 7.6]

        return {
            "blueprint": {
                "deck_meta": {
                    "mode": "custom",
                    "title": "富岳三十六景·神奈川冲浪里：入口海报、全貌与局部细读特展",
                    "language": "zh",
                    "theme_id": "editorial_sci_v1",
                    "total_slides": 4,
                    "canvas_cm": canvas_cm,
                    "allow_custom_opening": True,
                    "allow_custom_closing": True,
                },
                "style_table": {
                    "画展标": {"pt": 28 if narrow else 32, "bold": True, "color": "#1E3040"},
                    "深展标": {"pt": 24 if narrow else 30, "bold": True, "color": "#F5F1E8"},
                    "展金": {"pt": 14, "bold": True, "color": "#C9A86A"},
                    "深文": {"pt": 14.5 if narrow else 15.5, "bold": False, "color": "#DCE4EA"},
                    "展文": {"pt": 14.0 if narrow else 15.0, "bold": False, "color": "#26333D"},
                },
                "slides": [
                    # Slide 1: Prussian-Blue Exhibition Entrance Poster (NO report header, NO orange bar!)
                    {
                        "slide_number": 1,
                        "layout_id": "L01",
                        "background_tier": "dark_neutral",
                        "background_hex": "#101A24",
                        "hide_footer_rule": True,
                        "slide_task": "contextualize_scene",
                        "reading_order": ["巨幅象牙白展名", "整幅《神奈川冲浪里》主体", "策展场馆与藏品信息"],
                        "title": "富岳三十六景\n神奈川冲浪里",
                        "title_zone_cm": s1_title,
                        "title_on_dark": True,
                        "footer_left": "葛饰北斋（约 1830–32） | 大都会艺术博物馆开放藏品特展（CC0）",
                        "epistemic_tags": ["VERIFIED_DATA"],
                        "evidence_ids": ["E1"],
                        "visuals": [
                            {
                                "asset_id": "GREAT_WAVE",
                                "object_id": "poster_wave_hero",
                                "rect_cm": s1_img,
                                "crop_policy": "preserve_full",
                                "caption": "原幅完整入墙，浪腹远山与左题签无任何遮挡",
                                "caption_rect_cm": s1_cap,
                            }
                        ],
                        "text_rows": [
                            {
                                "id": "poster_placard",
                                "style": "深文",
                                "rect_cm": s1_placard,
                                "text": "木版浮世绘空间结构特展\n\n深靛普鲁士蓝取自原作波涛色阶，展名与浪峰同处一个画廊视场。\n\n展期：2026 秋季\n展厅：东翼二层版画厅",
                            }
                        ],
                        "speaker_notes": "第 1 页为展览入口海报，采用取自原作普鲁士蓝的深色展墙，完全摒弃汇报式灰横线与橙色结论条，使巨幅展名与《神奈川冲浪里》共同构成主画面。",
                    },
                    # Slide 2: Pure Gallery Full-Artwork Wall-Label Spread (NO report chrome!)
                    {
                        "slide_number": 2,
                        "layout_id": "L04",
                        "background_tier": "paper_neutral",
                        "hide_footer_rule": True,
                        "slide_task": "contextualize_scene",
                        "reading_order": ["大画幅作品原貌", "浪腹空隙中的远山", "右侧美术馆展签"],
                        "title": "画幅全貌：\n浪腹空隙中的远山",
                        "title_zone_cm": s2_title,
                        "title_pt": 24 if narrow else 26,
                        "footer_left": "作品全貌：葛饰北斋《富岳三十六景·神奈川冲浪里》 | 纸本木版多色套印 | 大都会艺术博物馆 CC0",
                        "epistemic_tags": ["VERIFIED_DATA"],
                        "evidence_ids": ["E1"],
                        "visuals": [
                            {
                                "asset_id": "GREAT_WAVE",
                                "object_id": "gallery_full_wave",
                                "rect_cm": s2_img,
                                "crop_policy": "preserve_full",
                                "caption": "整幅原比例呈展（保护左侧落款题签与浪腹远山空隙）",
                                "caption_rect_cm": s2_cap,
                            }
                        ],
                        "text_rows": [
                            {
                                "id": "wall_label",
                                "style": "展文",
                                "rect_cm": s2_note,
                                "text": "展签导览\n\n• 从左上浪爪沿弧线向下，浪腹空隙中的远山完整可辨。\n\n• 看似低纹理的天空正是远近尺度与视线入口，绝不可借留白压字。\n\n• 标题与解说退至右侧展墙，保持原作完整边界。",
                            }
                        ],
                        "speaker_notes": "第 2 页以大画幅展示全貌，右侧克制展签说明浪腹远山留白为何属于语义保护区。",
                    },
                    # Slide 3: Close Reading + Return-to-Whole Key Map (NO report chrome!)
                    {
                        "slide_number": 3,
                        "layout_id": "L02",
                        "background_tier": "paper_neutral",
                        "hide_footer_rule": True,
                        "slide_task": "inspect_object",
                        "reading_order": ["左小图：全貌出处定位", "中大图：浪爪飞沫笔触", "右大图：远山与木舟尺度"],
                        "title": "局部细读：浪爪飞沫与浪腹远山（均返回左图原作位置）",
                        "title_zone_cm": s3_title,
                        "footer_left": "细读出处：中、右两幅局部均源自左侧同一《神奈川冲浪里》原版（大都会艺术博物馆 CC0）。",
                        "epistemic_tags": ["VERIFIED_DATA"],
                        "evidence_ids": ["E1"],
                        "visuals": [
                            {
                                "asset_id": "GREAT_WAVE",
                                "object_id": "wave_locator",
                                "rect_cm": s3_ref,
                                "crop_policy": "preserve_full",
                                "caption": "原作全貌定位图",
                                "caption_rect_cm": s3_ref_cap,
                            },
                            {
                                "asset_id": "GREAT_WAVE",
                                "object_id": "wave_claw_detail",
                                "derived_from_asset_id": "GREAT_WAVE",
                                "source_rect": [0.16, 0.12, 0.44, 0.42],
                                "min_detail_px": 180,
                                "rect_cm": s3_det1,
                                "crop_policy": "allow_detail_crop",
                                "caption": "局部一：左上方浪爪飞沫与普鲁士蓝层次",
                                "caption_rect_cm": s3_det1_cap,
                            },
                            {
                                "asset_id": "GREAT_WAVE",
                                "object_id": "fuji_boats_detail",
                                "derived_from_asset_id": "GREAT_WAVE",
                                "source_rect": [0.46, 0.44, 0.36, 0.38],
                                "min_detail_px": 150,
                                "rect_cm": s3_det2,
                                "crop_policy": "allow_detail_crop",
                                "caption": "局部二：中右方远山剪影与穿浪木舟",
                                "caption_rect_cm": s3_det2_cap,
                            },
                        ],
                        "text_rows": [
                            {
                                "id": "close_read_note",
                                "style": "展文",
                                "rect_cm": s3_note,
                                "text": "细读路径\n\n先由左图锁定位置，再对比近景浪爪张力与远景富士山的沉静三角。",
                            }
                        ],
                        "speaker_notes": "第 3 页在左侧保留全貌缩图，右侧并置浪爪与远山双局部，确保细读时随时可返回原作位置。",
                    },
                    # Slide 4: Long Chinese Exhibition Title Poster Variant (Dark Gallery, 16:9 & 4:3!)
                    {
                        "slide_number": 4,
                        "layout_id": "L04",
                        "background_tier": "dark_neutral",
                        "background_hex": "#11161B",
                        "hide_footer_rule": True,
                        "slide_task": "evaluate_claim",
                        "reading_order": ["左：竖幅城市夜景海报原边", "右：长中文展名语义折行", "展期地点铭牌"],
                        "title": (
                            "二十世纪现代都市视觉史特展：\n城市夜间海报中的纵深透视\n与灯光秩序"
                            if narrow
                            else "二十世纪现代都市视觉史特展：\n城市夜间海报中的纵深透视与灯光秩序"
                        ),
                        "title_zone_cm": s4_title,
                        "title_pt": 24,
                        "title_on_dark": True,
                        "footer_left": "延伸单元海报：David Klein《New York》（美国国会图书馆） | 16:9 与 4:3 双屏比例均保持整幅留边。",
                        "epistemic_tags": ["VERIFIED_DATA"],
                        "evidence_ids": ["E2"],
                        "visuals": [
                            {
                                "asset_id": "NY_POSTER",
                                "object_id": "ny_gallery_poster",
                                "rect_cm": s4_img,
                                "crop_policy": "preserve_full",
                                "caption": "竖幅原幅完整留边（街道尽头亮点零遮挡）",
                                "caption_rect_cm": s4_cap,
                            }
                        ],
                        "text_rows": [
                            {
                                "id": "ny_placard",
                                "style": "深文",
                                "rect_cm": s4_placard,
                                "text": "延伸单元 · 都市平面设计\n\n• 两侧色块招牌向远端亮光收拢，底部车辆标定尺度。\n• 长中文展名于冒号处语义折行，兼顾宽屏与 4:3 投影。\n\n展期：2026 年秋季  |  北区二层特展厅",
                            }
                        ],
                        "speaker_notes": "第 4 页同样采用无汇报横线的深色画廊海报语言，验证竖幅艺术海报与长中文展名在 16:9 和 4:3 下的语义折行与边界保护。",
                    },
                ],
            }
        }

    dump_yaml(out_dir / "deck_blueprint.yaml", make_gallery_blueprint([33.867, 19.05], narrow=False))
    dump_yaml(out_dir / "deck_blueprint_4x3.yaml", make_gallery_blueprint([25.4, 19.05], narrow=True))

    run_full_pipeline(out_dir, "Domain_03_Art_Exhibition_16x9_4p.pptx", "Domain03-16x9", blueprint_name="deck_blueprint.yaml", preview_subdir="preview", qa_name="qa_report.md")
    run_full_pipeline(out_dir, "Domain_03_Art_Exhibition_4x3_4p.pptx", "Domain03-4x3", blueprint_name="deck_blueprint_4x3.yaml", preview_subdir="preview_4x3", qa_name="qa_report_4x3.md")
    commit_dir_atomically(out_dir, EXAMPLES_DIR / "domain_03_art_exhibition")


# ==============================================================================
# Portrait First-Pass Regression Sample (Honest Catalog Regression Baseline — NOT independent T6!)
# ==============================================================================
def build_domain_04_portrait_regression(fixtures_dir: Path, stage_root: Path):
    out_dir = stage_root / "domain_04_unseen_material_t6"
    assets_dir = out_dir / "assets"
    assets_dir.mkdir(parents=True, exist_ok=True)
    shutil.copy2(fixtures_dir / "B18_gameboy_original.jpg", assets_dir / "B18_gameboy_original.jpg")
    h18 = sha256_file(assets_dir / "B18_gameboy_original.jpg")

    brief = {
        "brief": {
            "mode": "custom",
            "meta": {
                "project_id": "domain_04_portrait_regression",
                "title": "掌机交互布局常规回归首次直出样稿",
                "context_label": "竖版产品常规回归基准（保留常规入口直出成件；独立新题材 T6 待评审者另行提供）",
                "deck_type": "tech_briefing",
                "language": "zh",
                "audience": "交互设计师",
                "duration_min": 3,
                "target_slides": {"min": 3, "max": 3},
            },
            "narrative": {
                "central_hook": "面对竖版掌机原图，常规入口首次直出能否自动保持整机上下比例并完成按键区定位？",
                "take_home_message": "本样例作为图录既有素材的常规回归基线；真正的独立陌生题材 T6 将在评审者提供新材料后通过标准入口另行运行记录。",
                "story_beats": ["整机竖幅形态与双手握持分区", "下半区十字键与功能键局部检视", "回归记录与尺度边界"],
            },
            "ground_truth_ledger": [
                {"id": "E1", "epistemic_tag": "VERIFIED_DATA", "claim": "Nintendo Game Boy (DMG-01) 正面实物照片（Evan-Amos, Wikimedia Commons, Public Domain）。", "source": "https://commons.wikimedia.org/wiki/File:Game-Boy-Original.jpg"},
            ],
            "user_assets": [
                {
                    "asset_id": "GAMEBOY",
                    "kind": "photo",
                    "path": "assets/B18_gameboy_original.jpg",
                    "usage_rule": "mandatory",
                    "purpose": "detail_source",
                    "crop_policy": "preserve_full",
                    "allow_detail_crop": True,
                    "sha256": h18,
                    "source": "https://commons.wikimedia.org/wiki/File:Game-Boy-Original.jpg",
                    "license": "Evan-Amos (Public Domain / CC0)",
                    "focus_regions": [{"label": "dpad_and_ab", "rect": [0.06, 0.56, 0.88, 0.36], "caption": "下半握持区：左十字键、右 A/B 键与中下选择/开始键", "min_detail_px": 140}],
                    "caption": "初代掌机正面实物（竖版原图，Evan-Amos, CC0）",
                }
            ],
            "content_requirements": {"required_outline": ["整机", "按键区", "小结"], "verbatim_phrases": []},
            "acceptance_criteria": [
                {"id": "AC1", "rule": "总页数严格为 3 页", "check_type": "auto", "check": "slide_count", "expected": 3},
                {"id": "AC2", "rule": "竖版原图完整保留无裁切变形", "check_type": "auto", "check": "required_assets", "expected": ["GAMEBOY"]},
            ],
            "red_lines": ["不新增样例专属代码，诚实标注为常规回归基准而非独立未知题材"],
        }
    }
    dump_yaml(out_dir / "brief.yaml", brief)

    blueprint = {
        "blueprint": {
            "deck_meta": {
                "mode": "custom",
                "title": "掌机交互布局常规回归首次直出样稿",
                "language": "zh",
                "theme_id": "editorial_sci_v1",
                "total_slides": 3,
                "canvas_cm": [33.867, 19.05],
                "allow_custom_opening": True,
                "allow_custom_closing": True,
            },
            "slides": [
                {
                    "slide_number": 1,
                    "layout_id": "L04",
                    "background_tier": "paper_neutral",
                    "slide_task": "contextualize_scene",
                    "reading_order": ["竖版整机轮廓", "上屏下键分区", "右栏交互要点"],
                    "continuity_exception": {"group_id": "gb_reg_pair", "kind": "progression", "reason": "由整机布局切入按键区细看。"},
                    "kicker": "01 / 整机比例与握持分区",
                    "title": "初代掌机整机布局：上屏下键自然划分视觉与操作区",
                    "takeaway": "竖版机身保留整机比例，避免仅裁按钮而丢失双手位置。",
                    "footer_left": "实物照片：Evan-Amos (Wikimedia Commons, CC0) | 常规入口首次直出成件（回归基准）。",
                    "epistemic_tags": ["VERIFIED_DATA"],
                    "evidence_ids": ["E1"],
                    "primary_visual": {"type": "user_asset", "asset_id": "GAMEBOY", "crop_policy": "preserve_full", "caption": "整机正面竖图（保留完整机身比例与右下扬声器开槽）"},
                    "content": {
                        "heading": "整机分区观察",
                        "bullets": [
                            "• 上半部深灰边框界定显示窗与指示灯。",
                            "• 下半部左十字键与右 A/B 键对称排布。",
                            "• 无实物尺，仅说明分区不估算尺寸。",
                        ],
                    },
                    "speaker_notes": "第 1 页使用常规入口自动适配竖版原图（AR=0.62 -> 左栏自动缩至 40%）。",
                },
                {
                    "slide_number": 2,
                    "layout_id": "L04",
                    "background_tier": "paper_neutral",
                    "slide_task": "inspect_object",
                    "reading_order": ["整机定位", "下半按键区局部", "操作说明"],
                    "continuity_exception": {"group_id": "gb_reg_pair", "kind": "progression", "reason": "由整机布局切入按键区细看。"},
                    "kicker": "02 / 按键区局部检视",
                    "title": "按键区交互细节：整机定位同步放大双手操作热区",
                    "takeaway": "左侧整机红框锁定下半区，右侧自动放大十字键与 A/B 键间距。",
                    "footer_left": "局部取自第 1 页同一原图（Evan-Amos, CC0）；常规入口首次自动成件。",
                    "epistemic_tags": ["VERIFIED_DATA"],
                    "evidence_ids": ["E1"],
                    "primary_visual": {"type": "user_asset", "asset_id": "GAMEBOY", "crop_policy": "preserve_full", "caption": "下半握持区：十字键、A/B 键与斜置功能键"},
                    "content": {
                        "heading": "键位间距要点",
                        "bullets": [
                            "• 黑十字键与紫红 A/B 键靠色差区分。",
                            "• SELECT/START 斜置居中，减少误触。",
                            "• 右下斜向格栅为扬声器发声区。",
                        ],
                    },
                    "speaker_notes": "第 2 页仅切换 slide_task 为 inspect_object，检验通用任务驱动构图对竖版原图的自动表现。",
                },
                {
                    "slide_number": 3,
                    "layout_id": "L13",
                    "background_tier": "paper_neutral",
                    "slide_task": "evaluate_claim",
                    "title": "常规回归小结",
                    "footer_left": "竖版产品首次直出回归记录（独立未知题材待评审者另行提供）",
                    "epistemic_tags": ["VERIFIED_DATA"],
                    "evidence_ids": ["E1"],
                    "content": {
                        "meta_lines": [
                            "本文件保留常规入口未经特调的首次直出结果，作为竖版产品常规回归样本",
                            "整机竖版自适应与整机→按键区任务切换均由通用规则驱动",
                            "独立新题材验证待评审者提供开发未见素材后另行运行记录",
                        ],
                        "references": ["[1] Evan-Amos, Game-Boy-Original.jpg, Wikimedia Commons (CC0 / Public Domain)."],
                    },
                    "speaker_notes": "第 3 页作为竖版产品常规回归收尾。",
                },
            ],
        }
    }
    dump_yaml(out_dir / "deck_blueprint.yaml", blueprint)
    run_full_pipeline(out_dir, "T6_Unseen_GameBoy_FirstPass_3p.pptx", "Domain04-Reg")
    commit_dir_atomically(out_dir, EXAMPLES_DIR / "domain_04_unseen_material_t6")


# ==============================================================================
# Standalone S04 Fluorescence Fixture Deck (for 研测 2 adversarial verification)
# ==============================================================================
def build_s04_fluorescence_fixture(fixtures_dir: Path, stage_root: Path):
    out_dir = stage_root / "s04_fluorescence_case"
    assets_dir = out_dir / "assets"
    assets_dir.mkdir(parents=True, exist_ok=True)
    shutil.copy2(fixtures_dir / "S04_dsx_fluorescence.jpg", assets_dir / "S04_dsx_fluorescence.jpg")
    h_s04 = sha256_file(assets_dir / "S04_dsx_fluorescence.jpg")

    brief = {
        "brief": {
            "mode": "custom",
            "meta": {
                "project_id": "s04_fluorescence_fixture",
                "title": "显微荧光分通道与合成局部测试件",
                "context_label": "单页显微功能测试件（专供 研测 2 对抗验证）",
                "deck_type": "paper_talk",
                "language": "zh",
                "audience": "自动化验证",
                "duration_min": 2,
                "target_slides": {"min": 3, "max": 3},
            },
            "narrative": {
                "central_hook": "检验荧光整板与单通道/合成局部在互换裁切、换错源图、隐藏与离画布时的防线。",
                "take_home_message": "保留面板字母、通道标识与比例尺。",
                "story_beats": ["封面", "全板与双局部对照", "结束"],
            },
            "ground_truth_ledger": [
                {"id": "E1", "epistemic_tag": "VERIFIED_DATA", "claim": "Robinett et al., PLOS Biology 2010 (CC BY 4.0) 多通道荧光面板。", "source": "https://doi.org/10.1371/journal.pbio.1000365.g002"},
            ],
            "user_assets": [
                {
                    "asset_id": "FLUO_S04",
                    "kind": "figure",
                    "path": "assets/S04_dsx_fluorescence.jpg",
                    "usage_rule": "mandatory",
                    "purpose": "detail_source",
                    "crop_policy": "preserve_full",
                    "allow_detail_crop": True,
                    "sha256": h_s04,
                    "source": "https://doi.org/10.1371/journal.pbio.1000365.g002",
                    "license": "Robinett et al., PLOS Biology 2010 (CC BY 4.0)",
                    "protected_regions": [{"label": "eiv_scale_bar", "rect": [0.82, 0.92, 0.16, 0.06]}],
                    "caption": "果蝇 dsx 免疫荧光多通道面板（CC BY 4.0）",
                }
            ],
            "content_requirements": {"required_outline": [], "verbatim_phrases": []},
            "acceptance_criteria": [
                {"id": "AC1", "rule": "共 3 页", "check_type": "auto", "check": "slide_count", "expected": 3},
                {"id": "AC2", "rule": "荧光整图无变形嵌入", "check_type": "auto", "check": "required_assets", "expected": ["FLUO_S04"]},
            ],
            "red_lines": ["保留比例尺与面板编号"],
        }
    }
    dump_yaml(out_dir / "brief.yaml", brief)

    blueprint = {
        "blueprint": {
            "deck_meta": {"mode": "custom", "title": "显微荧光分通道测试件", "language": "zh", "theme_id": "editorial_sci_v1", "total_slides": 3, "canvas_cm": [33.867, 19.05]},
            "slides": [
                {"slide_number": 1, "layout_id": "L01", "background_tier": "paper_neutral", "title": "显微荧光分通道测试件", "epistemic_tags": ["VERIFIED_DATA"], "evidence_ids": ["E1"], "content": {"subtitle": "单页显微局部溯源与对抗验证专用夹具"}, "speaker_notes": "封面。"},
                {
                    "slide_number": 2,
                    "layout_id": "L04",
                    "background_tier": "paper_neutral",
                    "slide_task": "inspect_object",
                    "title": "分通道与合成对照：保留面板字母与比例尺",
                    "takeaway": "右两处局部均源自左侧同一整板，保留面板字母与标尺。",
                    "footer_left": "Robinett et al., PLOS Biology 2010 (CC BY 4.0)；荧光假彩编码非肉眼颜色。",
                    "epistemic_tags": ["VERIFIED_DATA"],
                    "evidence_ids": ["E1"],
                    "visuals": [
                        {"asset_id": "FLUO_S04", "object_id": "fluo_whole", "rect_cm": [1.8, 4.0, 12.6, 9.8], "crop_policy": "preserve_full", "caption": "原始全板 A–Eiv", "caption_rect_cm": [1.8, 14.0, 12.6, 0.75]},
                        {"asset_id": "FLUO_S04", "object_id": "panel_eii", "derived_from_asset_id": "FLUO_S04", "source_rect": [0.01, 0.66, 0.33, 0.33], "min_detail_px": 150, "rect_cm": [15.4, 4.0, 7.8, 9.4], "crop_policy": "allow_detail_crop", "caption": "局部 Eii：dsx 单通道", "caption_rect_cm": [15.4, 13.8, 7.8, 0.8]},
                        {"asset_id": "FLUO_S04", "object_id": "panel_eiv", "derived_from_asset_id": "FLUO_S04", "source_rect": [0.66, 0.66, 0.33, 0.33], "min_detail_px": 150, "rect_cm": [24.2, 4.0, 7.8, 9.4], "crop_policy": "allow_detail_crop", "caption": "局部 Eiv：多通道合成与标尺", "caption_rect_cm": [24.2, 13.8, 7.8, 0.8]},
                    ],
                    "speaker_notes": "单页显微局部对照。",
                },
                {"slide_number": 3, "layout_id": "L13", "background_tier": "paper_neutral", "title": "测试夹具结束", "footer_left": "单页显微夹具", "epistemic_tags": ["VERIFIED_DATA"], "evidence_ids": ["E1"], "content": {"meta_lines": ["仅用于自动化对抗验证"]}, "speaker_notes": "结束。"},
            ],
        }
    }
    dump_yaml(out_dir / "deck_blueprint.yaml", blueprint)
    run_full_pipeline(out_dir, "S04_Fluorescence_Fixture_3p.pptx", "Fixture-S04")
    commit_dir_atomically(out_dir, FIXTURES_OUT / "s04_fluorescence_case")


def main() -> int:
    parser = argparse.ArgumentParser(description="Build cohesive 3-domain showcases (Business/Science/Gallery Art) + S04 fixture.")
    parser.add_argument("--assets-dir", type=Path, default=None, help="Fixture assets directory (default: tests/fixtures/assets)")
    args = parser.parse_args()
    fixtures_dir = resolve_fixtures_dir(args.assets_dir)

    with tempfile.TemporaryDirectory(prefix="ppt_3domain_stage_") as td:
        stage_root = Path(td)
        build_domain_01_business_product(fixtures_dir, stage_root)
        build_domain_02_science_evidence(fixtures_dir, stage_root)
        build_domain_03_art_exhibition(fixtures_dir, stage_root)
        build_domain_04_portrait_regression(fixtures_dir, stage_root)
        build_s04_fluorescence_fixture(fixtures_dir, stage_root)

    print("\n[DONE] All cohesive 3-domain showcases + Gallery Art (16:9 & 4:3) + S04 fixture built cleanly.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
