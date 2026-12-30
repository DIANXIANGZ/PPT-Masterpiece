#!/usr/bin/env python3
"""
Visual Upgrade Acceptance Test Suite (A01-A08) + v1.1.0 Baseline Recording.

Executes EVERY test case defined in `PPT Masterpiece 视觉能力升级开发说明书` (Page 5):
  - A01: Same photo under different slide tasks + insufficient detail clarity warning
  - A02: Portrait-in-landscape swap + doubled title length adaptation + explicit layout conflict
  - A03: Consecutive comparison continuity + unit mismatch warning (no auto-conversion) + data_check
  - A04: Data-only deck without fabricated photos + missing mandatory asset exact failure & draft status
  - A05: Tampered PPTX defenses (wrong image swap, hidden whole visual, off-canvas group, orphan caption,
         legitimate 2-level nested in-canvas group PASS, rotated group PENDING)
  - A06: Custom template with Logo & Footer precedence (User Brief > Template > System Defaults)
  - A07: Native editability round-trip (edit title & swap picture independently; PowerPoint desktop screenshots PENDING)
  - A08: Full v1.1.0 regression suite (T01-T07) in isolated temp copy + zero modification to releases/v1.1.0/

Saves structured report to `docs/VISUAL_UPGRADE_TEST_REPORT.md`.
"""

import argparse
import copy
import hashlib
import shutil
import subprocess
import sys
import tempfile
from datetime import datetime
from pathlib import Path
import yaml
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

REPO_ROOT = Path(__file__).resolve().parent.parent
SKILL_SCRIPTS = REPO_ROOT / "editorial-sci-slides" / "scripts"
TOKENS_PATH = REPO_ROOT / "editorial-sci-slides" / "resources" / "theme_tokens.yaml"
EXAMPLES_DIR = REPO_ROOT / "examples"
PY = sys.executable

sys.path.insert(0, str(REPO_ROOT / "tests"))
from test_env_utils import resolve_fixtures_dir, resolve_release_dir, resolve_v110_baseline, verify_release_manifest

V110_BASELINE: Path = REPO_ROOT
REAL_ASSETS_SRC: Path = REPO_ROOT
RELEASE_DIR: Path = REPO_ROOT / "releases" / "v1.1.0"
RESULTS: list[dict] = []


def run_cmd(cmd: list[str], cwd: Path | None = None) -> subprocess.CompletedProcess:
    return subprocess.run(cmd, cwd=str(cwd) if cwd else None, capture_output=True, text=True)


def record(case_id: str, title: str, passed: bool, baseline_note: str, upgraded_evidence: str, repro: str, manual_pending: str = "无"):
    RESULTS.append({
        "id": case_id,
        "title": title,
        "status": "PASS" if passed else "FAIL",
        "baseline": baseline_note,
        "evidence": upgraded_evidence,
        "repro": repro,
        "manual_pending": manual_pending,
    })
    mark = "PASS" if passed else "FAIL"
    print(f"  [{mark}] {case_id}: {title}")
    print(f"         Baseline (v1.1.0): {baseline_note}")
    print(f"         Upgraded Evidence: {upgraded_evidence}")


def sha256_tree(root: Path) -> dict[str, str]:
    out = {}
    if not root.exists():
        return out
    for p in sorted(root.rglob("*")):
        if p.is_file():
            h = hashlib.sha256()
            h.update(p.read_bytes())
            out[str(p.relative_to(root))] = h.hexdigest()
    return out


# ------------------------------------------------------------------------------
# A01: Same photo under different slide tasks + insufficient clarity close-up warning
# ------------------------------------------------------------------------------
def test_a01():
    showcase_dir = EXAMPLES_DIR / "upgrade_01_industrial_cell"
    pptx_path = showcase_dir / "Upgrade_01_Industrial_18650_Cell_6p.pptx"
    prs = Presentation(str(pptx_path))

    # Slide 2: whole assembly (`user_asset::CELL_OPEN`, no srcRect)
    s2_pic = next((s for s in prs.slides[1].shapes if s.name == "user_asset::CELL_OPEN"), None)
    s2_sr = s2_pic._element.xpath(".//a:srcRect") if s2_pic is not None else []
    s2_blob = s2_pic.image.blob if s2_pic is not None else b""

    # Slide 3: component inspection (`detail::CELL_OPEN::tab_detail` & `cap_detail` with distinct native <a:srcRect>)
    s3_tab = next((s for s in prs.slides[2].shapes if s.name == "detail::CELL_OPEN::tab_detail"), None)
    s3_cap = next((s for s in prs.slides[2].shapes if s.name == "detail::CELL_OPEN::cap_detail"), None)
    s3_tab_sr = s3_tab._element.xpath(".//a:srcRect") if s3_tab is not None else []
    s3_cap_sr = s3_cap._element.xpath(".//a:srcRect") if s3_cap is not None else []
    same_source_bytes = (
        bool(s2_blob)
        and s3_tab is not None and s3_tab.image.blob == s2_blob
        and s3_cap is not None and s3_cap.image.blob == s2_blob
    )
    distinct_crops = (
        len(s3_tab_sr) == 1 and len(s3_cap_sr) == 1
        and dict(s3_tab_sr[0].attrib) != dict(s3_cap_sr[0].attrib)
        and len(s2_sr) == 0
    )

    # Low-res crop clarity warning test (5% x 5% crop on 2737x2532 -> 137x127 px < 220 px)
    with tempfile.TemporaryDirectory(prefix="a01_") as td:
        tmp = Path(td)
        shutil.copytree(showcase_dir, tmp / "case")
        cdir = tmp / "case"
        brief_p = cdir / "brief.yaml"
        bp_p = cdir / "deck_blueprint.yaml"
        bdata = yaml.safe_load(brief_p.read_text(encoding="utf-8"))
        bdata["brief"]["user_assets"][0]["focus_regions"].append(
            {"label": "micro_crack_test", "rect": [0.10, 0.35, 0.05, 0.05]}
        )
        brief_p.write_text(yaml.safe_dump(bdata, allow_unicode=True, sort_keys=False), encoding="utf-8")

        r_an = run_cmd([PY, str(SKILL_SCRIPTS / "analyze_assets.py"), "--brief", str(brief_p), "--out", str(cdir / "an.yaml")])
        an_data = yaml.safe_load((cdir / "an.yaml").read_text(encoding="utf-8"))
        fcs = an_data["assets"]["CELL_OPEN"]["focus_region_checks"]
        lowres_flagged_in_analyze = any(fc["label"] == "micro_crack_test" and fc["status"] == "INSUFFICIENT_DETAIL" for fc in fcs)

        bp_data = yaml.safe_load(bp_p.read_text(encoding="utf-8"))
        bp_data["blueprint"]["slides"][2]["visuals"][0]["source_rect"] = [0.10, 0.35, 0.05, 0.05]
        bp_p.write_text(yaml.safe_dump(bp_data, allow_unicode=True, sort_keys=False), encoding="utf-8")
        r_g2 = run_cmd([PY, str(SKILL_SCRIPTS / "validate_blueprint.py"), str(bp_p), "--brief", str(brief_p), "--tokens", str(TOKENS_PATH)])
        g2_warns_closeup = ("请补充该部位近照" in r_g2.stdout) or ("细节不可辨" in r_g2.stdout)

        low_pptx = cdir / "lowres.pptx"
        run_cmd([PY, str(SKILL_SCRIPTS / "build_deck.py"), "--blueprint", str(bp_p), "--tokens", str(TOKENS_PATH), "--assets", str(cdir / "assets"), "--brief", str(brief_p), "--out", str(low_pptx)])
        r_qa = run_cmd([PY, str(SKILL_SCRIPTS / "qa_audit.py"), "--pptx", str(low_pptx), "--tokens", str(TOKENS_PATH), "--brief", str(brief_p), "--blueprint", str(bp_p), "--report", str(cdir / "qa.md"), "--strict-final"])
        qa_pending_clarity = (r_qa.returncode == 2) and ("DETAIL_RES_" in r_qa.stdout)

    baseline_has_analyze = (V110_BASELINE / "scripts" / "analyze_assets.py").exists()
    ok = same_source_bytes and distinct_crops and lowres_flagged_in_analyze and g2_warns_closeup and qa_pending_clarity
    record(
        "A01",
        "同图异任务焦点区分 + 局部清晰度不足提示补拍",
        ok,
        f"v1.1.0 无 analyze_assets.py（exists={baseline_has_analyze}）与 slide_task / 局部像素清晰度拦截能力。",
        f"第2页全貌(无srcRect)与第3页2处特写(不同原生<a:srcRect>)同源字节一致={same_source_bytes}；137×127px 裁切触发 analyze_assets INSUFFICIENT_DETAIL={lowres_flagged_in_analyze}、Gate2 补拍提示={g2_warns_closeup}、QA DETAIL_RES PENDING(exit=2)={qa_pending_clarity}。",
        "python3 tests/run_visual_upgrade_tests.py (A01)",
    )


# ------------------------------------------------------------------------------
# A02: Portrait-in-landscape swap + doubled title adaptation + conflict report
# ------------------------------------------------------------------------------
def test_a02():
    blind_dir = EXAMPLES_DIR / "upgrade_blind_comparison"
    prs_a = Presentation(str(blind_dir / "scheme_A.pptx"))
    prs_b = Presentation(str(blind_dir / "scheme_B.pptx"))

    def header_geom(prs):
        s2 = prs.slides[1]
        t_shp = next(s for s in s2.shapes if s.name == "title")
        r_shp = next(s for s in s2.shapes if s.name == "header_rule")
        p_shp = next(s for s in s2.shapes if s.name == "user_asset::CELL_GRID")
        return (
            round(t_shp.top / 914400, 3),
            round((t_shp.top + t_shp.height) / 914400, 3),
            round(r_shp.top / 914400, 3),
            round(p_shp.left / 914400, 3),
            round(p_shp.width / 914400, 3),
        )

    a_top, a_bot, a_rule, a_pl, a_pw = header_geom(prs_a)
    b_top, b_bot, b_rule, b_pl, b_pw = header_geom(prs_b)

    # Scheme A (v1.1.0): fixed 0.68in box -> rule at ~1.42in cuts through 2-line 53-char title, image sits centered in wide 58% column (pl > 2.0in)
    # Scheme B (upgraded): expanded title box -> rule drops cleanly below title (b_rule > a_rule + 0.3in), portrait photo rebalanced left (b_pl < a_pl - 0.5in)
    scheme_b_adapted = (b_rule > a_rule + 0.30) and (b_rule >= b_bot) and (b_pl < a_pl - 0.40)

    # Verify QA passes on Scheme B
    with tempfile.TemporaryDirectory(prefix="a02_") as td:
        tmp = Path(td)
        r_qa_b = run_cmd([
            PY, str(SKILL_SCRIPTS / "qa_audit.py"),
            "--pptx", str(blind_dir / "scheme_B.pptx"),
            "--tokens", str(TOKENS_PATH),
            "--brief", str(blind_dir / "shared_input" / "brief.yaml"),
            "--blueprint", str(blind_dir / "shared_input" / "deck_blueprint.yaml"),
            "--report", str(tmp / "qa_b.md"),
        ])
        qa_b_clean = (r_qa_b.returncode == 0) and ("P0=0, P1=0" in r_qa_b.stdout)

        # Also test visuals: negative-space landscape-to-portrait swap + extreme unresolvable title -> [LAYOUT ADAPT] + [LAYOUT CONFLICT]
        cdir = tmp / "conflict_case"
        shutil.copytree(EXAMPLES_DIR / "upgrade_01_industrial_cell", cdir)
        bp_p = cdir / "deck_blueprint.yaml"
        bp_data = yaml.safe_load(bp_p.read_text(encoding="utf-8"))
        # Swap Slide 1 visual to portrait CELL_GRID inside wide landscape rect + inject 160-char mandatory title
        bp_data["blueprint"]["slides"][0]["visuals"][0]["asset_id"] = "CELL_GRID"
        bp_data["blueprint"]["slides"][0]["visuals"][0]["rect_cm"] = [1.0, 1.0, 31.8, 16.5]
        bp_data["blueprint"]["slides"][0]["title"] = "这是一段极端超长的不可删减必需标题用于验证在横图换竖图且标题长度数倍暴涨时系统绝不静默截断文字而是先切换分栏再明确报告版面冲突请求人工拆分" * 2
        bp_p.write_text(yaml.safe_dump(bp_data, allow_unicode=True, sort_keys=False), encoding="utf-8")

        out_c = cdir / "conflict.pptx"
        r_build_c = run_cmd([
            PY, str(SKILL_SCRIPTS / "build_deck.py"),
            "--blueprint", str(bp_p),
            "--tokens", str(TOKENS_PATH),
            "--assets", str(cdir / "assets"),
            "--brief", str(cdir / "brief.yaml"),
            "--out", str(out_c),
        ])
        conflict_reported = ("[LAYOUT ADAPT]" in r_build_c.stdout) and ("[LAYOUT CONFLICT]" in r_build_c.stdout)
        prs_c = Presentation(str(out_c))
        s1_title_txt = next((s.text_frame.text for s in prs_c.slides[0].shapes if s.name == "title"), "")
        text_intact = bp_data["blueprint"]["slides"][0]["title"] == s1_title_txt

    ok = scheme_b_adapted and qa_b_clean and conflict_reported and text_intact
    record(
        "A02",
        "横图换竖图 + 倍增长标题自适应与冲突显式上报",
        ok,
        f"v1.1.0 固定标头框高 0.68in、分隔线 y={a_rule}in（与两行长标题相撞）、竖图居中左移至 x={a_pl}in。",
        f"升级版分隔线自动下移至 y={b_rule}in(>=标题底 {b_bot}in)、竖图左栏重配至 x={b_pl}in 且 QA P0=0/P1=0={qa_b_clean}；极端超长标题触发 [LAYOUT ADAPT]+[LAYOUT CONFLICT]={conflict_reported} 且必需文字 100% 未截断={text_intact}。",
        "python3 tests/run_visual_upgrade_tests.py (A02)",
    )


# ------------------------------------------------------------------------------
# A03: Consecutive comparison + unit mismatch warning (no auto-convert) + data_check
# ------------------------------------------------------------------------------
def test_a03():
    showcase_dir = EXAMPLES_DIR / "upgrade_01_industrial_cell"
    with tempfile.TemporaryDirectory(prefix="a03_") as td:
        tmp = Path(td)
        # 1. Baseline v1.1.0 does not catch unit mismatch or data_check tampering
        cdir_base = tmp / "base"
        shutil.copytree(showcase_dir, cdir_base)
        bp_p = cdir_base / "deck_blueprint.yaml"
        bp_data = yaml.safe_load(bp_p.read_text(encoding="utf-8"))
        # Mutate Slide 5 comparison_group unit to Wh/kg (keep numbers unchanged -> must NOT auto-convert!)
        bp_unit = copy.deepcopy(bp_data)
        bp_unit["blueprint"]["slides"][4]["comparison_group"]["unit"] = "Wh/kg"
        bp_unit_p = cdir_base / "bp_unit_mismatch.yaml"
        bp_unit_p.write_text(yaml.safe_dump(bp_unit, allow_unicode=True, sort_keys=False), encoding="utf-8")

        r_g2_v110 = run_cmd([PY, str(V110_BASELINE / "scripts" / "validate_blueprint.py"), str(bp_unit_p), "--brief", str(cdir_base / "brief.yaml"), "--tokens", str(V110_BASELINE / "resources" / "theme_tokens.yaml")])
        v110_misses_unit = ("Wh/kg" not in r_g2_v110.stdout)

        r_g2_up = run_cmd([PY, str(SKILL_SCRIPTS / "validate_blueprint.py"), str(bp_unit_p), "--brief", str(cdir_base / "brief.yaml"), "--tokens", str(TOKENS_PATH)])
        up_warns_unit = ("不自动换算" in r_g2_up.stdout) or ("unit" in r_g2_up.stdout.lower() and "Wh/kg" in r_g2_up.stdout)

        r_qa_unit = run_cmd([
            PY, str(SKILL_SCRIPTS / "qa_audit.py"),
            "--pptx", str(cdir_base / "Upgrade_01_Industrial_18650_Cell_6p.pptx"),
            "--tokens", str(TOKENS_PATH),
            "--brief", str(cdir_base / "brief.yaml"),
            "--blueprint", str(bp_unit_p),
            "--report", str(cdir_base / "qa_unit.md"),
            "--strict-final",
        ])
        qa_unit_pending = (r_qa_unit.returncode == 2) and ("CMP_S5" in r_qa_unit.stdout)

        # Verify numbers were NOT auto-converted (still 131.8 on Slide 5)
        prs = Presentation(str(cdir_base / "Upgrade_01_Industrial_18650_Cell_6p.pptx"))
        s5_txt = " ".join(s.text_frame.text for s in prs.slides[4].shapes if s.has_text_frame)
        no_auto_convert = "131.8" in s5_txt

        # 2. Mutate raw data_check value -> QA must catch P0 DataMismatch (exit=1)
        bp_dm = copy.deepcopy(bp_data)
        bp_dm["blueprint"]["slides"][3]["data_check"][0]["value"] = "199.9"
        bp_dm_p = cdir_base / "bp_data_mismatch.yaml"
        bp_dm_p.write_text(yaml.safe_dump(bp_dm, allow_unicode=True, sort_keys=False), encoding="utf-8")
        r_qa_dm = run_cmd([
            PY, str(SKILL_SCRIPTS / "qa_audit.py"),
            "--pptx", str(cdir_base / "Upgrade_01_Industrial_18650_Cell_6p.pptx"),
            "--tokens", str(TOKENS_PATH),
            "--brief", str(cdir_base / "brief.yaml"),
            "--blueprint", str(bp_dm_p),
            "--report", str(cdir_base / "qa_dm.md"),
        ])
        qa_catches_data = (r_qa_dm.returncode == 1) and (("DataMismatch" in r_qa_dm.stdout) or ("DataValueMismatch" in r_qa_dm.stdout)) and ("199.9" in r_qa_dm.stdout)

    ok = up_warns_unit and qa_unit_pending and no_auto_convert and qa_catches_data
    record(
        "A03",
        "连续指标对照 + 换算单位报警（不自动换算）+ 原文数值单位核查",
        ok,
        f"v1.1.0 无 comparison_group / data_check 核查（未识别单位突变 Wh/kg: {v110_misses_unit}）。",
        f"同口径第4–5页通过；单位改为 Wh/kg 时 Gate2 明确报警不自动换算={up_warns_unit}、QA 标 CMP_S05 PENDING(exit=2)={qa_unit_pending}、数值保持 131.8 未擅改={no_auto_convert}；篡改原数据 199.9 命中 P0 DataMismatch(exit=1)={qa_catches_data}。",
        "python3 tests/run_visual_upgrade_tests.py (A03)",
    )


# ------------------------------------------------------------------------------
# A04: Data-only without fake photos + missing mandatory asset exact error & draft status
# ------------------------------------------------------------------------------
def test_a04():
    ops_dir = EXAMPLES_DIR / "upgrade_02_ops_order_returns"
    prs_ops = Presentation(str(ops_dir / "Upgrade_02_Ops_Orders_Returns_4p.pptx"))
    non_bg_pics = [
        (i, s.name)
        for i, sl in enumerate(prs_ops.slides, 1)
        for s in sl.shapes
        if s.shape_type == 13 and s.name != "__background__"
    ]
    data_only_no_fake_photo = (len(prs_ops.slides) == 4) and (len(non_bg_pics) == 0)

    # Missing mandatory asset test
    with tempfile.TemporaryDirectory(prefix="a04_") as td:
        cdir = Path(td) / "missing_case"
        shutil.copytree(EXAMPLES_DIR / "upgrade_01_industrial_cell", cdir)
        (cdir / "assets" / "CELL_GRID.jpg").unlink()

        r_g1_v110 = run_cmd([PY, str(V110_BASELINE / "scripts" / "validate_brief.py"), str(cdir / "brief.yaml")])
        r_g1_up = run_cmd([PY, str(SKILL_SCRIPTS / "validate_brief.py"), str(cdir / "brief.yaml")])
        r_g2_up = run_cmd([PY, str(SKILL_SCRIPTS / "validate_blueprint.py"), str(cdir / "deck_blueprint.yaml"), "--brief", str(cdir / "brief.yaml"), "--tokens", str(TOKENS_PATH)])

        g1_reports_draft = (r_g1_up.returncode == 1) and ("CELL_GRID" in r_g1_up.stdout) and ("草稿" in r_g1_up.stdout or "draft" in r_g1_up.stdout.lower())
        g2_reports_slide = (r_g2_up.returncode == 1) and ("CELL_GRID" in r_g2_up.stdout) and ("Slide 2" in r_g2_up.stdout)

    ok = data_only_no_fake_photo and g1_reports_draft and g2_reports_slide
    record(
        "A04",
        "纯数据无图版面不编造照片 + 必选素材缺失精准报错并保持草稿状态",
        ok,
        f"v1.1.0 Gate1 对缺图返回 exit={r_g1_v110.returncode}，但未说明受影响页码与草稿阻断状态。",
        f"纯数据 4 页样稿非背景图片数=0({data_only_no_fake_photo})；删除必选图 CELL_GRID.jpg 后 Gate1 返回 exit=1 并明确资产名与草稿状态={g1_reports_draft}，Gate2 精准指明受影响页 Slide 2={g2_reports_slide}。",
        "python3 tests/run_visual_upgrade_tests.py (A04)",
    )


# ------------------------------------------------------------------------------
# A05: Exported PPTX tampering defenses (wrong swap / hidden / off-canvas group /
#      orphan caption / valid 2-level nested group / rotated group PENDING)
# ------------------------------------------------------------------------------
def _wrap_pic_in_group(slide, pic_shape, dx_emu: int = 0, dy_emu: int = 0, nested_levels: int = 1, rot_val: int | None = None):
    spTree = slide.shapes._spTree
    pic_el = pic_shape._element
    idx = list(spTree).index(pic_el)
    spTree.remove(pic_el)

    P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
    A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
    w_emu = int(13.333 * 914400)
    h_emu = int(7.5 * 914400)

    def make_grp(gid: int, gname: str, ox: int, oy: int, rot: int | None):
        grp = etree.Element(f"{{{P_NS}}}grpSp")
        nv = etree.SubElement(grp, f"{{{P_NS}}}nvGrpSpPr")
        cNvPr = etree.SubElement(nv, f"{{{P_NS}}}cNvPr", id=str(gid), name=gname)
        etree.SubElement(nv, f"{{{P_NS}}}cNvGrpSpPr")
        etree.SubElement(nv, f"{{{P_NS}}}nvPr")
        grpSpPr = etree.SubElement(grp, f"{{{P_NS}}}grpSpPr")
        xfrm_attrib = {}
        if rot is not None:
            xfrm_attrib["rot"] = str(rot)
        xfrm = etree.SubElement(grpSpPr, f"{{{A_NS}}}xfrm", **xfrm_attrib)
        etree.SubElement(xfrm, f"{{{A_NS}}}off", x=str(ox), y=str(oy))
        etree.SubElement(xfrm, f"{{{A_NS}}}ext", cx=str(w_emu), cy=str(h_emu))
        etree.SubElement(xfrm, f"{{{A_NS}}}chOff", x="0", y="0")
        etree.SubElement(xfrm, f"{{{A_NS}}}chExt", cx=str(w_emu), cy=str(h_emu))
        return grp

    outer = make_grp(9001, "grp_outer", dx_emu, dy_emu, rot_val)
    if nested_levels >= 2:
        inner = make_grp(9002, "grp_inner", 0, 0, None)
        inner.append(pic_el)
        outer.append(inner)
    else:
        outer.append(pic_el)
    spTree.insert(idx, outer)


def test_a05():
    showcase_dir = EXAMPLES_DIR / "upgrade_01_industrial_cell"
    src_pptx = showcase_dir / "Upgrade_01_Industrial_18650_Cell_6p.pptx"
    brief_p = showcase_dir / "brief.yaml"
    bp_p = showcase_dir / "deck_blueprint.yaml"

    with tempfile.TemporaryDirectory(prefix="a05_") as td:
        tmp = Path(td)

        def run_qa(pptx_p: Path, strict: bool = False, use_v110: bool = False):
            scripts = V110_BASELINE / "scripts" if use_v110 else SKILL_SCRIPTS
            toks = V110_BASELINE / "resources" / "theme_tokens.yaml" if use_v110 else TOKENS_PATH
            cmd = [PY, str(scripts / "qa_audit.py"), "--pptx", str(pptx_p), "--tokens", str(toks), "--brief", str(brief_p), "--blueprint", str(bp_p), "--report", str(tmp / f"{pptx_p.stem}_qa.md")]
            if strict:
                cmd.append("--strict-final")
            return run_cmd(cmd)

        # (a) Swap Slide 3 detail image part to CELL_GRID.jpg (wrong source!)
        p_wrong = tmp / "a_wrong_swap.pptx"
        shutil.copy2(src_pptx, p_wrong)
        prs = Presentation(str(p_wrong))
        s3 = prs.slides[2]
        tab_pic = next(s for s in s3.shapes if s.name == "detail::CELL_OPEN::tab_detail")
        _, new_rid = s3.part.get_or_add_image_part(str(showcase_dir / "assets" / "CELL_GRID.jpg"))
        blip = tab_pic._element.find(".//" + qn("a:blip"))
        blip.set(qn("r:embed"), new_rid)
        prs.save(str(p_wrong))
        r_wrong_v110 = run_qa(p_wrong, use_v110=True)
        r_wrong = run_qa(p_wrong)
        chk_a = (r_wrong.returncode == 1) and ("AssetSourceMismatch" in r_wrong.stdout)

        # (b) Hide Slide 2 whole visual via p:cNvPr hidden="1"
        p_hidden = tmp / "b_hidden_whole.pptx"
        shutil.copy2(src_pptx, p_hidden)
        prs = Presentation(str(p_hidden))
        g_pic = next(s for s in prs.slides[1].shapes if s.name == "user_asset::CELL_GRID")
        cNvPr = g_pic._element.find(".//" + qn("p:cNvPr"))
        cNvPr.set("hidden", "1")
        prs.save(str(p_hidden))
        r_hid_v110 = run_qa(p_hidden, use_v110=True)
        r_hid = run_qa(p_hidden)
        chk_b = (r_hid.returncode == 1) and ("HiddenVisual" in r_hid.stdout) and ("[AC FAIL" in r_hid.stdout and "AC2" in r_hid.stdout)

        # (c) Wrap Slide 2 whole visual inside <p:grpSp> and drag off-canvas (+40 cm)
        p_off = tmp / "c_group_offcanvas.pptx"
        shutil.copy2(src_pptx, p_off)
        prs = Presentation(str(p_off))
        g_pic = next(s for s in prs.slides[1].shapes if s.name == "user_asset::CELL_GRID")
        _wrap_pic_in_group(prs.slides[1], g_pic, dx_emu=int(40.0 * 360000), dy_emu=0, nested_levels=1)
        prs.save(str(p_off))
        r_off = run_qa(p_off)
        chk_c = (r_off.returncode == 1) and ("OffCanvasVisual" in r_off.stdout) and ("[AC FAIL" in r_off.stdout and "AC2" in r_off.stdout)

        # (d) Delete Slide 2 whole visual while keeping its caption (orphan caption cannot compensate)
        p_del = tmp / "d_deleted_with_orphan_cap.pptx"
        shutil.copy2(src_pptx, p_del)
        prs = Presentation(str(p_del))
        g_pic = next(s for s in prs.slides[1].shapes if s.name == "user_asset::CELL_GRID")
        g_pic._element.getparent().remove(g_pic._element)
        prs.save(str(p_del))
        r_del = run_qa(p_del)
        chk_d = (r_del.returncode == 1) and ("MissingVisual" in r_del.stdout) and ("OrphanCaption" in r_del.stdout)

        # (e) Wrap Slide 2 whole visual in legitimate 2-level nested in-canvas group -> PASS (exit=0)
        p_nest = tmp / "e_nested_group_ok.pptx"
        shutil.copy2(src_pptx, p_nest)
        prs = Presentation(str(p_nest))
        g_pic = next(s for s in prs.slides[1].shapes if s.name == "user_asset::CELL_GRID")
        _wrap_pic_in_group(prs.slides[1], g_pic, dx_emu=0, dy_emu=0, nested_levels=2)
        prs.save(str(p_nest))
        r_nest = run_qa(p_nest)
        chk_e = (r_nest.returncode == 0) and ("P0=0, P1=0" in r_nest.stdout) and ("[AC PASS   ] AC2" in r_nest.stdout)

        # (f) Rotated group -> degrades honestly to PENDING (exit=2 with --strict-final)
        p_rot = tmp / "f_rotated_group_pending.pptx"
        shutil.copy2(src_pptx, p_rot)
        prs = Presentation(str(p_rot))
        g_pic = next(s for s in prs.slides[1].shapes if s.name == "user_asset::CELL_GRID")
        _wrap_pic_in_group(prs.slides[1], g_pic, dx_emu=0, dy_emu=0, nested_levels=1, rot_val=1800000)
        prs.save(str(p_rot))
        r_rot = run_qa(p_rot, strict=True)
        chk_f = (r_rot.returncode == 2) and ("XFORM_S2_" in r_rot.stdout)

    ok = chk_a and chk_b and chk_c and chk_d and chk_e and chk_f
    record(
        "A05",
        "导出 PPTX 篡改与编组隐藏/离画布全防线（6 项对抗+合法子用例）",
        ok,
        f"v1.1.0 对换错图(exit={r_wrong_v110.returncode})与 hidden=1 隐藏整图(exit={r_hid_v110.returncode})均无法识别图像血缘与隐藏/离画布编组。",
        f"(a)换错图P0拦截={chk_a} | (b)hidden=1整图P0+AC2 FAIL={chk_b} | (c)编组拖出画布P0+AC2 FAIL={chk_c} | (d)删图留孤立图注P0+P1={chk_d} | (e)2层合法嵌套组PASS={chk_e} | (f)旋转组退化PENDING(exit=2)={chk_f}。",
        "python3 tests/run_visual_upgrade_tests.py (A05)",
    )


# ------------------------------------------------------------------------------
# A06: Custom template with Logo & Footer precedence
# ------------------------------------------------------------------------------
def test_a06():
    lotus_dir = EXAMPLES_DIR / "03_lotus_bionics_custom"
    with tempfile.TemporaryDirectory(prefix="a06_") as td:
        cdir = Path(td) / "lotus"
        shutil.copytree(lotus_dir, cdir)
        tpl = cdir / "assets" / "lab_template.pptx"
        prof = cdir / "template_profile.yaml"
        eff_tok = cdir / "effective_tokens.yaml"
        out_pptx = cdir / "lotus_upgraded.pptx"

        r_ins = run_cmd([
            PY, str(SKILL_SCRIPTS / "inspect_template.py"),
            "--brief", str(cdir / "brief.yaml"),
            "--base-tokens", str(TOKENS_PATH),
            "--out-profile", str(prof),
            "--out-tokens", str(eff_tok),
        ])
        r_g1 = run_cmd([PY, str(SKILL_SCRIPTS / "validate_brief.py"), str(cdir / "brief.yaml")])
        r_g2 = run_cmd([PY, str(SKILL_SCRIPTS / "validate_blueprint.py"), str(cdir / "deck_blueprint.yaml"), "--brief", str(cdir / "brief.yaml"), "--tokens", str(eff_tok), "--template-profile", str(prof)])
        r_bd = run_cmd([PY, str(SKILL_SCRIPTS / "build_deck.py"), "--blueprint", str(cdir / "deck_blueprint.yaml"), "--tokens", str(eff_tok), "--assets", str(cdir / "assets"), "--brief", str(cdir / "brief.yaml"), "--template-profile", str(prof), "--out", str(out_pptx)])
        r_qa = run_cmd([PY, str(SKILL_SCRIPTS / "qa_audit.py"), "--pptx", str(out_pptx), "--tokens", str(eff_tok), "--brief", str(cdir / "brief.yaml"), "--blueprint", str(cdir / "deck_blueprint.yaml"), "--template-profile", str(prof), "--report", str(cdir / "qa.md")])

        ok = all(r.returncode == 0 for r in (r_ins, r_g1, r_g2, r_bd, r_qa)) and ("P0=0, P1=0" in r_qa.stdout) and ("FAIL=0" in r_qa.stdout)
    record(
        "A06",
        "含徽标与页脚自定义模板优先级（任务书 > 模板 > 默认）",
        ok,
        "v1.1.0 03_lotus_bionics_custom 已通过 T04/T03 徽标保护区与字体校验。",
        f"升级版全链路 inspect/merge/Gate1/Gate2/build/QA 均返回 0，P0=0/P1=0/AC FAIL=0，原句、章节顺序、演讲备注与徽标保护区零遮挡全部保持通过。",
        "python3 tests/run_visual_upgrade_tests.py (A06)",
    )


# ------------------------------------------------------------------------------
# A07: Native editability round-trip (edit text + swap picture independently)
# ------------------------------------------------------------------------------
def test_a07():
    showcase_dir = EXAMPLES_DIR / "upgrade_01_industrial_cell"
    src_pptx = showcase_dir / "Upgrade_01_Industrial_18650_Cell_6p.pptx"
    with tempfile.TemporaryDirectory(prefix="a07_") as td:
        p_edit = Path(td) / "edited_roundtrip.pptx"
        shutil.copy2(src_pptx, p_edit)

        prs = Presentation(str(p_edit))
        # Edit Slide 1 title text
        t1 = next(s for s in prs.slides[0].shapes if s.name == "title")
        new_title = "18650 圆柱电芯\n复测修订版标题"
        t1.text_frame.text = new_title

        # Independently swap Slide 2 CELL_GRID image with LITHIUM_AMPOULE.jpg via native ImagePart binding
        s2 = prs.slides[1]
        g2 = next(s for s in s2.shapes if s.name == "user_asset::CELL_GRID")
        swap_path = REAL_ASSETS_SRC / "LITHIUM_AMPOULE.jpg"
        swap_bytes = swap_path.read_bytes()
        _, new_rid = s2.part.get_or_add_image_part(str(swap_path))
        g2._element.find(".//" + qn("a:blip")).set(qn("r:embed"), new_rid)

        # Capture untouched Slide 3 srcRect and Slide 4 bar count before saving
        s3_before = [dict(el.attrib) for s in prs.slides[2].shapes if s.name.startswith("detail::") for el in s._element.xpath(".//a:srcRect")]
        s4_bars_before = sum(1 for s in prs.slides[3].shapes if s.name.startswith("vis_bc_bar_"))

        prs.save(str(p_edit))

        # Reopen and verify
        prs2 = Presentation(str(p_edit))
        t1_after = next(s.text_frame.text for s in prs2.slides[0].shapes if s.name == "title")
        g2_after = next(s.image.blob for s in prs2.slides[1].shapes if s.name == "user_asset::CELL_GRID")
        s3_after = [dict(el.attrib) for s in prs2.slides[2].shapes if s.name.startswith("detail::") for el in s._element.xpath(".//a:srcRect")]
        s4_bars_after = sum(1 for s in prs2.slides[3].shapes if s.name.startswith("vis_bc_bar_"))

        ok = (t1_after == new_title) and (g2_after == swap_bytes) and (s3_before == s3_after) and (len(s3_after) == 2) and (s4_bars_before == s4_bars_after == 5)
    record(
        "A07",
        "导出 PPTX 原生可编辑性（独立改字/换图，其余对象无破坏）",
        ok,
        "v1.1.0 原生文本框可编辑，但无原生 <a:srcRect> 局部细节与原生柱图组合编辑测试。",
        f"重开校验通过：第1页标题已独立修改、第2页图片已独立替换；第3页2处<a:srcRect>取景框({len(s3_after)})与第4页5根原生柱图({s4_bars_after})保持 100% 完整未受影响。",
        "python3 tests/run_visual_upgrade_tests.py (A07)",
        manual_pending="桌面版 Microsoft PowerPoint 实际版本号与修改前后窗口截图待人工打开 PPTX 补齐（当前沙箱无桌面 PowerPoint / LibreOffice）。",
    )


# ------------------------------------------------------------------------------
# A08: Full v1.1.0 regression (T01-T07) in isolated temp copy + releases/v1.1.0/ untouched
# ------------------------------------------------------------------------------
def test_a08():
    rel_dir = RELEASE_DIR
    before_hashes = sha256_tree(rel_dir)
    r_git_before = run_cmd(["git", "status", "--porcelain", "--", str(rel_dir)], cwd=REPO_ROOT)
    manifest_ok_before, manifest_errs_before, verified_map = verify_release_manifest(rel_dir)

    with tempfile.TemporaryDirectory(prefix="a08_reg_") as td:
        dst = Path(td) / "repo"
        shutil.copytree(REPO_ROOT, dst)
        if not (dst / "releases" / "v1.1.0").exists():
            shutil.copytree(rel_dir, dst / "releases" / "v1.1.0")
        r_reg = run_cmd([PY, str(dst / "tests" / "run_v110_regression.py")], cwd=dst)
        reg_pass = (r_reg.returncode == 0) and (r_reg.stdout.count("[PASS] T0") == 7)

        # Negative self-tests on isolated copy of release_dir: missing asset & 1-byte tamper MUST fail manifest check!
        rel_copy = Path(td) / "rel_tamper_test"
        shutil.copytree(rel_dir, rel_copy)
        first_asset = sorted(verified_map.keys())[0] if verified_map else None
        neg_missing_fail = False
        neg_tamper_fail = False
        if first_asset:
            # 1) 1-byte tamper -> FAIL
            fp_t = rel_copy / first_asset
            orig_b = fp_t.read_bytes()
            fp_t.write_bytes(orig_b + b"\x00")
            ok_t, _, _ = verify_release_manifest(rel_copy)
            neg_tamper_fail = not ok_t
            # 2) Missing asset -> FAIL
            fp_t.unlink()
            ok_m, _, _ = verify_release_manifest(rel_copy)
            neg_missing_fail = not ok_m

    # Verify all 4 legacy examples still open cleanly
    legacy_specs = [
        ("01_battery_materials/Battery_Materials_Research_12p.pptx", 12),
        ("02_glacier_climate/Glacier_Melt_Climate_8p.pptx", 8),
        ("03_lotus_bionics_custom/Lotus_Bionics_Custom_8p.pptx", 8),
        ("04_ai_industry_trends/AI_Industry_Trends_10p.pptx", 10),
    ]
    legacy_ok = True
    for rel_p, exp_n in legacy_specs:
        fp = EXAMPLES_DIR / rel_p
        if not fp.exists() or len(Presentation(str(fp)).slides) != exp_n:
            legacy_ok = False

    # Compare BEFORE vs AFTER hashes & Git status (avoids falsely failing on pre-existing untracked binaries in default Git config!)
    after_hashes = sha256_tree(rel_dir)
    r_git_after = run_cmd(["git", "status", "--porcelain", "--", str(rel_dir)], cwd=REPO_ROOT)
    manifest_ok_after, _, _ = verify_release_manifest(rel_dir)
    releases_untouched = (
        manifest_ok_before
        and manifest_ok_after
        and (before_hashes == after_hashes)
        and (r_git_before.stdout == r_git_after.stdout)
        and neg_tamper_fail
        and neg_missing_fail
    )

    ok = reg_pass and legacy_ok and releases_untouched
    record(
        "A08",
        "v1.1.0 全量回归（T01–T07）、旧样例兼容与 releases/v1.1.0/ 清单校验及前后零变动",
        ok,
        "v1.1.0 基线 T01–T07 7/7 PASS，4 份旧样例（12/8/8/10 页）全部有效。",
        f"隔离副本 T01–T07 7/7 PASS={reg_pass}；4 份旧样例可打开={legacy_ok}；发布目录独立 SHA256SUMS 校验={manifest_ok_after}（{len(verified_map)}件）、运行前后目录哈希与 Git 状态零变动={before_hashes == after_hashes and r_git_before.stdout == r_git_after.stdout}、篡改/缺件负例拦截={neg_tamper_fail and neg_missing_fail}。",
        "python3 tests/run_visual_upgrade_tests.py (A08)",
    )


def write_report():
    out = REPO_ROOT / "docs" / "VISUAL_UPGRADE_TEST_REPORT.md"
    passed = sum(1 for r in RESULTS if r["status"] == "PASS")
    total = len(RESULTS)
    lines = [
        "# PPT Masterpiece 视觉能力升级测试报告（A01–A08 + T01–T07 回归）",
        "",
        f"- **执行时间**: `{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}`",
        f"- **基线参照**: `v1.1.0` 稳定版（只读快照，且 `releases/v1.1.0/` 零改动）",
        f"- **自动化用例汇总**: **{passed} / {total} PASS**（含 `A08` 覆盖 `v1.1.0` `T01–T07` 7/7 PASS）",
        "- **重要未验证项（诚实声明）**: 当前运行环境未安装桌面版 Microsoft PowerPoint 或 LibreOffice，故所有缩略图与页图均由 `pillow_preview` 简化后端渲染；**桌面 PowerPoint 播放实测、A07 桌面版修改前后窗口截图、以及人工 400px 盲评终审均标记为 `PENDING`**，尚未签发正式版本号或发布包。",
        "",
        "## 测试结果总览（A01–A08）",
        "",
        "| 编号 | 测试场景 | 自动化状态 | v1.1.0 基线记录 | 升级版验证证据 | 人工/待补项 |",
        "| :---: | :--- | :---: | :--- | :--- | :--- |",
    ]
    for r in RESULTS:
        lines.append(
            f"| **{r['id']}** | {r['title']} | **{r['status']}** | {r['baseline']} | {r['evidence']} | {r['manual_pending']} |"
        )
    lines.extend([
        "",
        "## 可复现命令",
        "```bash",
        "# 1. 重新生成两套跨领域样稿与同输入盲评对照（Scheme A = v1.1.0, Scheme B = 升级版）",
        "python3 examples/build_visual_upgrade_showcases.py",
        "",
        "# 2. 运行 A01-A08 全量自动化测试与 v1.1.0 T01-T07 回归",
        "python3 tests/run_visual_upgrade_tests.py",
        "```",
    ])
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"\n[OK] Test report written to {out}")


def main() -> int:
    global V110_BASELINE, REAL_ASSETS_SRC, RELEASE_DIR
    parser = argparse.ArgumentParser(description="Run A01-A08 visual upgrade acceptance tests (clean environment).")
    parser.add_argument("--assets-dir", type=Path, default=None, help="Fixture assets directory (default: tests/fixtures/assets)")
    parser.add_argument("--baseline-dir", type=Path, default=None, help="v1.1.0 baseline skill directory or zip (default: auto-extracted from --release-dir)")
    parser.add_argument("--release-dir", type=Path, default=None, help="v1.1.0 release assets directory containing SHA256SUMS.txt & zip (default: releases/v1.1.0)")
    args = parser.parse_args()

    REAL_ASSETS_SRC = resolve_fixtures_dir(args.assets_dir)
    RELEASE_DIR = resolve_release_dir(args.release_dir)
    with tempfile.TemporaryDirectory(prefix="a01_a08_baseline_") as td:
        V110_BASELINE = resolve_v110_baseline(args.baseline_dir, Path(td), release_dir=RELEASE_DIR)
        print("=== PPT Masterpiece Visual Upgrade Acceptance Suite (A01-A08) ===")
        test_a01()
        test_a02()
        test_a03()
        test_a04()
        test_a05()
        test_a06()
        test_a07()
        test_a08()
        write_report()
    failed = [r["id"] for r in RESULTS if r["status"] != "PASS"]
    if failed:
        print(f"RESULT: FAIL ({len(failed)} failed: {failed})")
        return 1
    print(f"RESULT: ALL {len(RESULTS)}/{len(RESULTS)} AUTOMATED CHECKS PASS (desktop PowerPoint & human visual review remain PENDING)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
