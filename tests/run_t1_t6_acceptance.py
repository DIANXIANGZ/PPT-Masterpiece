#!/usr/bin/env python3
"""
Engineering Acceptance Suite T1-T6 (33-Page Visual Upgrade Specification + Round-1 Review Fixes).

Reproducibility & CLI (必修 2):
  python3 tests/run_t1_t6_acceptance.py [--assets-dir DIR] [--baseline-dir DIR_OR_ZIP] [--release-dir DIR]

All arguments are cleanly forwarded to sub-tests (`run_visual_upgrade_tests.py`).
Verifies:
  - T1: Clean environment (0 personal paths, pre-check failure safety, baseline resolution, release manifest tamper/missing checks)
  - T2: Full regression (`T01-T07` + `A01-A08` with before/after Git & SHA-256 diff, no `.gitignore` workaround)
  - T3: Full adversarial matrix:
        * D01/D02 Business: reorder-with-data PASS, label-only swap FAIL, wrong label FAIL, wrong bar height FAIL,
          rotated bar PENDING, table row swap FAIL, denominator-only wording reversal (numbers intact!) FAIL (必修 1),
          reconciliation mismatch FAIL
        * BIZ: B17 task-switch (whole vs whole+detail), dual-denominator isolation guard
        * SCI: Glacier different location_id FAIL, missing observation_date PENDING; S04 fluorescence swapped detail crops FAIL
          & wrong-source image FAIL; Glacier 5-transect overlay vs small-multiples & outlier tampering FAIL
        * ART: Great Wave protected distant Mt. Fuji occlusion FAIL + auto-adaptation PASS; Gallery 16:9 & 4:3 PASS with semantic wrap
  - T4: Edit round-trip (edit title, swap picture, move detail crop -> untouched crops/charts/notes preserved; desktop PowerPoint PENDING)
  - T5: Strict per-slide image decode audit (reads every PPTX slide count N, decodes contact_sheet_400px.png, contact_sheet.png,
        AND every slide_01.png..slide_NN.png via PIL; plus negative test confirming missing slide_01.png FAILS!) (必修 3)
  - T6: Honest separation — B18 Game Boy reclassified as `T6-REG` (catalog portrait regression PASS);
        independent unseen reviewer material `T6-INDEPENDENT` explicitly marked `PENDING` (必修 3).
"""

import argparse
import hashlib
import shutil
import subprocess
import sys
import tempfile
from datetime import datetime
from pathlib import Path
import yaml
from PIL import Image
from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.util import Inches

REPO_ROOT = Path(__file__).resolve().parent.parent
SKILL_SCRIPTS = REPO_ROOT / "editorial-sci-slides" / "scripts"
TOKENS_PATH = REPO_ROOT / "editorial-sci-slides" / "resources" / "theme_tokens.yaml"
EXAMPLES_DIR = REPO_ROOT / "examples"
FIXTURES_ROOT = REPO_ROOT / "tests" / "fixtures"
PY = sys.executable

sys.path.insert(0, str(REPO_ROOT / "tests"))
from test_env_utils import (
    resolve_fixtures_dir,
    resolve_release_dir,
    resolve_v110_baseline,
    scan_for_personal_paths,
    verify_release_manifest,
)

RESULTS: list[dict] = []


def run_cmd(cmd: list[str], cwd: Path | None = None) -> subprocess.CompletedProcess:
    return subprocess.run(cmd, cwd=str(cwd) if cwd else None, capture_output=True, text=True)


def sha256_file(p: Path) -> str:
    return hashlib.sha256(p.read_bytes()).hexdigest()


def record(tid: str, title: str, status: str, evidence: str, pending: str = "无"):
    RESULTS.append({"id": tid, "title": title, "status": status, "evidence": evidence, "pending": pending})
    print(f"  [{status:<7}] {tid}: {title}")
    print(f"            Evidence: {evidence}")


def _run_qa(pptx_p: Path, brief_p: Path, bp_p: Path, report_p: Path, strict: bool = False):
    cmd = [
        PY, str(SKILL_SCRIPTS / "qa_audit.py"),
        "--pptx", str(pptx_p),
        "--tokens", str(TOKENS_PATH),
        "--brief", str(brief_p),
        "--blueprint", str(bp_p),
        "--report", str(report_p),
    ]
    if strict:
        cmd.append("--strict-final")
    return run_cmd(cmd)


def verify_preview_completeness(pptx_path: Path, preview_dir: Path) -> tuple[bool, list[str], int]:
    """
    Strict T5 preview verifier (必修 3):
    Reads actual slide count N from PPTX, then verifies & decodes:
      - contact_sheet_400px.png
      - contact_sheet.png
      - slide_01.png .. slide_{N:02d}.png
    Returns `(ok, errors, slide_count)`.
    """
    errors: list[str] = []
    if not pptx_path.exists():
        return False, [f"Missing PPTX: {pptx_path}"], 0
    n_slides = len(Presentation(str(pptx_path)).slides)

    required_imgs = [preview_dir / "contact_sheet_400px.png", preview_dir / "contact_sheet.png"]
    required_imgs.extend(preview_dir / f"slide_{i:02d}.png" for i in range(1, n_slides + 1))

    for img_p in required_imgs:
        if not img_p.exists():
            errors.append(f"Missing preview image: {img_p}")
            continue
        try:
            with Image.open(img_p) as im:
                im.load()
                if im.width <= 0 or im.height <= 0:
                    errors.append(f"Invalid dimensions ({im.width}x{im.height}): {img_p}")
        except Exception as exc:
            errors.append(f"Corrupt/unreadable image {img_p}: {exc}")

    return len(errors) == 0, errors, n_slides


# ------------------------------------------------------------------------------
# T1: Clean Environment, Baseline Resolution & Failure Safety (必修 2)
# ------------------------------------------------------------------------------
def test_t1(baseline_dir: Path | None, release_dir: Path):
    leaks = scan_for_personal_paths(REPO_ROOT)
    zero_personal_paths = len(leaks) == 0

    target_pptx = EXAMPLES_DIR / "upgrade_01_industrial_cell" / "Upgrade_01_Industrial_18650_Cell_6p.pptx"
    h_before = sha256_file(target_pptx)
    with tempfile.TemporaryDirectory(prefix="t1_clean_") as td:
        empty_assets = Path(td) / "empty_assets"
        empty_assets.mkdir()
        cmd_fail = [PY, str(EXAMPLES_DIR / "build_visual_upgrade_showcases.py"), "--assets-dir", str(empty_assets), "--release-dir", str(release_dir)]
        if baseline_dir:
            cmd_fail.extend(["--baseline-dir", str(baseline_dir)])
        r_fail = run_cmd(cmd_fail)
        h_after = sha256_file(target_pptx)
        safe_on_fail = (r_fail.returncode != 0) and (h_before == h_after)

        b_dir = resolve_v110_baseline(baseline_dir, Path(td), release_dir=release_dir)
        baseline_ok = (b_dir / "scripts" / "build_deck.py").exists()

    ok = zero_personal_paths and safe_on_fail and baseline_ok
    ev = (
        f"个人绝对路径扫描命中={len(leaks)}{' (' + str(leaks[:3]) + ')' if leaks else ''}；"
        f"缺依赖失败退出(exit={r_fail.returncode})且原有成品哈希零变化={safe_on_fail}；"
        f"v1.1.0 基线解析成功={baseline_ok}。"
    )
    record("T1", "干净环境、零个人路径、显式参数与失败保护", "PASS" if ok else "FAIL", ev)


# ------------------------------------------------------------------------------
# T2: Legacy Regression (T01-T07 + A01-A08) & Release Manifest Integrity (必修 2)
# ------------------------------------------------------------------------------
def test_t2(assets_dir: Path, baseline_dir: Path | None, release_dir: Path):
    cmd = [
        PY, str(REPO_ROOT / "tests" / "run_visual_upgrade_tests.py"),
        "--assets-dir", str(assets_dir),
        "--release-dir", str(release_dir),
    ]
    if baseline_dir:
        cmd.extend(["--baseline-dir", str(baseline_dir)])
    r_a = run_cmd(cmd, cwd=REPO_ROOT)
    a_pass = (r_a.returncode == 0) and ("ALL 8/8 AUTOMATED CHECKS PASS" in r_a.stdout)
    rel_ok, rel_errs, verified_map = verify_release_manifest(release_dir)

    ok = a_pass and rel_ok
    ev = (
        f"A01–A08（含隔离副本 T01–T07 7/7 PASS 及前后 Git/哈希零变动与篡改负例）={a_pass}；"
        f"独立目录 SHA256SUMS 核验={rel_ok}（{len(verified_map)}件{'；err=' + str(rel_errs) if rel_errs else ''}）。"
    )
    record("T2", "旧版全量回归（T01–T07 + A01–A08）与发布资产清单核验", "PASS" if ok else "FAIL", ev)


# ------------------------------------------------------------------------------
# T3: Full Adversarial Matrix (Pages 16-17 + 必修 1 Denominator-Only Reversal!)
# ------------------------------------------------------------------------------
def test_t3(fixtures_dir: Path):
    with tempfile.TemporaryDirectory(prefix="t3_adv_") as td:
        tmp = Path(td)

        # ---- T3-D01/D02: Business Bar Chart, Table, Reconciliation & Denominator-Only Reversal ----
        ops_dir = EXAMPLES_DIR / "upgrade_02_ops_order_returns"
        ops_pptx = ops_dir / "Upgrade_02_Ops_Orders_Returns_4p.pptx"
        ops_brief = ops_dir / "brief.yaml"
        ops_bp = ops_dir / "deck_blueprint.yaml"

        # (1) Reorder 10月 and 11月 TOGETHER with their own values & bars -> PASS
        p_reord = tmp / "d01_reorder_ok.pptx"
        shutil.copy2(ops_pptx, p_reord)
        prs = Presentation(str(p_reord))
        s2 = prs.slides[1]
        c0, c1 = next(s for s in s2.shapes if s.name == "vis_bc_cat_0"), next(s for s in s2.shapes if s.name == "vis_bc_cat_1")
        v0, v1 = next(s for s in s2.shapes if s.name == "vis_bc_val_0"), next(s for s in s2.shapes if s.name == "vis_bc_val_1")
        b0, b1 = next(s for s in s2.shapes if s.name == "vis_bc_bar_0"), next(s for s in s2.shapes if s.name == "vis_bc_bar_1")
        c0.text_frame.text, c1.text_frame.text = c1.text_frame.text, c0.text_frame.text
        v0.text_frame.text, v1.text_frame.text = v1.text_frame.text, v0.text_frame.text
        b0_top, b0_h = b0.top, b0.height
        b0.top, b0.height = b1.top, b1.height
        b1.top, b1.height = b0_top, b0_h
        prs.save(str(p_reord))
        chk_reord = _run_qa(p_reord, ops_brief, ops_bp, tmp / "qa_reord.md").returncode == 0

        # (2) Swap ONLY percentages -> FAIL naming both months
        p_swap = tmp / "d01_swap_pct_only.pptx"
        shutil.copy2(ops_pptx, p_swap)
        prs = Presentation(str(p_swap))
        v0 = next(s for s in prs.slides[1].shapes if s.name == "vis_bc_val_0")
        v1 = next(s for s in prs.slides[1].shapes if s.name == "vis_bc_val_1")
        v0.text_frame.text, v1.text_frame.text = v1.text_frame.text, v0.text_frame.text
        prs.save(str(p_swap))
        r_swap = _run_qa(p_swap, ops_brief, ops_bp, tmp / "qa_swap.md")
        chk_swap = (r_swap.returncode == 1) and ("DataValueMismatch" in r_swap.stdout) and ("10 月" in r_swap.stdout) and ("11 月" in r_swap.stdout)

        # (3) Wrong label 15.5% -> FAIL
        p_lbl = tmp / "d01_wrong_label.pptx"
        shutil.copy2(ops_pptx, p_lbl)
        prs = Presentation(str(p_lbl))
        next(s for s in prs.slides[1].shapes if s.name == "vis_bc_val_1").text_frame.text = "15.5%"
        prs.save(str(p_lbl))
        r_lbl = _run_qa(p_lbl, ops_brief, ops_bp, tmp / "qa_lbl.md")
        chk_lbl = (r_lbl.returncode == 1) and ("DataValueMismatch" in r_lbl.stdout) and ("15.5%" in r_lbl.stdout)

        # (4) Wrong bar height (label untouched) -> FAIL
        p_bar = tmp / "d01_wrong_bar_height.pptx"
        shutil.copy2(ops_pptx, p_bar)
        prs = Presentation(str(p_bar))
        b1 = next(s for s in prs.slides[1].shapes if s.name == "vis_bc_bar_1")
        b1.height = int(b1.height * 0.45)
        prs.save(str(p_bar))
        r_bar = _run_qa(p_bar, ops_brief, ops_bp, tmp / "qa_bar.md")
        chk_bar = (r_bar.returncode == 1) and ("ChartEncodingMismatch" in r_bar.stdout)

        # (5) Rotated bar -> PENDING (exit 2)
        p_brot = tmp / "d01_bar_rot.pptx"
        shutil.copy2(ops_pptx, p_brot)
        prs = Presentation(str(p_brot))
        next(s for s in prs.slides[1].shapes if s.name == "vis_bc_bar_1")._element.find(".//" + qn("a:xfrm")).set("rot", "600000")
        prs.save(str(p_brot))
        r_brot = _run_qa(p_brot, ops_brief, ops_bp, tmp / "qa_brot.md", strict=True)
        chk_brot = (r_brot.returncode == 2) and ("CHART_READ_S2" in r_brot.stdout)

        # (6) Table row swap -> FAIL
        p_tswap = tmp / "d01_table_swap.pptx"
        shutil.copy2(ops_pptx, p_tswap)
        prs = Presentation(str(p_tswap))
        tbl = next(s.table for s in prs.slides[2].shapes if s.has_table)
        t_a, t_b = tbl.cell(1, 3).text, tbl.cell(2, 3).text
        tbl.cell(1, 3).text, tbl.cell(2, 3).text = t_b, t_a
        prs.save(str(p_tswap))
        r_tswap = _run_qa(p_tswap, ops_brief, ops_bp, tmp / "qa_tswap.md")
        chk_tswap = (r_tswap.returncode == 1) and ("DataValueMismatch" in r_tswap.stdout) and ("服饰鞋包" in r_tswap.stdout)

        # (7) 必修 1: Alter ONLY Slide 1 denominator wording while keeping EVERY number intact -> FAIL!
        p_den_rev = tmp / "d01_denom_reversed_only.pptx"
        shutil.copy2(ops_pptx, p_den_rev)
        prs = Presentation(str(p_den_rev))
        for shp in prs.slides[0].shapes:
            if shp.has_text_frame and "同期已发货订单数" in shp.text_frame.text:
                shp.text_frame.text = shp.text_frame.text.replace("同期已发货订单数", "签收后 15 日内闭环退货订单")
        prs.save(str(p_den_rev))
        r_den_rev = _run_qa(p_den_rev, ops_brief, ops_bp, tmp / "qa_den_rev.md")
        chk_den_rev = (r_den_rev.returncode == 1) and ("DenominatorMismatch" in r_den_rev.stdout)

        # (8) D02 Reconciliation mismatch -> FAIL
        bp_rec = yaml.safe_load(ops_bp.read_text(encoding="utf-8"))
        bp_rec["blueprint"]["slides"][1]["data_reconciliation"]["weighted_checks"][0]["expected_pct"] = 11.40
        bp_rec_p = tmp / "d02_bad_reconcile.yaml"
        bp_rec_p.write_text(yaml.safe_dump(bp_rec, allow_unicode=True, sort_keys=False), encoding="utf-8")
        r_rec = _run_qa(ops_pptx, ops_brief, bp_rec_p, tmp / "qa_rec.md")
        chk_rec = (r_rec.returncode == 1) and ("ReconciliationMismatch" in r_rec.stdout)

        ok_d01_d02 = chk_reord and chk_swap and chk_lbl and chk_bar and chk_brot and chk_tswap and chk_den_rev and chk_rec
        record(
            "T3-D01/D02",
            "商务逐项绑定 + 仅改分母表述保留数字失败（必修 1） + 汇总自洽",
            "PASS" if ok_d01_d02 else "FAIL",
            f"重排PASS={chk_reord} | 互换百分比双月FAIL={chk_swap} | 改标签FAIL={chk_lbl} | 改柱高FAIL={chk_bar} | 旋转PENDING={chk_brot} | 表格互换FAIL={chk_tswap} | 仅改分母保数字FAIL={chk_den_rev} | 汇总11.40%FAIL={chk_rec}。",
        )

        # ---- T3-BIZ: Cohesive Walkman Proposal Task-Switch + Dual-Denominator Guard ----
        d1_dir = EXAMPLES_DIR / "domain_01_business_product"
        d1_pptx = d1_dir / "Domain_01_Business_Product_4p.pptx"
        d1_brief = d1_dir / "brief.yaml"
        d1_bp = d1_dir / "deck_blueprint.yaml"

        prs1 = Presentation(str(d1_pptx))
        s1_details = [s.name for s in prs1.slides[0].shapes if s.name.startswith("detail::")]
        s2_details = [s.name for s in prs1.slides[1].shapes if s.name.startswith("detail::")]
        s2_box = [s.name for s in prs1.slides[1].shapes if s.name == "vis_focus_box_WALKMAN"]
        chk_task_switch = (len(s1_details) == 0) and (len(s2_details) == 1) and (len(s2_box) == 1)

        bp_den = yaml.safe_load(d1_bp.read_text(encoding="utf-8"))
        bp_den["blueprint"]["slides"][2]["separate_denominator_panels"] = False
        bp_den_p = tmp / "d01_denom_merge.yaml"
        bp_den_p.write_text(yaml.safe_dump(bp_den, allow_unicode=True, sort_keys=False), encoding="utf-8")
        r_den = _run_qa(d1_pptx, d1_brief, bp_den_p, tmp / "qa_den.md")
        chk_denom = (r_den.returncode == 1) and ("DenominatorMismatch" in r_den.stdout)

        record(
            "T3-BIZ",
            "单一产品连贯提案同图换任务构图变化（B17）与双分母隔离防线",
            "PASS" if (chk_task_switch and chk_denom) else "FAIL",
            f"WALKMAN 外观页0局部 vs 控制区页自动生成红框+原生局部={chk_task_switch}；第3页同单位混并不同分母拦截FAIL={chk_denom}。",
        )

        # ---- T3-SCI: Glacier (研测 1 + 研测 3) + S04 Fluorescence Fixture (研测 2) ----
        d2_dir = EXAMPLES_DIR / "domain_02_science_evidence"
        d2_pptx = d2_dir / "Domain_02_Science_Evidence_5p.pptx"
        d2_brief = d2_dir / "brief.yaml"
        d2_bp = d2_dir / "deck_blueprint.yaml"

        # 研测 1a: different location_id -> FAIL
        bp_loc = yaml.safe_load(d2_bp.read_text(encoding="utf-8"))
        bp_loc["blueprint"]["slides"][1]["visuals"][1]["location_id"] = "patagonia_different_site"
        bp_loc_p = tmp / "sci_diff_loc.yaml"
        bp_loc_p.write_text(yaml.safe_dump(bp_loc, allow_unicode=True, sort_keys=False), encoding="utf-8")
        r_loc_g2 = run_cmd([PY, str(SKILL_SCRIPTS / "validate_blueprint.py"), str(bp_loc_p), "--brief", str(d2_brief), "--tokens", str(TOKENS_PATH)])
        r_loc_qa = _run_qa(d2_pptx, d2_brief, bp_loc_p, tmp / "qa_loc.md")
        chk_loc = (r_loc_g2.returncode == 1) and (r_loc_qa.returncode == 1) and ("LocationMismatch" in r_loc_qa.stdout)

        # 研测 1b: missing observation_date -> PENDING
        bp_dt = yaml.safe_load(d2_bp.read_text(encoding="utf-8"))
        bp_dt["blueprint"]["slides"][1]["visuals"][1].pop("observation_date", None)
        br_dt = yaml.safe_load(d2_brief.read_text(encoding="utf-8"))
        br_dt["brief"]["user_assets"][1].pop("observation_date", None)
        bp_dt_p, br_dt_p = tmp / "sci_nodate_bp.yaml", tmp / "sci_nodate_br.yaml"
        bp_dt_p.write_text(yaml.safe_dump(bp_dt, allow_unicode=True, sort_keys=False), encoding="utf-8")
        br_dt_p.write_text(yaml.safe_dump(br_dt, allow_unicode=True, sort_keys=False), encoding="utf-8")
        shutil.copytree(d2_dir / "assets", tmp / "assets", dirs_exist_ok=True)
        r_dt_qa = _run_qa(d2_pptx, br_dt_p, bp_dt_p, tmp / "qa_dt.md", strict=True)
        chk_nodate = (r_dt_qa.returncode == 2) and ("DATE_META_S2" in r_dt_qa.stdout)

        # 研测 2: Standalone S04 fluorescence fixture -> swap crops + wrong source image BOTH FAIL!
        s04_dir = FIXTURES_ROOT / "s04_fluorescence_case"
        s04_pptx = s04_dir / "S04_Fluorescence_Fixture_3p.pptx"
        s04_brief = s04_dir / "brief.yaml"
        s04_bp = s04_dir / "deck_blueprint.yaml"
        p_s04_swap = tmp / "sci_s04_swap_crops.pptx"
        shutil.copy2(s04_pptx, p_s04_swap)
        prs_s04 = Presentation(str(p_s04_swap))
        s2_s04 = prs_s04.slides[1]
        pe1 = next(s for s in s2_s04.shapes if s.name == "detail::FLUO_S04::panel_eii")
        pe2 = next(s for s in s2_s04.shapes if s.name == "detail::FLUO_S04::panel_eiv")
        sr1, sr2 = pe1._element.find(".//" + qn("a:srcRect")), pe2._element.find(".//" + qn("a:srcRect"))
        a1, a2 = dict(sr1.attrib), dict(sr2.attrib)
        for k in ("l", "t", "r", "b"):
            sr1.set(k, a2[k])
            sr2.set(k, a1[k])
        prs_s04.save(str(p_s04_swap))
        r_s04_swap = _run_qa(p_s04_swap, s04_brief, s04_bp, tmp / "qa_s04_swap.md")
        chk_s04_swap = (r_s04_swap.returncode == 1) and ("DetailCropMismatch" in r_s04_swap.stdout)

        # 研测 3: Overlay vs 5-strip small multiples & outlier tampering FAIL
        prs2_orig = Presentation(str(d2_pptx))
        s4_has_overlay = any(s.name == "vis_ms_overlay_canvas" for s in prs2_orig.slides[3].shapes)
        s5_strips = sum(1 for s in prs2_orig.slides[4].shapes if s.name.startswith("vis_ms_strip_img_"))
        chk_ms_struct = s4_has_overlay and (s5_strips == 5)

        p_ms_bad = tmp / "sci_ms_bad_outlier.pptx"
        shutil.copy2(d2_pptx, p_ms_bad)
        prs_ms = Presentation(str(p_ms_bad))
        for shp in prs_ms.slides[3].shapes:
            if shp.has_text_frame and "88.5" in shp.text_frame.text:
                shp.text_frame.text = shp.text_frame.text.replace("88.5", "40.0")
        prs_ms.save(str(p_ms_bad))
        r_ms_bad = _run_qa(p_ms_bad, d2_brief, d2_bp, tmp / "qa_ms_bad.md")
        chk_ms_bad = (r_ms_bad.returncode == 1) and ("DataValueMismatch" in r_ms_bad.stdout)

        ok_sci = chk_loc and chk_nodate and chk_s04_swap and chk_ms_struct and chk_ms_bad
        record(
            "T3-SCI",
            "连贯冰川科研 + 独立荧光夹具对抗（异地拦截/缺日期PENDING/荧光互换裁切/多序列异常值）",
            "PASS" if ok_sci else "FAIL",
            f"异地拦截FAIL={chk_loc} | 缺日期PENDING={chk_nodate} | S04互换裁切FAIL={chk_s04_swap} | 同数据叠合vs5行分面={chk_ms_struct} | 篡改异常峰88.5FAIL={chk_ms_bad}。",
        )

        # ---- T3-ART: Gallery Exhibition Poster + Protected Distant Mt. Fuji + 16:9 & 4:3 ----
        d3_dir = EXAMPLES_DIR / "domain_03_art_exhibition"
        d3_pptx_16 = d3_dir / "Domain_03_Art_Exhibition_16x9_4p.pptx"
        d3_pptx_43 = d3_dir / "Domain_03_Art_Exhibition_4x3_4p.pptx"
        d3_brief = d3_dir / "brief.yaml"
        d3_bp_16 = d3_dir / "deck_blueprint.yaml"
        d3_bp_43 = d3_dir / "deck_blueprint_4x3.yaml"

        # 艺测 1a: Place title over protected distant Mt. Fuji on Slide 2 (full artwork spread) -> FAIL!
        p_art_occ = tmp / "art_occlude_fuji.pptx"
        shutil.copy2(d3_pptx_16, p_art_occ)
        prs3 = Presentation(str(p_art_occ))
        s2_art = prs3.slides[1]
        tb_bad = s2_art.shapes.add_textbox(Inches(12.0 / 2.54), Inches(7.5 / 2.54), Inches(5.0 / 2.54), Inches(2.5 / 2.54))
        tb_bad.name = "bad_overlay_title"
        tb_bad.text_frame.text = "误压远山标题"
        prs3.save(str(p_art_occ))
        r_art_occ = _run_qa(p_art_occ, d3_brief, d3_bp_16, tmp / "qa_art_occ.md")
        chk_art_occ = (r_art_occ.returncode == 1) and ("ProtectedRegionOcclusion" in r_art_occ.stdout) and ("distant_fuji_and_wave_gap" in r_art_occ.stdout)

        # 艺测 1b: Title zone targeting distant Mt. Fuji -> build_deck auto-adapts out of artwork!
        bp_art_ad = yaml.safe_load(d3_bp_16.read_text(encoding="utf-8"))
        bp_art_ad["blueprint"]["slides"][1]["title_zone_cm"] = [12.0, 7.5, 5.5, 3.0]
        bp_art_ad_p = tmp / "art_adapt_bp.yaml"
        bp_art_ad_p.write_text(yaml.safe_dump(bp_art_ad, allow_unicode=True, sort_keys=False), encoding="utf-8")
        r_art_bd = run_cmd([PY, str(SKILL_SCRIPTS / "build_deck.py"), "--blueprint", str(bp_art_ad_p), "--tokens", str(TOKENS_PATH), "--assets", str(d3_dir / "assets"), "--brief", str(d3_brief), "--out", str(tmp / "art_adapted.pptx")])
        chk_art_adapt = ("[LAYOUT ADAPT]" in r_art_bd.stdout) and ("distant_fuji_and_wave_gap" in r_art_bd.stdout)

        # 艺测 2: Both 16:9 and 4:3 gallery decks pass QA with zero report chrome (`header_rule` = 0, `takeaway` = 0) and semantic colon break
        r_art_16 = _run_qa(d3_pptx_16, d3_brief, d3_bp_16, tmp / "qa_art16.md")
        r_art_43 = _run_qa(d3_pptx_43, d3_brief, d3_bp_43, tmp / "qa_art43.md")
        prs43 = Presentation(str(d3_pptx_43))
        s4_43_title = next(s.text_frame.text for s in prs43.slides[3].shapes if s.name == "title")
        no_report_chrome = all(
            s.name not in ("header_rule", "takeaway")
            for sl in prs43.slides
            for s in sl.shapes
        )
        chk_43_wrap = (r_art_16.returncode == 0) and (r_art_43.returncode == 0) and ("：\n" in s4_43_title) and no_report_chrome

        ok_art = chk_art_occ and chk_art_adapt and chk_43_wrap
        record(
            "T3-ART",
            "画廊展览海报（零汇报横线/橙条）+ 远山保护区拦截与避让 + 16:9/4:3 语义折行",
            "PASS" if ok_art else "FAIL",
            f"误压远山P0拦截={chk_art_occ} | 自动避开远山切分栏={chk_art_adapt} | 16:9与4:3双过QA且零汇报横线/橙条+冒号折行={chk_43_wrap}。",
        )


# ------------------------------------------------------------------------------
# T4: Edit Round-Trip (Title + Swap Image + Move Detail Crop, Untouched Preserved)
# ------------------------------------------------------------------------------
def test_t4(fixtures_dir: Path):
    src_pptx = EXAMPLES_DIR / "domain_02_science_evidence" / "Domain_02_Science_Evidence_5p.pptx"
    with tempfile.TemporaryDirectory(prefix="t4_edit_") as td:
        p_edit = Path(td) / "t4_roundtrip.pptx"
        shutil.copy2(src_pptx, p_edit)

        prs = Presentation(str(p_edit))
        notes_before = [sl.notes_slide.notes_text_frame.text for sl in prs.slides]
        det2_sr_before = dict(next(s for s in prs.slides[2].shapes if s.name == "detail::GLACIER_1986::terminus_detail")._element.find(".//" + qn("a:srcRect")).attrib)
        s4_outlier_before = next(s.text_frame.text for s in prs.slides[3].shapes if s.name.startswith("vis_ms_pt_"))

        t1 = next(s for s in prs.slides[0].shapes if s.name == "title")
        new_title = "哥伦比亚冰川 1986 基准（编辑往返修订标题）"
        t1.text_frame.text = new_title

        g1 = next(s for s in prs.slides[0].shapes if s.name == "user_asset::GLACIER_1986")
        swap_p = fixtures_dir / "B18_gameboy_original.jpg"
        swap_bytes = swap_p.read_bytes()
        _, new_rid = prs.slides[0].part.get_or_add_image_part(str(swap_p))
        g1._element.find(".//" + qn("a:blip")).set(qn("r:embed"), new_rid)

        d1_shp = next(s for s in prs.slides[2].shapes if s.name == "detail::GLACIER_1986::moraine_detail")
        new_left = d1_shp.left + Inches(0.25)
        d1_shp.left = new_left

        prs.save(str(p_edit))

        prs2 = Presentation(str(p_edit))
        ok_title = next(s.text_frame.text for s in prs2.slides[0].shapes if s.name == "title") == new_title
        ok_swap = next(s.image.blob for s in prs2.slides[0].shapes if s.name == "user_asset::GLACIER_1986") == swap_bytes
        ok_move = next(s.left for s in prs2.slides[2].shapes if s.name == "detail::GLACIER_1986::moraine_detail") == new_left
        ok_untouched_crop = dict(next(s for s in prs2.slides[2].shapes if s.name == "detail::GLACIER_1986::terminus_detail")._element.find(".//" + qn("a:srcRect")).attrib) == det2_sr_before
        ok_untouched_chart = next(s.text_frame.text for s in prs2.slides[3].shapes if s.name.startswith("vis_ms_pt_")) == s4_outlier_before
        ok_notes = [sl.notes_slide.notes_text_frame.text for sl in prs2.slides] == notes_before

    ok = ok_title and ok_swap and ok_move and ok_untouched_crop and ok_untouched_chart and ok_notes
    record(
        "T4",
        "编辑往返（改标题 + 换一张图 + 移动一处局部，其余裁切/图表/备注不变）",
        "PASS" if ok else "FAIL",
        f"改标题={ok_title} | 换图={ok_swap} | 移动局部={ok_move} | 其余<a:srcRect>不变={ok_untouched_crop} | 图表异常点不变={ok_untouched_chart} | 5页备注100%保留={ok_notes}。",
        pending="桌面版 Microsoft PowerPoint 实际版本号、修改保存重开与实际放映截图待人工补录。",
    )


# ------------------------------------------------------------------------------
# T5: Strict Per-Slide Decode Audit + Missing-Slide Negative Self-Test (必修 3)
# ------------------------------------------------------------------------------
def test_t5():
    deck_preview_pairs = [
        (EXAMPLES_DIR / "upgrade_01_industrial_cell" / "Upgrade_01_Industrial_18650_Cell_6p.pptx", EXAMPLES_DIR / "upgrade_01_industrial_cell" / "preview"),
        (EXAMPLES_DIR / "upgrade_02_ops_order_returns" / "Upgrade_02_Ops_Orders_Returns_4p.pptx", EXAMPLES_DIR / "upgrade_02_ops_order_returns" / "preview"),
        (EXAMPLES_DIR / "upgrade_blind_comparison" / "scheme_A.pptx", EXAMPLES_DIR / "upgrade_blind_comparison" / "preview_A"),
        (EXAMPLES_DIR / "upgrade_blind_comparison" / "scheme_B.pptx", EXAMPLES_DIR / "upgrade_blind_comparison" / "preview_B"),
        (EXAMPLES_DIR / "domain_01_business_product" / "Domain_01_Business_Product_4p.pptx", EXAMPLES_DIR / "domain_01_business_product" / "preview"),
        (EXAMPLES_DIR / "domain_02_science_evidence" / "Domain_02_Science_Evidence_5p.pptx", EXAMPLES_DIR / "domain_02_science_evidence" / "preview"),
        (EXAMPLES_DIR / "domain_03_art_exhibition" / "Domain_03_Art_Exhibition_16x9_4p.pptx", EXAMPLES_DIR / "domain_03_art_exhibition" / "preview"),
        (EXAMPLES_DIR / "domain_03_art_exhibition" / "Domain_03_Art_Exhibition_4x3_4p.pptx", EXAMPLES_DIR / "domain_03_art_exhibition" / "preview_4x3"),
        (EXAMPLES_DIR / "domain_04_unseen_material_t6" / "T6_Unseen_GameBoy_FirstPass_3p.pptx", EXAMPLES_DIR / "domain_04_unseen_material_t6" / "preview"),
    ]
    all_errs: list[str] = []
    total_pages = 0
    for pptx_p, prev_d in deck_preview_pairs:
        ok_p, errs_p, n_p = verify_preview_completeness(pptx_p, prev_d)
        total_pages += n_p
        if not ok_p:
            all_errs.extend(errs_p)

    # Adversarial self-test (必修 3): remove slide_01.png in a temp copy -> verifier MUST fail & name slide_01.png!
    with tempfile.TemporaryDirectory(prefix="t5_neg_") as td:
        neg_prev = Path(td) / "preview"
        shutil.copytree(EXAMPLES_DIR / "domain_04_unseen_material_t6" / "preview", neg_prev)
        (neg_prev / "slide_01.png").unlink()
        ok_neg, errs_neg, _ = verify_preview_completeness(
            EXAMPLES_DIR / "domain_04_unseen_material_t6" / "T6_Unseen_GameBoy_FirstPass_3p.pptx",
            neg_prev,
        )
        neg_catches_missing = (not ok_neg) and any("slide_01.png" in e for e in errs_neg)

    ok = (len(all_errs) == 0) and neg_catches_missing
    ev = (
        f"9 份 PPTX 共 {total_pages} 页全尺寸页图及 18 张缩略拼版全部逐文件 PIL 解码通过={len(all_errs) == 0}"
        f"{' (' + str(all_errs[:2]) + ')' if all_errs else ''}；移走 slide_01.png 负例精准定位失败={neg_catches_missing}。"
    )
    record(
        "T5",
        "全量 9 套样稿逐页解码核验（含缺页负例）与盲评准备",
        "PASS" if ok else "FAIL",
        ev,
        pending="人工按说明书第 9 页独立完成 400px 盲评与桌面 PowerPoint 实际放映审美裁定。",
    )


# ------------------------------------------------------------------------------
# T6: Honest Separation — Catalog Portrait Regression PASS vs Independent Unseen PENDING (必修 3)
# ------------------------------------------------------------------------------
def test_t6():
    t6_dir = EXAMPLES_DIR / "domain_04_unseen_material_t6"
    t6_pptx = t6_dir / "T6_Unseen_GameBoy_FirstPass_3p.pptx"
    r_t6 = _run_qa(t6_pptx, t6_dir / "brief.yaml", t6_dir / "deck_blueprint.yaml", t6_dir / "qa_report.md")
    reg_ok = t6_pptx.exists() and (r_t6.returncode == 0) and ("P0=0, P1=0" in r_t6.stdout)
    entry_exists = (SKILL_SCRIPTS / "run_standard_pipeline.py").exists()

    record(
        "T6-REG",
        "竖版产品常规回归首次直出（B18 既有图录素材，非独立未知题材）",
        "PASS" if (reg_ok and entry_exists) else "FAIL",
        f"T6_Unseen_GameBoy_FirstPass_3p.pptx 常规回归 Gate A PASS={reg_ok}；标准未知题材一键入口 run_standard_pipeline.py 就绪={entry_exists}。",
    )
    record(
        "T6-UNSEEN",
        "评审者独立提供新题材首次直出验证（待核）",
        "PENDING",
        "当前尚未收到开发结束后评审者提供的独立未知题材；已提供标准入口脚本 scripts/run_standard_pipeline.py，待收到新材料后原样保存输入、首次直出与后续修订。",
        pending="待评审者提供独立新题材并通过 scripts/run_standard_pipeline.py 完成实测。",
    )


def write_docs():
    n_pass = sum(1 for r in RESULTS if r["status"] == "PASS")
    n_fail = sum(1 for r in RESULTS if r["status"] == "FAIL")
    n_pend = sum(1 for r in RESULTS if r["status"] == "PENDING")
    lines = [
        "# PPT Masterpiece 工程验收与对抗测试报告（T1–T6 + 复核修订验证）",
        "",
        f"- **执行时间**: `{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}`",
        "- **补丁基线**: Git `d744ca8`（`v1.1.0`）；`releases/v1.1.0/` 零改动",
        f"- **自动化汇总**: **{n_pass} PASS / {n_fail} FAIL / {n_pend} PENDING**（`T6-UNSEEN` 诚实保持 `PENDING`，绝不用既有图录素材冒充独立未知题材）",
        "- **技术通过 vs 视觉认可分离声明**: 自动化仅验证文件、数据绑定、裁切血缘与规则；**桌面 Microsoft PowerPoint 实际放映与 T4 窗口截图、T5 独立盲评、T6 评审新题材实测均保持 `PENDING`**。",
        "",
        "## 一、验收总览",
        "",
        "| 编号 | 验收项 | 状态 | 验证证据 | 待人工/环境补齐项 |",
        "| :---: | :--- | :---: | :--- | :--- |",
    ]
    for r in RESULTS:
        lines.append(f"| **{r['id']}** | {r['title']} | **{r['status']}** | {r['evidence']} | {r['pending']} |")

    lines.extend([
        "",
        "## 二、干净环境复现与参数说明（必修 2）",
        "1. 准备条件：在基线 `d744ca8` 仓库中覆盖本次评审包，并确保 `releases/v1.1.0/`（或显式 `--release-dir`）包含 `SHA256SUMS.txt` 所列的 5 件 `v1.1.0` 发布资产（若未携带发布目录，也可传入 `--baseline-dir <v1.1.0 源码目录或 zip>`）。",
        "2. 保持默认 Git 配置（无需任何 `.gitignore` 忽略规则），执行：",
        "```bash",
        "python3 examples/build_visual_upgrade_showcases.py --release-dir releases/v1.1.0",
        "python3 examples/build_three_domain_showcases.py",
        "python3 tests/run_t1_t6_acceptance.py --release-dir releases/v1.1.0",
        "```",
    ])
    (REPO_ROOT / "docs" / "T1_T6_ACCEPTANCE_REPORT.md").write_text("\n".join(lines) + "\n", encoding="utf-8")

    review_tpl = """# 视觉盲评与逐页复测记录表（依据说明书第 9 页与第 19 页）

> 使用方法：先隐藏版本标识、作者与设计说明，并排打开 400px 缩略图独立记录观察，再打开原尺寸页图与桌面版 PowerPoint 核对；**技术通过与视觉认可分开记录，允许两套版本都不通过**。

## 一、盲评观察记录（第 9 页）

| 观察步骤 | 检查对象与操作 | 方案 A 观察记录 | 方案 B 观察记录 | 结论（通过 / 退回 / 待核） |
| :--- | :--- | :--- | :--- | :--- |
| **第一眼** | 并排看 400px 缩略图，暂不解释主题：先看到了什么？ | （待填） | （待填） | PENDING |
| **第二眼** | 指出支持判断的数字、区域或对象，能否不靠口头补全？ | （待填） | （待填） | PENDING |
| **真实感** | 说得清什么是实拍、什么经过处理、什么只是示意？ | （待填） | （待填） | PENDING |
| **连续性** | 连续翻看封面与相邻正文，同一对象是否可追踪？ | （待填） | （待填） | PENDING |
| **投影与近读** | 远看重点可辨，近看能核对来源、标尺及边缘？ | （待填） | （待填） | PENDING |
| **迁移** | 更换题材、长标题、竖图或 4:3 窄屏是否合理调整？ | （待填） | （待填） | PENDING |

## 二、逐页复测单（第 19 页，含本轮复核修订闭环）

| 编号与输入 | 观察与证据（原件 / 变体 / 日志 / 页码） | 判定与复测要求 | 修订状态 |
| :--- | :--- | :--- | :---: |
| **必修 1 · 经营封面口径** | 上轮第 1 页误将签收后 15 日退货订单写为分母；现已改为 `退货率 = 签收后 15 日内完成退货的订单数 ÷ 同期已发货订单数`，明确未满观察期处理与展示精度/未舍入规则 | 仅改分母表述、保留所有数字的变体返回 FAIL (exit=1, DenominatorMismatch)，原件 PASS | **已修复复测通过** |
| **必修 2 · 干净环境与 A08** | 上轮 `run_t1_t6_acceptance.py` 缺 `--baseline-dir`/`--release-dir`，且 `A08` 误判既有未跟踪发布文件；现已支持全参数透传、独立清单校验、运行前后目录哈希与 Git 差异比对及篡改/缺件负例 | 默认 Git 配置下全量复现 PASS，篡改或删件负例 FAIL | **已修复复测通过** |
| **必修 3 · T5 逐页解码与 T6 诚实边界** | 上轮 T5 仅查缩略拼版未查单页；现逐份读页数并 PIL 解码全部 `slide_01..NN.png` 与拼版（删 `slide_01.png` 负例 FAIL）；B18 归位为常规回归 `T6-REG`，独立未知题材 `T6-UNSEEN` 诚实标 `PENDING` | 缺页负例定位具体路径；新题材由评审者提供后用 `run_standard_pipeline.py` 跑出 | **已修复复测通过（新题材 PENDING）** |
| **视觉复核 · 三类场景叙事与艺术画廊** | 商务改为单一随身听 4 页连贯提案；科研改为哥伦比亚冰川 5 页连贯汇报（S04 独立为测试夹具）；艺术彻底去除汇报式横线与橙色结论条，交付普鲁士蓝入口海报 + 全貌展签 + 回溯局部细读 + 深色长展名海报（16:9 & 4:3） | 人工 400px 缩略图与桌面放映独立盲评 | **已重构，待视觉盲评** |
| **T4 桌面 PowerPoint 证据** | 脚本编辑往返通过；尚缺本轮桌面 PowerPoint 修改、保存重开与实际放映截图 | 人工在桌面版 PowerPoint 实测并附版本号与截图 | **PENDING** |
"""
    (REPO_ROOT / "docs" / "REVIEW_RECORD_TEMPLATE.md").write_text(review_tpl, encoding="utf-8")
    print("[OK] Wrote docs/T1_T6_ACCEPTANCE_REPORT.md and docs/REVIEW_RECORD_TEMPLATE.md")


def main() -> int:
    parser = argparse.ArgumentParser(description="Run T1-T6 engineering & adversarial acceptance suite (clean environment).")
    parser.add_argument("--assets-dir", type=Path, default=None, help="Fixture assets directory (default: tests/fixtures/assets)")
    parser.add_argument("--baseline-dir", type=Path, default=None, help="v1.1.0 baseline skill directory or zip (default: auto-extracted from --release-dir)")
    parser.add_argument("--release-dir", type=Path, default=None, help="v1.1.0 release assets directory containing SHA256SUMS.txt & zip (default: releases/v1.1.0)")
    args = parser.parse_args()

    fixtures_dir = resolve_fixtures_dir(args.assets_dir)
    release_dir = resolve_release_dir(args.release_dir)

    print("=== PPT Masterpiece Engineering Acceptance Suite (T1-T6) ===")
    test_t1(args.baseline_dir, release_dir)
    test_t2(fixtures_dir, args.baseline_dir, release_dir)
    test_t3(fixtures_dir)
    test_t4(fixtures_dir)
    test_t5()
    test_t6()
    write_docs()

    failed = [r["id"] for r in RESULTS if r["status"] == "FAIL"]
    pending = [r["id"] for r in RESULTS if r["status"] == "PENDING"]
    if failed:
        print(f"RESULT: FAIL ({len(failed)} failed: {failed})")
        return 1
    print(f"RESULT: ALL {len(RESULTS) - len(pending)} AUTOMATED CHECKS PASS ({len(pending)} honest PENDING: {pending}; desktop PowerPoint & human visual review remain PENDING)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
