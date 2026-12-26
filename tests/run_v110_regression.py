#!/usr/bin/env python3
"""
PPT Masterpiece v1.1.0 Mandatory Regression Test Suite (T01–T07).
Executes every single release-blocking test case from Page 5 of the v1.1.0 Dev Spec
and generates `releases/v1.1.0/TEST_REPORT_v1.1.0.md`.
"""

import copy
import hashlib
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path
from PIL import Image
import yaml
from pptx import Presentation
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn

ROOT = Path(__file__).resolve().parent.parent
SKILL = ROOT / "editorial-sci-slides"
RELEASES = ROOT / "releases/v1.1.0"
PY = sys.executable

# Personal information patterns that must NEVER appear in public v1.1.0 release artifacts
PII_PATTERNS = [
    r"/(?:Users|home)/[A-Za-z0-9_.-]+/",
    r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}",
] + [re.escape(name) for name in os.getenv("PRIVATE_NAMES", "").split(",") if name]

def run(cmd, env=None, cwd=None):
    merged_env = os.environ.copy()
    if env:
        merged_env.update(env)
    return subprocess.run(cmd, capture_output=True, text=True, env=merged_env, cwd=cwd)


def make_6_slide_pptx(out_path: Path):
    """Build a clean 6-slide PPTX for T01/T02 tests."""
    ex2_bp = yaml.safe_load((ROOT / "examples/02_glacier_climate/deck_blueprint.yaml").open())
    bp6 = copy.deepcopy(ex2_bp)
    bp6["slides"] = bp6["slides"][:5] + [bp6["slides"][-1]]
    for idx, s in enumerate(bp6["slides"], 1):
        s["slide_number"] = idx
    tmp_bp = out_path.parent / "bp6.yaml"
    tmp_bp.write_text(yaml.safe_dump(bp6, allow_unicode=True), encoding="utf-8")
    r = run([
        PY, str(SKILL / "scripts/build_deck.py"),
        "--blueprint", str(tmp_bp),
        "--tokens", str(SKILL / "resources/theme_tokens.yaml"),
        "--assets", str(ROOT / "examples/02_glacier_climate/assets"),
        "--out", str(out_path),
    ])
    assert r.returncode == 0, r.stderr
    assert len(Presentation(str(out_path)).slides) == 6
    return out_path


def test_T01(tmp: Path) -> str:
    """T01: Same 6-slide PPTX tested simultaneously with slide_count=6 (PASS) and slide_count=99 (FAIL)."""
    pptx = make_6_slide_pptx(tmp / "t01_6slides.pptx")
    brief = {
        "mode": "custom",
        "meta": {"project_id": "t01", "title": "T01", "context_label": "T", "deck_type": "course_report", "language": "zh", "target_slides": {"min": 6, "max": 6}, "duration_min": 5, "audience": "t"},
        "narrative": {"central_hook": "h", "take_home_message": "m", "story_beats": [{"beat": 1, "purpose": "a"}, {"beat": 2, "purpose": "b"}, {"beat": 3, "purpose": "c"}]},
        "ground_truth_ledger": [{"id": "E1", "epistemic_tag": "VERIFIED_DATA", "claim": "c", "source": "s"}],
        "acceptance_criteria": [
            {"id": "AC_OK", "rule": "必须恰好有 6 页", "check_type": "auto", "check": "slide_count", "expected": 6},
            {"id": "AC_BAD", "rule": "必须恰好有 99 页", "check_type": "auto", "check": "slide_count", "expected": 99},
        ],
    }
    bp = tmp / "t01_brief.yaml"
    bp.write_text(yaml.safe_dump(brief, allow_unicode=True), encoding="utf-8")
    rep = tmp / "t01_report.md"
    res = run([PY, str(SKILL / "scripts/qa_audit.py"), "--pptx", str(pptx), "--tokens", str(SKILL / "resources/theme_tokens.yaml"), "--brief", str(bp), "--report", str(rep)])
    txt = rep.read_text(encoding="utf-8")
    assert res.returncode == 1, f"T01 expected non-zero exit on AC_BAD FAIL, got {res.returncode}"
    assert "AC_OK" in txt and "期望 6，实际 6，结果 PASS" in txt and "| **PASS** |" in txt
    assert "AC_BAD" in txt and "期望 99，实际 6，结果 FAIL" in txt and "| **FAIL** |" in txt
    return "6 页 PPTX 同时检验 `slide_count=6`（PASS）与 `slide_count=99`（FAIL），两项独立给出准确证据且整体返回非零退出码 1。"


def test_T02(tmp: Path) -> str:
    """T02: Unknown check, legacy free-text rule, and manual check MUST ALL be PENDING (never auto-pass)."""
    pptx = make_6_slide_pptx(tmp / "t02_6slides.pptx")
    brief = {
        "mode": "custom",
        "meta": {"project_id": "t02", "title": "T02", "context_label": "T", "deck_type": "course_report", "language": "zh", "target_slides": {"min": 6, "max": 6}, "duration_min": 5, "audience": "t"},
        "narrative": {"central_hook": "h", "take_home_message": "m", "story_beats": [{"beat": 1, "purpose": "a"}, {"beat": 2, "purpose": "b"}, {"beat": 3, "purpose": "c"}]},
        "ground_truth_ledger": [{"id": "E1", "epistemic_tag": "VERIFIED_DATA", "claim": "c", "source": "s"}],
        "acceptance_criteria": [
            {"id": "AC_UNK", "rule": "未知检查项测试", "check_type": "auto", "check": "magic_unknown_check", "expected": 1},
            {"id": "AC_LEGACY", "rule": "旧版自由文本规则：风格必须优雅大气", "check_type": "auto"},
            {"id": "AC_MANUAL", "rule": "人工核对口播与逻辑流畅度", "check_type": "manual"},
        ],
    }
    bp = tmp / "t02_brief.yaml"
    bp.write_text(yaml.safe_dump(brief, allow_unicode=True), encoding="utf-8")
    rep = tmp / "t02_report.md"
    res = run([PY, str(SKILL / "scripts/qa_audit.py"), "--pptx", str(pptx), "--tokens", str(SKILL / "resources/theme_tokens.yaml"), "--brief", str(bp), "--report", str(rep), "--strict-final"])
    txt = rep.read_text(encoding="utf-8")
    assert res.returncode == 2, f"T02 --strict-final expected exit 2 (PENDING), got {res.returncode}"
    assert "- **Status**: **FINAL QUALIFIED" not in txt
    assert "PENDING MANUAL/VISUAL REVIEW" in txt
    assert txt.count("| **PENDING** |") == 3, f"Expected 3 PENDING rows in T02:\n{txt}"
    assert "不支持的检查项" in txt and "旧版纯文字规则" in txt and "人工/视觉复核项" in txt
    return "未知检查项、旧版纯文字规则与人工检查项均标记 `PENDING`（3/3），报告明确解释原因且 `--strict-final` 阻止签发最终通过。"


def test_T03(tmp: Path) -> str:
    """T03: Mutate Lotus custom deck (delete verbatim, swap outline chapters, crop mandatory image) -> all 3 caught; restore -> all PASS."""
    ex3 = ROOT / "examples/03_lotus_bionics_custom"
    orig_pptx = ex3 / "Lotus_Bionics_Custom_8p.pptx"
    mut_pptx = tmp / "t03_mutated.pptx"
    shutil.copy2(orig_pptx, mut_pptx)

    prs = Presentation(str(mut_pptx))
    # 1. Remove verbatim phrase "Cassie-Baxter" from every slide
    for sld in prs.slides:
        for shp in sld.shapes:
            if shp.has_text_frame:
                for p in shp.text_frame.paragraphs:
                    for r in p.runs:
                        if "Cassie-Baxter" in r.text:
                            r.text = r.text.replace("Cassie-Baxter", "MODIFIED_TERM")
    # 2. Swap titles of Slide 4 (微纳结构) and Slide 5 (仿生应用) to create outline_order inversion
    t4 = next(s for s in prs.slides[3].shapes if s.name == "title")
    t5 = next(s for s in prs.slides[4].shapes if s.name == "title")
    orig_t4, orig_t5 = t4.text, t5.text
    t4.text, t5.text = orig_t5, orig_t4
    # 3. Inject crop (a:srcRect) & aspect distortion onto mandatory asset A1 on Slide 4
    pic_a1 = next(s for s in prs.slides[3].shapes if s.name == "user_asset::A1")
    pic_a1.width = int(pic_a1.width * 1.25)
    blipFill = pic_a1._element.find(qn("p:blipFill"))
    blipFill.append(parse_xml('<a:srcRect xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" l="12000" r="12000"/>'))
    prs.save(str(mut_pptx))

    rep_bad = tmp / "t03_bad.md"
    res_bad = run([
        PY, str(SKILL / "scripts/qa_audit.py"),
        "--pptx", str(mut_pptx),
        "--tokens", str(ex3 / "effective_tokens.yaml"),
        "--brief", str(ex3 / "brief.yaml"),
        "--template-profile", str(ex3 / "template_profile.yaml"),
        "--report", str(rep_bad),
    ])
    txt_bad = rep_bad.read_text(encoding="utf-8")
    assert res_bad.returncode == 1
    assert "缺失原句" in txt_bad and "Cassie-Baxter" in txt_bad
    assert "章节倒序" in txt_bad
    assert "被裁切 srcRect" in txt_bad and "宽高比畸变" in txt_bad

    # Restore (verify clean original passes all 4 structured ACs)
    rep_ok = tmp / "t03_restored.md"
    res_ok = run([
        PY, str(SKILL / "scripts/qa_audit.py"),
        "--pptx", str(orig_pptx),
        "--tokens", str(ex3 / "effective_tokens.yaml"),
        "--brief", str(ex3 / "brief.yaml"),
        "--template-profile", str(ex3 / "template_profile.yaml"),
        "--report", str(rep_ok),
        "--visual-verified",
    ])
    txt_ok = rep_ok.read_text(encoding="utf-8")
    assert res_ok.returncode == 0
    assert "FINAL QUALIFIED (PASS" in txt_ok and txt_ok.count("| **PASS** |") == 4
    return "注入删除原句、章节倒序、裁切+拉伸必选图 3 项异常全部精准定位并 FAIL；恢复后 4/4 结构化验收项全绿 PASS。"


def test_T04(tmp: Path) -> str:
    """T04: Verify Preset Mode EA fonts (Heiti title + Songti body) AND Custom Mode custom EA font + emblem protection."""
    # Check Preset Mode (Example 1)
    prs_pre = Presentation(str(ROOT / "examples/01_battery_materials/Battery_Materials_Research_12p.pptx"))
    title_eas, body_eas = set(), set()
    for sld in prs_pre.slides:
        for shp in sld.shapes:
            if not shp.has_text_frame:
                continue
            for r_el in shp._element.xpath(".//a:r"):
                t = r_el.findtext(qn("a:t")) or ""
                if not re.search(r"[\u4e00-\u9fff]", t):
                    continue
                rPr = r_el.find(qn("a:rPr"))
                ea = rPr.find(qn("a:ea")) if rPr is not None else None
                assert ea is not None and ea.get("typeface"), f"Missing <a:ea> on preset shape {shp.name}"
                if shp.name in ("title", "cover_title"):
                    title_eas.add(ea.get("typeface"))
                elif shp.name.startswith(("copy_line_", "kpi_line_", "left_line_", "col_0_i_")):
                    body_eas.add(ea.get("typeface"))
    assert "SimHei" in title_eas, f"Expected Heiti in preset titles, got {title_eas}"
    assert "SimSun" in body_eas, f"Expected Songti SC in preset body, got {body_eas}"

    # Check Custom Mode (Example 3: custom font + protected emblem non-overlap)
    ex3 = ROOT / "examples/03_lotus_bionics_custom"
    prs_cus = Presentation(str(ex3 / "Lotus_Bionics_Custom_8p.pptx"))
    cus_eas = set()
    for sld in prs_cus.slides:
        for shp in sld.shapes:
            for r_el in shp._element.xpath(".//a:r"):
                if re.search(r"[\u4e00-\u9fff]", r_el.findtext(qn("a:t")) or ""):
                    ea = r_el.find(qn("a:rPr")).find(qn("a:ea"))
                    if ea is not None and ea.get("typeface"):
                        cus_eas.add(ea.get("typeface"))
    assert "STHeiti" in cus_eas and "Songti SC" in cus_eas
    qa3 = (ex3 / "qa_report.md").read_text(encoding="utf-8")
    assert "ProtectedZone" not in qa3
    return f"预设模式东亚字体 `<a:ea>` 校验通过（标题 {sorted(title_eas)} / 正文 {sorted(body_eas)}）；自定义模式字体生效且实验室徽标保护区零遮挡。"


def test_T05(tmp: Path) -> str:
    """T05: install.sh on path with SPACES: initial install, refuse duplicate, --upgrade backup, copy failure safety, sibling untouched."""
    ws = tmp / "my workspace with spaces"
    sibling = ws / ".agents/skills/other-skill"
    sibling.mkdir(parents=True)
    (sibling / "keep.txt").write_text("do-not-touch", encoding="utf-8")

    # 1. First install
    r1 = run(["bash", str(ROOT / "install.sh"), "--target", "workspace", "--dir", str(ws)])
    dest = ws / ".agents/skills/editorial-sci-slides"
    assert r1.returncode == 0 and (dest / "SKILL.md").exists(), r1.stderr

    # Put sentinel file to verify preservation/backup
    (dest / "user_custom_note.txt").write_text("precious-v1", encoding="utf-8")

    # 2. Duplicate install without --upgrade MUST stop & preserve files
    r2 = run(["bash", str(ROOT / "install.sh"), "--target", "workspace", "--dir", str(ws)])
    assert r2.returncode != 0 and (dest / "user_custom_note.txt").exists()

    # 3. Simulated copy failure during --upgrade MUST fail safely & keep old files intact
    r3 = run(["bash", str(ROOT / "install.sh"), "--target", "workspace", "--dir", str(ws), "--upgrade"], env={"PPT_INSTALL_SIMULATE_COPY_FAIL": "1"})
    assert r3.returncode != 0 and (dest / "user_custom_note.txt").read_text() == "precious-v1"

    # 4. Simulated activation failure during --upgrade MUST auto-rollback old directory!
    r4 = run(["bash", str(ROOT / "install.sh"), "--target", "workspace", "--dir", str(ws), "--upgrade"], env={"PPT_INSTALL_SIMULATE_ACTIVATE_FAIL": "1"})
    assert r4.returncode != 0 and (dest / "user_custom_note.txt").read_text() == "precious-v1"

    # 5. Real --upgrade succeeds & preserves backup
    r5 = run(["bash", str(ROOT / "install.sh"), "--target", "workspace", "--dir", str(ws), "--upgrade"])
    assert r5.returncode == 0 and (dest / "SKILL.md").exists()
    backups = list((ws / ".agents/skills").glob("editorial-sci-slides.backup.*"))
    assert len(backups) == 1 and (backups[0] / "user_custom_note.txt").read_text() == "precious-v1"
    # 6. Sibling skill completely untouched
    assert (sibling / "keep.txt").read_text() == "do-not-touch"
    return "含空格路径初装、拒绝静默覆盖、模拟复制失败保护、模拟启用失败自动回滚、`--upgrade` 备份保留及兄弟目录零干扰 6/6 全通过。"


def build_release_bundle() -> Path:
    """Package clean v1.1.0 release zip excluding internal test/scratch folders."""
    RELEASES.mkdir(parents=True, exist_ok=True)
    zip_path = RELEASES / "PPT-Masterpiece-v1.1.0.zip"
    if zip_path.exists():
        zip_path.unlink()

    include_roots = [
        ROOT / "editorial-sci-slides",
        ROOT / "install.sh",
        ROOT / "README.md",
        ROOT / "README_EN.md",
        ROOT / "docs/PRIVACY_AND_LICENSE_NOTES.md",
        ROOT / "examples/previews",
        RELEASES / "RELEASE_NOTES_v1.1.0.md",
        *sorted((ROOT / "examples").glob("*/qa_report.md")),
    ]
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for item in include_roots:
            if item.is_file():
                zf.write(item, item.relative_to(ROOT))
            elif item.is_dir():
                for sub in sorted(item.rglob("*")):
                    if sub.is_file() and "__pycache__" not in sub.parts and sub.name != ".DS_Store":
                        zf.write(sub, sub.relative_to(ROOT))


    return zip_path


def scan_for_pii(paths: list[Path]) -> list[str]:
    hits = []
    text_exts = {".md", ".yaml", ".yml", ".py", ".sh", ".txt", ".json", ".xml"}
    for base in paths:
        files = [base] if base.is_file() else [p for p in base.rglob("*") if p.is_file()]
        for f in files:
            if "__pycache__" in f.parts or f.name == ".DS_Store":
                continue
            if f.suffix.lower() in text_exts:
                content = f.read_text(encoding="utf-8", errors="ignore")
                for pat in PII_PATTERNS:
                    if re.search(pat, content):
                        hits.append(f"{f.name} matched `{pat}`")
            elif f.suffix.lower() in (".pptx", ".zip"):
                with zipfile.ZipFile(f) as zf:
                    for member in zf.namelist():
                        if member.endswith((".xml", ".rels", ".md", ".yaml", ".py", ".sh", ".txt")):
                            data = zf.read(member).decode("utf-8", errors="ignore")
                            for pat in PII_PATTERNS:
                                if re.search(pat, data):
                                    hits.append(f"{f.name}::{member} matched `{pat}`")
    return hits


def test_T06(tmp: Path, zip_path: Path) -> str:
    """T06: Unzip release bundle cleanly, verify requirements.txt, run both Preset & Custom modes, scan zero PII/local paths."""
    unpack = tmp / "clean_unpack"
    with zipfile.ZipFile(zip_path) as zf:
        zf.extractall(unpack)
    sk = unpack / "editorial-sci-slides"
    assert (sk / "requirements.txt").exists()
    req_txt = (sk / "requirements.txt").read_text(encoding="utf-8")
    for pkg in ("PyYAML", "python-pptx", "Pillow"):
        assert pkg in req_txt

    # Run Preset Mode from unpacked bundle
    work_pre = tmp / "run_preset"
    sample = sk / "examples/sample_ethanol_brief_to_blueprint.yaml"
    assert run([PY, str(sk / "scripts/validate_brief.py"), str(sample)]).returncode == 0
    assert run([PY, str(sk / "scripts/validate_blueprint.py"), str(sample)]).returncode == 0
    assert run([PY, str(sk / "scripts/generate_backgrounds.py"), "--tokens", str(sk / "resources/theme_tokens.yaml"), "--blueprint", str(sample), "--out", str(work_pre / "assets/backgrounds")]).returncode == 0
    pre_pptx = work_pre / "preset_out.pptx"
    assert run([PY, str(sk / "scripts/build_deck.py"), "--blueprint", str(sample), "--tokens", str(sk / "resources/theme_tokens.yaml"), "--assets", str(work_pre / "assets"), "--out", str(pre_pptx)]).returncode == 0
    assert run([PY, str(sk / "scripts/qa_audit.py"), "--pptx", str(pre_pptx), "--tokens", str(sk / "resources/theme_tokens.yaml"), "--blueprint", str(sample), "--report", str(work_pre / "qa.md")]).returncode == 0
    assert len(Presentation(str(pre_pptx)).slides) == 7

    # Run Custom Mode from unpacked bundle on Example 3
    ex3 = ROOT / "examples/03_lotus_bionics_custom"
    work_cus = tmp / "run_custom"
    assert run([PY, str(sk / "scripts/inspect_template.py"), "--brief", str(ex3 / "brief.yaml"), "--base-tokens", str(sk / "resources/theme_tokens.yaml"), "--out-profile", str(work_cus / "tp.yaml"), "--out-tokens", str(work_cus / "et.yaml")]).returncode == 0
    cus_pptx = work_cus / "custom_out.pptx"
    assert run([PY, str(sk / "scripts/build_deck.py"), "--blueprint", str(ex3 / "deck_blueprint.yaml"), "--tokens", str(work_cus / "et.yaml"), "--assets", str(ex3 / "assets"), "--brief", str(ex3 / "brief.yaml"), "--template-profile", str(work_cus / "tp.yaml"), "--out", str(cus_pptx)]).returncode == 0
    assert run([PY, str(sk / "scripts/qa_audit.py"), "--pptx", str(cus_pptx), "--tokens", str(work_cus / "et.yaml"), "--brief", str(ex3 / "brief.yaml"), "--template-profile", str(work_cus / "tp.yaml"), "--report", str(work_cus / "qa.md")]).returncode == 0
    assert len(Presentation(str(cus_pptx)).slides) == 8

    # Scan release zip + all 4 public example PPTXs + public docs for PII & local paths
    scan_targets = [
        zip_path,
        ROOT / "examples/01_battery_materials/Battery_Materials_Research_12p.pptx",
        ROOT / "examples/02_glacier_climate/Glacier_Melt_Climate_8p.pptx",
        ROOT / "examples/03_lotus_bionics_custom/Lotus_Bionics_Custom_8p.pptx",
        ROOT / "examples/04_ai_industry_trends/AI_Industry_Trends_10p.pptx",
        ROOT / "README.md",
        ROOT / "README_EN.md",
    ]
    pii_hits = scan_for_pii(scan_targets)
    assert not pii_hits, f"PII / local path leakage detected: {pii_hits}"
    return "发布包独立解压后预设与自定义双模式均成功产出可打开 PPTX；全量扫描压缩包、4 份公开 PPTX（含 XML/属性/备注）及首页未命中配置的隐私检查规则。"


def test_T07(zip_path: Path) -> tuple[str, dict[str, str]]:
    """T07: Verify README links, filenames, slide counts, 1600px 16:9 previews, PPTX editability, and SHA-256 manifest."""
    expected_decks = [
        ("examples/01_battery_materials/Battery_Materials_Research_12p.pptx", 12, "examples/previews/01_battery_preview.png"),
        ("examples/02_glacier_climate/Glacier_Melt_Climate_8p.pptx", 8, "examples/previews/02_glacier_preview.png"),
        ("examples/03_lotus_bionics_custom/Lotus_Bionics_Custom_8p.pptx", 8, "examples/previews/03_lotus_preview.png"),
        ("examples/04_ai_industry_trends/AI_Industry_Trends_10p.pptx", 10, "examples/previews/04_ai_trends_preview.png"),
    ]
    readme_zh = (ROOT / "README.md").read_text(encoding="utf-8")
    readme_en = (ROOT / "README_EN.md").read_text(encoding="utf-8")

    checksums: dict[str, str] = {}
    for rel_pptx, exp_pages, rel_prev in expected_decks:
        p = ROOT / rel_pptx
        pv = ROOT / rel_prev
        assert p.exists() and pv.exists(), f"Missing {rel_pptx} or {rel_prev}"
        assert all(f"/releases/download/v1.1.0/{p.name}" in md for md in (readme_zh, readme_en))
        assert rel_prev in readme_zh and rel_prev in readme_en

        prs = Presentation(str(p))
        assert len(prs.slides) == exp_pages, f"{rel_pptx}: expected {exp_pages}, got {len(prs.slides)}"
        # Verify editable native textboxes exist on every slide
        for idx, sld in enumerate(prs.slides, 1):
            tboxes = [s for s in sld.shapes if s.has_text_frame and s.text_frame.text.strip()]
            assert len(tboxes) >= 2, f"{rel_pptx} slide {idx} lacks editable textboxes"

        with Image.open(pv) as im:
            assert im.width == 1600 and abs((im.width / im.height) - 16 / 9) < 0.02, f"Bad preview size: {im.size}"

        checksums[rel_pptx] = hashlib.sha256(p.read_bytes()).hexdigest()

    checksums["releases/v1.1.0/PPT-Masterpiece-v1.1.0.zip"] = hashlib.sha256(zip_path.read_bytes()).hexdigest()
    sha_lines = [f"{digest}  {Path(path).name}" for path, digest in checksums.items()]
    (RELEASES / "SHA256SUMS.txt").write_text("\n".join(sha_lines) + "\n", encoding="utf-8")
    return "首页中英文全部下载与预览链接核验一致；4 份示例页数（12/8/8/10）、1600×900 预览图、原生可编辑文本框与 SHA-256 清单全部吻合。", checksums


def main() -> int:
    zip_path = build_release_bundle()
    results = []
    with tempfile.TemporaryDirectory() as td:
        tmp = Path(td)
        results.append(("T01", "PASS", test_T01(tmp)))
        results.append(("T02", "PASS", test_T02(tmp)))
        results.append(("T03", "PASS", test_T03(tmp)))
        results.append(("T04", "PASS", test_T04(tmp)))
        results.append(("T05", "PASS", test_T05(tmp)))
        results.append(("T06", "PASS", test_T06(tmp, zip_path)))
        t07_msg, checksums = test_T07(zip_path)
        results.append(("T07", "PASS", t07_msg))

    # Write TEST_REPORT_v1.1.0.md
    lines = [
        "# PPT Masterpiece v1.1.0 回归测试记录（T01–T07）",
        "",
        f"- **Python 实测基线**：`{sys.version.split()[0]}`（macOS arm64）",
        "- **总览**：`7 / 7 PASS`（零失败项）",
        "",
        "| 编号 | 结果 | 实测结论与证据 |",
        "| :---: | :---: | :--- |",
    ]
    for tid, st, msg in results:
        lines.append(f"| **{tid}** | **{st}** | {msg} |")

    lines.extend([
        "",
        "## SHA-256 校验值",
        "```text",
        *[f"{digest}  {path}" for path, digest in checksums.items()],
        "```",
    ])
    (RELEASES / "TEST_REPORT_v1.1.0.md").write_text("\n".join(lines) + "\n", encoding="utf-8")

    print("=== PPT Masterpiece v1.1.0 Regression Suite (T01-T07) ===")
    for tid, st, msg in results:
        print(f"  [{st}] {tid}: {msg}")
    print(f"[OK] Test report & SHA256SUMS saved to {RELEASES}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
