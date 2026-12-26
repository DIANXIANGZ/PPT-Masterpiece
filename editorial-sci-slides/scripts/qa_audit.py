#!/usr/bin/env python3
"""
Stage 4 Gate A Automated Static QA Auditor (`qa_audit.py`) — Dual-Mode (`preset` & `custom`).

Audits 8 universal quality gates (dynamically parameterized by `effective_tokens.yaml`):
  1. Canvas dimensions [P0]
  2. Out-of-bounds shapes [P0]
  3. Text/Visual bounding-box overlap detection [P0]
  4. Font-size minimum floors [P1]
  5. Per-slide body text density [P1/P2]
  6. Palette token compliance [P1]
  7. Language punctuation consistency [P1]
  8. Structural closure (page numbers, content footers, speaker notes) [P0/P1]

Plus 4 Custom Mode Contract Hard Gates (when `--brief` has `mode: custom`):
  9.  Protected-zone (master/layout logo & header) non-collision [P0]
  10. 100% mandatory user_assets presence & zero aspect-ratio distortion (<=3%) [P0]
  11. 100% verbatim_phrases exact retention [P0]
  12. Custom enforced_fonts compliance [P1]
  + Generates Acceptance Criteria Traceability Matrix (AC1..ACn) in qa_report.md.
"""

import argparse
import re
import sys
from dataclasses import dataclass
from pathlib import Path
from PIL import Image
import yaml
from pptx import Presentation

EMU_PER_INCH = 914400.0
CJK_FULLWIDTH_PUNCT = re.compile(r"[：，。；（）！？【】《》]")
PAGE_NUM_PADDED_RE = re.compile(r"^(\d{2})\s*/\s*(\d{2})$")
PAGE_NUM_SIMPLE_RE = re.compile(r"^\d{1,3}$")


@dataclass
class Finding:
    severity: str   # P0 | P1 | P2
    slide: int      # 0 for deck-level
    category: str
    message: str


def hex_to_rgb(h: str) -> tuple[int, int, int]:
    h = h.lstrip("#")
    return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def color_dist(c1: tuple[int, int, int], c2: tuple[int, int, int]) -> int:
    return max(abs(c1[0] - c2[0]), abs(c1[1] - c2[1]), abs(c1[2] - c2[2]))


def box_overlap_ratio(a: tuple[float, float, float, float], b: tuple[float, float, float, float]) -> float:
    ax1, ay1, ax2, ay2 = a
    bx1, by1, bx2, by2 = b
    ix1, iy1 = max(ax1, bx1), max(ay1, by1)
    ix2, iy2 = min(ax2, bx2), min(ay2, by2)
    if ix2 <= ix1 or iy2 <= iy1:
        return 0.0
    inter = (ix2 - ix1) * (iy2 - iy1)
    area_a = max(1e-6, (ax2 - ax1) * (ay2 - ay1))
    area_b = max(1e-6, (bx2 - bx1) * (by2 - by1))
    return inter / min(area_a, area_b)


def count_zh_tokens(text: str) -> int:
    return len(re.findall(r"[\u4e00-\u9fff]", text)) + len(re.findall(r"[A-Za-z0-9]+", text))


def count_en_words(text: str) -> int:
    return len(re.findall(r"[A-Za-z0-9]+(?:'[A-Za-z]+)?", text))


def audit_deck(
    pptx_path: Path,
    tokens: dict,
    blueprint: dict | None = None,
    brief: dict | None = None,
    template_profile: dict | None = None,
) -> tuple[list[Finding], dict]:
    findings: list[Finding] = []
    prs = Presentation(str(pptx_path))
    c = tokens["canvas"]
    limits = tokens["qa_limits"]
    chrome = tokens.get("chrome") or {"show_page_num": True, "page_num_format": "padded"}

    w_in = prs.slide_width / EMU_PER_INCH
    h_in = prs.slide_height / EMU_PER_INCH
    if abs(w_in - c["width_in"]) > 0.05 or abs(h_in - c["height_in"]) > 0.05:
        findings.append(
            Finding("P0", 0, "Canvas", f"Slide size is {w_in:.3f}x{h_in:.3f} in, expected {c['width_in']}x{c['height_in']} in.")
        )

    bp = blueprint.get("blueprint", blueprint) if blueprint else None
    br = brief.get("brief", brief) if brief else None
    mode = (bp.get("deck_meta", {}).get("mode") if bp else None) or (br.get("mode") if br else "preset") or "preset"
    lang = (bp.get("deck_meta", {}).get("language") if bp else None) or (br.get("meta", {}).get("language") if br else "zh") or "zh"

    allowed_rgbs = [hex_to_rgb(v) for v in tokens["palette"].values() if isinstance(v, str) and v.startswith("#")]
    allowed_rgbs += [hex_to_rgb(v) for v in limits.get("allowed_extra_colors", []) if isinstance(v, str) and v.startswith("#")]
    tol = int(limits.get("color_tolerance_rgb", 18))

    enforced_fonts = set(limits.get("enforced_fonts") or [])
    if enforced_fonts:
        # Always permit kpi_font & footer_font configured in tokens
        lang_key = "en" if lang == "en" else "zh"
        enforced_fonts.add(tokens["typography"][lang_key].get("kpi_font", "Georgia"))
        enforced_fonts.add(tokens["typography"][lang_key].get("footer_font", "Songti SC"))

    # Protected zones from template_profile
    master_pzs = list((template_profile or {}).get("master_protected_zones") or [])
    layout_pzs_by_idx = {}
    for lay in (template_profile or {}).get("slide_layouts") or []:
        layout_pzs_by_idx[lay["index"]] = lay.get("protected_zones") or []

    # User assets lookup for mandatory presence & aspect ratio checks
    mandatory_assets: dict[str, dict] = {}
    all_assets_by_id: dict[str, dict] = {}
    if br:
        for ua in br.get("user_assets") or []:
            if isinstance(ua, dict) and ua.get("asset_id"):
                all_assets_by_id[ua["asset_id"]] = ua
                if ua.get("usage_rule") == "mandatory":
                    mandatory_assets[ua["asset_id"]] = ua

    found_user_assets: set[str] = set()
    full_deck_text_chunks: list[str] = []

    total_slides = len(prs.slides)
    stats = {"total_slides": total_slides, "checked_shapes": 0, "mode": mode}

    for s_idx, slide in enumerate(prs.slides, 1):
        is_cover = s_idx == 1
        is_closing = s_idx == total_slides
        is_content = not is_cover and not is_closing

        # Determine protected zones active on this slide
        slide_pzs = list(master_pzs)
        if bp and s_idx <= len(bp.get("slides") or []):
            tli = bp["slides"][s_idx - 1].get("template_layout_index")
            if tli in layout_pzs_by_idx:
                slide_pzs.extend(layout_pzs_by_idx[tli])

        text_boxes: list[tuple[str, tuple[float, float, float, float]]] = []
        body_texts: list[str] = []
        found_page_num = False
        found_footer_left = False

        for shp in slide.shapes:
            if shp.name == "__background__":
                continue
            stats["checked_shapes"] += 1

            x1 = shp.left / EMU_PER_INCH
            y1 = shp.top / EMU_PER_INCH
            x2 = x1 + shp.width / EMU_PER_INCH
            y2 = y1 + shp.height / EMU_PER_INCH

            # 1. Bounds check
            if x1 < -0.05 or y1 < -0.05 or x2 > w_in + 0.05 or y2 > h_in + 0.05:
                findings.append(
                    Finding("P0", s_idx, "Bounds", f"Shape `{shp.name}` extends outside slide bounds ({x1:.2f},{y1:.2f})-({x2:.2f},{y2:.2f}).")
                )

            is_hairline = (shp.height / EMU_PER_INCH) < 0.06 or (shp.width / EMU_PER_INCH) < 0.06

            # 2. Protected-zone collision check (Custom Mode)
            if slide_pzs and not is_hairline:
                for pz in slide_pzs:
                    pz_box = (pz["x1"], pz["y1"], pz["x2"], pz["y2"])
                    ov = box_overlap_ratio((x1, y1, x2, y2), pz_box)
                    if ov > 0.02:
                        findings.append(
                            Finding(
                                "P0",
                                s_idx,
                                "ProtectedZone",
                                f"Shape `{shp.name}` overlaps template protected zone `{pz.get('name', 'logo/header')}` ({ov * 100:.1f}%).",
                            )
                        )

            # 3. User Asset tracking & preserve_full aspect-ratio distortion check
            if shp.name.startswith("user_asset::"):
                aid = shp.name.split("user_asset::", 1)[1]
                found_user_assets.add(aid)
                ua = all_assets_by_id.get(aid)
                if ua and ua.get("crop_policy", "preserve_full") == "preserve_full":
                    apath = Path(str(ua.get("path", "")))
                    if apath.exists():
                        with Image.open(apath) as im:
                            orig_ar = im.width / max(1, im.height)
                        rend_ar = (shp.width / EMU_PER_INCH) / max(1e-6, shp.height / EMU_PER_INCH)
                        err_pct = abs(rend_ar - orig_ar) / max(1e-6, orig_ar) * 100.0
                        if err_pct > 3.0:
                            findings.append(
                                Finding(
                                    "P0",
                                    s_idx,
                                    "AssetFidelity",
                                    f"User asset `{aid}` aspect ratio distorted by {err_pct:.1f}% (orig={orig_ar:.3f}, rendered={rend_ar:.3f}).",
                                )
                            )

            has_text = shp.has_text_frame and shp.text_frame.text.strip() != ""
            if has_text and not is_hairline:
                txt = shp.text_frame.text.strip()
                full_deck_text_chunks.append(txt)
                if not shp.name.startswith("vis_donut_"):
                    text_boxes.append((shp.name, (x1, y1, x2, y2)))

                pnum_fmt = chrome.get("page_num_format", "padded")
                is_pnum_shape = shp.name == "page_num" or bool(PAGE_NUM_PADDED_RE.match(txt))
                if is_pnum_shape:
                    found_page_num = True
                    if is_cover:
                        findings.append(Finding("P1", s_idx, "PageNumber", "Cover slide should not display a page number."))
                    elif pnum_fmt == "padded":
                        m = PAGE_NUM_PADDED_RE.match(txt)
                        if not m or int(m.group(1)) != s_idx or int(m.group(2)) != total_slides:
                            findings.append(
                                Finding("P0", s_idx, "PageNumber", f"Page number `{txt}` does not match `{s_idx:02d} / {total_slides:02d}`.")
                            )
                    elif pnum_fmt == "simple":
                        if not PAGE_NUM_SIMPLE_RE.match(txt) or int(txt) != s_idx:
                            findings.append(Finding("P0", s_idx, "PageNumber", f"Page number `{txt}` does not match `{s_idx}`."))
                elif shp.name == "footer_left" or (y1 >= c["footer_rule_y_in"] and x1 < 4.0):
                    found_footer_left = True
                elif shp.name not in ("title", "kicker", "cover_title", "cover_subtitle", "cover_context", "cover_meta") and not shp.name.startswith("vis_sc_"):
                    body_texts.append(txt)

                for p in shp.text_frame.paragraphs:
                    for r in p.runs:
                        if not r.text.strip():
                            continue
                        if r.font.size:
                            pt = r.font.size.pt
                            if shp.name in ("footer_left", "page_num", "closing_refs") or shp.name.startswith("vis_sc_") or shp.name.endswith("_cap"):
                                if pt < limits["min_footer_pt"]:
                                    findings.append(Finding("P1", s_idx, "Typography", f"Shape `{shp.name}` font {pt:.1f}pt < floor {limits['min_footer_pt']}pt."))
                            elif shp.name in ("title", "cover_title"):
                                if pt < limits["min_title_pt"]:
                                    findings.append(Finding("P1", s_idx, "Typography", f"Title `{shp.name}` font {pt:.1f}pt < floor {limits['min_title_pt']}pt."))
                            elif not shp.name.startswith("step_badge_") and not shp.name.startswith("rm_node_"):
                                if pt < limits["min_body_pt"]:
                                    findings.append(Finding("P1", s_idx, "Typography", f"Body `{shp.name}` font {pt:.1f}pt < floor {limits['min_body_pt']}pt."))

                        if enforced_fonts and r.font.name and r.font.name not in enforced_fonts:
                            findings.append(
                                Finding("P1", s_idx, "CustomFont", f"Shape `{shp.name}` uses font `{r.font.name}`, outside user-enforced fonts {sorted(enforced_fonts)}.")
                            )

                        if r.font.color and r.font.color.type == 1 and r.font.color.rgb:
                            rgb_val = tuple(r.font.color.rgb)
                            if min(color_dist(rgb_val, a) for a in allowed_rgbs) > tol:
                                findings.append(
                                    Finding("P1", s_idx, "Palette", f"Text in `{shp.name}` uses off-palette color #{rgb_val[0]:02X}{rgb_val[1]:02X}{rgb_val[2]:02X}.")
                                )

                if lang == "en":
                    m = CJK_FULLWIDTH_PUNCT.search(txt)
                    if m:
                        findings.append(Finding("P1", s_idx, "Punctuation", f"English slide shape `{shp.name}` contains full-width CJK punctuation `{m.group(0)}`."))

            if shp.has_table:
                tbl = shp.table
                for row in tbl.rows:
                    for cell in row.cells:
                        ct = cell.text.strip()
                        if ct:
                            body_texts.append(ct)
                            full_deck_text_chunks.append(ct)
                        for p in cell.text_frame.paragraphs:
                            for r in p.runs:
                                if r.text.strip() and r.font.size and r.font.size.pt < limits["min_table_pt"]:
                                    findings.append(
                                        Finding("P1", s_idx, "Typography", f"Table cell font {r.font.size.pt:.1f}pt < floor {limits['min_table_pt']}pt.")
                                    )

        # Pairwise text-box overlap detection
        for i in range(len(text_boxes)):
            n1, b1 = text_boxes[i]
            for j in range(i + 1, len(text_boxes)):
                n2, b2 = text_boxes[j]
                ov = box_overlap_ratio(b1, b2)
                if ov > float(limits.get("overlap_area_ratio_fail", 0.08)):
                    findings.append(
                        Finding("P0", s_idx, "Overlap", f"Shapes `{n1}` and `{n2}` overlap ({ov * 100:.1f}% of smaller box).")
                    )

        if is_content:
            joined = " ".join(body_texts)
            if lang == "zh":
                cnt = count_zh_tokens(joined)
                if cnt > limits["max_body_chars_zh_fail"]:
                    findings.append(Finding("P1", s_idx, "Density", f"Body density {cnt} > hard limit {limits['max_body_chars_zh_fail']}."))
                elif cnt > limits["max_body_chars_zh_warn"]:
                    findings.append(Finding("P2", s_idx, "Density", f"Body density {cnt} > soft target {limits['max_body_chars_zh_warn']}."))
            elif lang == "en":
                cnt = count_en_words(joined)
                if cnt > limits["max_body_words_en_fail"]:
                    findings.append(Finding("P1", s_idx, "Density", f"Body word count {cnt} > hard limit {limits['max_body_words_en_fail']}."))
                elif cnt > limits["max_body_words_en_warn"]:
                    findings.append(Finding("P2", s_idx, "Density", f"Body word count {cnt} > soft target {limits['max_body_words_en_warn']}."))

        if chrome.get("show_page_num", True) and not is_cover and not found_page_num:
            findings.append(Finding("P0", s_idx, "PageNumber", "Missing page number."))
        if is_content and not found_footer_left:
            findings.append(Finding("P1", s_idx, "Footer", "Content slide missing left source/epistemic disclaimer footer."))

        notes_txt = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes_txt = slide.notes_slide.notes_text_frame.text.strip()
        if not notes_txt:
            findings.append(Finding("P1", s_idx, "SpeakerNotes", "Slide missing speaker notes."))

    # Deck-level Custom Contract Audits
    if mode == "custom" and br:
        for aid, ua in mandatory_assets.items():
            if aid not in found_user_assets:
                findings.append(
                    Finding("P0", 0, "MandatoryAsset", f"Mandatory user asset `{aid}` ({ua.get('path')}) not found in compiled PPTX.")
                )

        full_text = "\n".join(full_deck_text_chunks)
        creq = br.get("content_requirements") or {}
        for vp in creq.get("verbatim_phrases") or []:
            if vp and vp not in full_text:
                findings.append(
                    Finding("P0", 0, "VerbatimPhrase", f"Required verbatim phrase `{vp}` missing from compiled PPTX.")
                )

    stats["found_user_assets"] = sorted(found_user_assets)
    return findings, stats


def write_report(report_path: Path, pptx_path: Path, findings: list[Finding], stats: dict, brief: dict | None = None):
    p0 = [f for f in findings if f.severity == "P0"]
    p1 = [f for f in findings if f.severity == "P1"]
    p2 = [f for f in findings if f.severity == "P2"]
    mode = stats.get("mode", "preset")
    status = f"QUALIFIED (GATE A PASS · {mode.upper()} MODE)" if (not p0 and not p1) else "REJECTED (REPAIR REQUIRED)"

    lines = [
        f"# Gate A Static QA Report — `{pptx_path.name}`",
        "",
        f"- **Mode**: `{mode}`",
        f"- **Status**: **{status}**",
        f"- **Slides Audited**: {stats['total_slides']}",
        f"- **Shapes Inspected**: {stats['checked_shapes']}",
        f"- **Defect Summary**: `P0 (Blocker): {len(p0)}` | `P1 (Major): {len(p1)}` | `P2 (Minor): {len(p2)}`",
        "",
    ]

    if not findings:
        lines.append("> All automated static & contract quality gates passed with zero defects.")
    else:
        lines.append("## Findings")
        lines.append("")
        lines.append("| Severity | Slide | Category | Details |")
        lines.append("| :--- | :---: | :--- | :--- |")
        for f in findings:
            s_lbl = "Deck" if f.slide == 0 else f"Slide {f.slide:02d}"
            lines.append(f"| **{f.severity}** | {s_lbl} | {f.category} | {f.message} |")

    br = brief.get("brief", brief) if brief else None
    if br and br.get("acceptance_criteria"):
        lines.extend([
            "",
            "## Custom Acceptance Criteria Traceability Matrix (Gate C)",
            "",
            "| ID | Requirement | Check Type | Auto-Gate Status |",
            "| :--- | :--- | :---: | :---: |",
        ])
        for ac in br["acceptance_criteria"]:
            cid = ac.get("id", "")
            rule = ac.get("rule", "")
            ctype = ac.get("check_type", "manual")
            if ctype == "auto":
                c_stat = "PASS (0 P0/P1)" if (not p0 and not p1) else "CHECK DEFECTS"
            else:
                c_stat = "PENDING VISUAL/MANUAL SIGN-OFF"
            lines.append(f"| **{cid}** | {rule} | `{ctype}` | {c_stat} |")

    lines.extend([
        "",
        "## Next Required Gates Before Final Sign-Off",
        "- [ ] **Gate B**: Run `scripts/render_slides.py` and visually inspect `contact_sheet.png` + complex slides.",
        "- [ ] **Gate C**: Trace every number, epistemic disclaimer, red-line rule, and custom `AC` back to `brief.yaml`.",
    ])

    report_path.parent.mkdir(parents=True, exist_ok=True)
    report_path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description="Gate A: Automated Static & Custom-Contract QA Audit for PPTX.")
    parser.add_argument("--pptx", type=Path, required=True)
    parser.add_argument("--tokens", type=Path, required=True)
    parser.add_argument("--blueprint", type=Path, default=None)
    parser.add_argument("--brief", type=Path, default=None)
    parser.add_argument("--template-profile", type=Path, default=None)
    parser.add_argument("--report", type=Path, required=True)
    args = parser.parse_args()

    tokens = yaml.safe_load(args.tokens.open("r", encoding="utf-8"))
    bp = yaml.safe_load(args.blueprint.open("r", encoding="utf-8")) if (args.blueprint and args.blueprint.exists()) else None
    brief = yaml.safe_load(args.brief.open("r", encoding="utf-8")) if (args.brief and args.brief.exists()) else None
    tpl_profile = yaml.safe_load(args.template_profile.open("r", encoding="utf-8")) if (args.template_profile and args.template_profile.exists()) else None

    findings, stats = audit_deck(args.pptx, tokens, blueprint=bp, brief=brief, template_profile=tpl_profile)
    write_report(args.report, args.pptx, findings, stats, brief=brief)

    p0 = sum(1 for f in findings if f.severity == "P0")
    p1 = sum(1 for f in findings if f.severity == "P1")
    p2 = sum(1 for f in findings if f.severity == "P2")
    print(f"=== Gate A Static QA ({stats['mode']} mode): {args.pptx.name} ===")
    print(f"  P0={p0}, P1={p1}, P2={p2} -> Report: {args.report}")
    if p0 or p1:
        for f in findings:
            if f.severity in ("P0", "P1"):
                print(f"  [{f.severity}] Slide {f.slide:02d} ({f.category}): {f.message}")
        print("RESULT: FAIL")
        return 1
    print("RESULT: PASS")
    return 0


if __name__ == "__main__":
    sys.exit(main())
