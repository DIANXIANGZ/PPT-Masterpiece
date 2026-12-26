#!/usr/bin/env python3
"""
Stage 4 Gate A Automated Static & Evidence-Based QA Auditor (`qa_audit.py`) — v1.1.0.

Key v1.1.0 Upgrade — Per-Criterion Evidence Evaluation (zero false passes!):
  Every item in `brief.acceptance_criteria` is evaluated independently and records:
    ID | Check | Expected | Actual | Evidence | Status (PASS | FAIL | PENDING)

  Supported structured checks (`check:`):
    - `slide_count`     : Compares actual PPTX slide count vs positive integer `expected`.
    - `verbatim`        : Merges runs per paragraph across visible slide text (EXCLUDING speaker notes)
                          and reports exact hit slide numbers or missing sentences.
    - `outline_order`   : Scans actual slide titles in order 1..N; reports chapter->slide mapping,
                          missing chapters, or out-of-order chapters.
    - `required_assets` : Maps mandatory asset IDs to placed picture objects (`user_asset::<id>`),
                          verifying presence, zero crop (`a:srcRect`), and aspect-ratio fidelity (<=3%).
                          Unverified untagged images degrade to `PENDING` (manual review).

  Non-auto-passing safeguards:
    - Unknown `check` values -> `PENDING` (explicit explanation; never auto-passes).
    - Legacy free-text `check_type: auto` rules without `check` -> `PENDING` (never guessed).
    - `check_type` in (visual, manual) -> `PENDING` until manual/visual sign-off.
    - Any `FAIL` criterion forces exit code 1 (`REJECTED`).
    - Final status NEVER claims `FINAL PASS` while any `PENDING` item remains unless
      all required items PASS, P0=P1=0, and `--visual-verified` is explicitly recorded.
"""

import argparse
import re
import sys
from dataclasses import dataclass
from pathlib import Path
from PIL import Image
import yaml
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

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


@dataclass
class ACResult:
    ac_id: str
    rule: str
    check_type: str
    check: str
    expected: str
    actual: str
    evidence: str
    status: str     # PASS | FAIL | PENDING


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


def resolve_asset_path(raw: str, brief_dir: Path | None) -> Path:
    p = Path(str(raw or ""))
    if p.is_absolute() or brief_dir is None:
        return p
    return brief_dir / p


def get_picture_crop_pct(shp) -> tuple[float, float, float, float]:
    """Read OOXML a:srcRect l/t/r/b crop percentages (in 1/1000 percent units -> 0..100%)."""
    src_rect = shp._element.find(".//" + qn("a:srcRect"))
    if src_rect is None:
        return (0.0, 0.0, 0.0, 0.0)
    vals = []
    for attr in ("l", "t", "r", "b"):
        raw = src_rect.get(attr)
        vals.append(int(raw) / 1000.0 if raw is not None else 0.0)
    return tuple(vals)


def get_run_ea_font(run) -> str | None:
    rPr = run._r.rPr
    if rPr is not None:
        ea = rPr.find(qn("a:ea"))
        if ea is not None and ea.get("typeface"):
            return ea.get("typeface")
    return None


def evaluate_acceptance_criteria(
    br: dict | None,
    prs: Presentation,
    slide_visible_paragraphs: dict[int, list[str]],
    slide_titles: dict[int, str],
    placed_assets: dict[str, list[dict]],
    untagged_pictures: list[dict],
    all_assets_by_id: dict[str, dict],
    brief_dir: Path | None,
) -> list[ACResult]:
    if not br or not br.get("acceptance_criteria"):
        return []

    results: list[ACResult] = []
    total_slides = len(prs.slides)

    for ac in br["acceptance_criteria"]:
        cid = str(ac.get("id", "AC?"))
        rule = str(ac.get("rule", ""))
        ctype = str(ac.get("check_type", "manual"))
        chk = ac.get("check")
        exp = ac.get("expected")

        # 1. Manual or visual criteria are NEVER auto-passed
        if ctype in ("manual", "visual"):
            results.append(
                ACResult(
                    ac_id=cid,
                    rule=rule,
                    check_type=ctype,
                    check=str(chk or ctype),
                    expected=str(exp if exp is not None else "人工/视觉逐页确认"),
                    actual="待复核",
                    evidence="人工/视觉复核项，须逐页核验并记录结果后方可通过",
                    status="PENDING",
                )
            )
            continue

        # 2. Legacy free-text rule without structured `check` -> NEVER guess from natural language
        if not chk:
            results.append(
                ACResult(
                    ac_id=cid,
                    rule=rule,
                    check_type=ctype,
                    check="(未指定)",
                    expected="未提供结构化 expected",
                    actual="未自动判定",
                    evidence=f"旧版纯文字规则未指定 check 字段，保留原文（{rule}），不从自然语言猜测通过条件，转人工核验",
                    status="PENDING",
                )
            )
            continue

        chk_name = str(chk).strip()

        # 3. Structured evaluator: slide_count
        if chk_name == "slide_count":
            if isinstance(exp, bool) or not isinstance(exp, int) or exp <= 0:
                results.append(
                    ACResult(cid, rule, ctype, chk_name, str(exp), str(total_slides), "expected 不是正整数，无法自动判定，转人工核验", "PENDING")
                )
            else:
                ok = total_slides == exp
                results.append(
                    ACResult(
                        ac_id=cid,
                        rule=rule,
                        check_type=ctype,
                        check=chk_name,
                        expected=f"{exp} 页",
                        actual=f"{total_slides} 页",
                        evidence=f"期望 {exp}，实际 {total_slides}，结果 {'PASS' if ok else 'FAIL'}",
                        status="PASS" if ok else "FAIL",
                    )
                )
            continue

        # 4. Structured evaluator: verbatim (visible paragraphs merged per paragraph; speaker notes EXCLUDED)
        if chk_name == "verbatim":
            targets: list[str] = []
            if isinstance(exp, str) and exp.strip():
                targets = [exp.strip()]
            elif isinstance(exp, list):
                targets = [str(x).strip() for x in exp if str(x).strip()]
            else:
                targets = [str(x).strip() for x in (br.get("content_requirements") or {}).get("verbatim_phrases") or [] if str(x).strip()]

            if not targets:
                results.append(ACResult(cid, rule, ctype, chk_name, "(空)", "无目标原句", "未提供期望原句列表，转人工核验", "PENDING"))
                continue

            hits: list[str] = []
            misses: list[str] = []
            for phrase in targets:
                matched_pages = []
                for s_idx in sorted(slide_visible_paragraphs.keys()):
                    # Check merged paragraph text AND merged slide visible text (excluding notes!)
                    paras = slide_visible_paragraphs[s_idx]
                    slide_joined = "\n".join(paras)
                    if any(phrase in p for p in paras) or (phrase in slide_joined):
                        matched_pages.append(f"第{s_idx:02d}页")
                if matched_pages:
                    hits.append(f"「{phrase}」→{','.join(matched_pages)}")
                else:
                    misses.append(f"「{phrase}」")

            ok = len(misses) == 0
            ev_parts = []
            if hits:
                ev_parts.append("命中: " + "；".join(hits))
            if misses:
                ev_parts.append("缺失原句: " + "、".join(misses))
            results.append(
                ACResult(
                    ac_id=cid,
                    rule=rule,
                    check_type=ctype,
                    check=chk_name,
                    expected=f"{len(targets)} 条原句",
                    actual=f"命中 {len(hits)}/{len(targets)}",
                    evidence=" | ".join(ev_parts),
                    status="PASS" if ok else "FAIL",
                )
            )
            continue

        # 5. Structured evaluator: outline_order (checks actual slide titles in order 1..N)
        if chk_name == "outline_order":
            raw_outline = exp if isinstance(exp, list) and exp else (br.get("content_requirements") or {}).get("mandatory_outline") or []
            if not raw_outline:
                results.append(ACResult(cid, rule, ctype, chk_name, "(空)", "无章节列表", "未指定期望章节顺序，转人工核验", "PENDING"))
                continue

            sections = []
            for item in raw_outline:
                if isinstance(item, dict):
                    sec_name = str(item.get("section", "")).strip()
                    kws = [str(k).strip() for k in (item.get("keywords") or [sec_name]) if str(k).strip()]
                else:
                    sec_name = str(item).strip()
                    kws = [sec_name]
                if sec_name:
                    sections.append((sec_name, kws))

            mappings: list[tuple[str, int | None]] = []
            missing_secs: list[str] = []
            for sec_name, kws in sections:
                found_page = None
                for s_idx in sorted(slide_titles.keys()):
                    t_str = slide_titles[s_idx]
                    if any(kw in t_str for kw in kws):
                        found_page = s_idx
                        break
                mappings.append((sec_name, found_page))
                if found_page is None:
                    missing_secs.append(sec_name)

            # Check non-decreasing order among matched sections
            order_errors: list[str] = []
            prev_sec, prev_page = None, -1
            for sec_name, pg in mappings:
                if pg is not None:
                    if pg < prev_page:
                        order_errors.append(f"「{sec_name}」(第{pg:02d}页) 倒序早于「{prev_sec}」(第{prev_page:02d}页)")
                    prev_sec, prev_page = sec_name, pg

            ok = (len(missing_secs) == 0) and (len(order_errors) == 0)
            map_str = "，".join(f"{s}→{'第%02d页' % p if p else '缺失'}" for s, p in mappings)
            ev_parts = [f"映射: {map_str}"]
            if missing_secs:
                ev_parts.append("缺失章节: " + "、".join(missing_secs))
            if order_errors:
                ev_parts.append("章节倒序: " + "；".join(order_errors))
            results.append(
                ACResult(
                    ac_id=cid,
                    rule=rule,
                    check_type=ctype,
                    check=chk_name,
                    expected=" → ".join(s for s, _ in sections),
                    actual="顺序一致" if ok else ("缺章" if missing_secs else "倒序"),
                    evidence=" | ".join(ev_parts),
                    status="PASS" if ok else "FAIL",
                )
            )
            continue

        # 6. Structured evaluator: required_assets
        if chk_name == "required_assets":
            req_ids: list[str] = []
            if isinstance(exp, str) and exp.strip():
                req_ids = [exp.strip()]
            elif isinstance(exp, list):
                req_ids = [str(x).strip() for x in exp if str(x).strip()]
            else:
                req_ids = [aid for aid, ua in all_assets_by_id.items() if ua.get("usage_rule") == "mandatory"]

            if not req_ids:
                results.append(ACResult(cid, rule, ctype, chk_name, "(空)", "无必选素材", "未指定必选素材列表，转人工核验", "PENDING"))
                continue

            ev_ok: list[str] = []
            ev_fail: list[str] = []
            ev_pend: list[str] = []

            for aid in req_ids:
                ua = all_assets_by_id.get(aid) or {}
                crop_pol = ua.get("crop_policy", "preserve_full")
                recs = placed_assets.get(aid) or []
                if not recs:
                    if untagged_pictures:
                        ev_pend.append(f"{aid}: 未找到标记对象 user_asset::{aid}（页面存在 {len(untagged_pictures)} 个未标源图片，无法确认来源，转人工）")
                    else:
                        ev_fail.append(f"{aid}: 缺失（成品中未置入）")
                    continue

                for rec in recs:
                    s_num = rec["slide"]
                    sname = rec["shape_name"]
                    crop_vals = rec["crop_pct"]
                    cropped = any(abs(v) > 0.5 for v in crop_vals)
                    rend_ar = rec["rendered_ar"]
                    orig_ar = None
                    apath_raw = ua.get("path", "")
                    if apath_raw:
                        ap = resolve_asset_path(apath_raw, brief_dir)
                        if ap.exists():
                            with Image.open(ap) as im:
                                orig_ar = im.width / max(1, im.height)

                    issues = []
                    if crop_pol == "preserve_full":
                        if cropped:
                            issues.append(f"被裁切 srcRect={crop_vals}")
                        if orig_ar is not None:
                            err_pct = abs(rend_ar - orig_ar) / max(1e-6, orig_ar) * 100.0
                            if err_pct > 3.0:
                                issues.append(f"宽高比畸变 {err_pct:.1f}% (原={orig_ar:.3f}, 现={rend_ar:.3f})")
                    if issues:
                        ev_fail.append(f"{aid}@第{s_num:02d}页({sname}): " + "；".join(issues))
                    else:
                        ar_note = f"纵横比={rend_ar:.3f}" if orig_ar is None else f"纵横比误差={abs(rend_ar - orig_ar) / orig_ar * 100:.1f}%"
                        ev_ok.append(f"{aid}@第{s_num:02d}页({sname}, {ar_note})")

            if ev_fail:
                status = "FAIL"
            elif ev_pend:
                status = "PENDING"
            else:
                status = "PASS"
            evidence = " | ".join(ev_ok + ev_fail + ev_pend)
            results.append(
                ACResult(
                    ac_id=cid,
                    rule=rule,
                    check_type=ctype,
                    check=chk_name,
                    expected=", ".join(req_ids),
                    actual=f"通过 {len(ev_ok)} / 失败 {len(ev_fail)} / 待核验 {len(ev_pend)}",
                    evidence=evidence,
                    status=status,
                )
            )
            continue

        # 7. Unknown structured check -> NEVER auto-pass!
        results.append(
            ACResult(
                ac_id=cid,
                rule=rule,
                check_type=ctype,
                check=chk_name,
                expected=str(exp if exp is not None else "-"),
                actual="未知检查项",
                evidence=f"不支持的检查项 `{chk_name}`，无法自动判定，不得自动通过，转人工核验",
                status="PENDING",
            )
        )

    return results


def audit_deck(
    pptx_path: Path,
    tokens: dict,
    blueprint: dict | None = None,
    brief: dict | None = None,
    template_profile: dict | None = None,
    brief_dir: Path | None = None,
) -> tuple[list[Finding], list[ACResult], dict]:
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
        lang_key = "en" if lang == "en" else "zh"
        enforced_fonts.add(tokens["typography"][lang_key].get("kpi_font", "Georgia"))
        enforced_fonts.add(tokens["typography"][lang_key].get("footer_font", "Songti SC"))

    master_pzs = list((template_profile or {}).get("master_protected_zones") or [])
    layout_pzs_by_idx = {}
    for lay in (template_profile or {}).get("slide_layouts") or []:
        layout_pzs_by_idx[lay["index"]] = lay.get("protected_zones") or []

    mandatory_assets: dict[str, dict] = {}
    all_assets_by_id: dict[str, dict] = {}
    if br:
        for ua in br.get("user_assets") or []:
            if isinstance(ua, dict) and ua.get("asset_id"):
                all_assets_by_id[ua["asset_id"]] = ua
                if ua.get("usage_rule") == "mandatory":
                    mandatory_assets[ua["asset_id"]] = ua

    placed_assets: dict[str, list[dict]] = {}
    untagged_pictures: list[dict] = []
    slide_visible_paragraphs: dict[int, list[str]] = {}
    slide_titles: dict[int, str] = {}
    full_deck_text_chunks: list[str] = []

    total_slides = len(prs.slides)
    stats = {"total_slides": total_slides, "checked_shapes": 0, "mode": mode}

    for s_idx, slide in enumerate(prs.slides, 1):
        is_cover = s_idx == 1
        is_closing = s_idx == total_slides
        is_content = not is_cover and not is_closing
        slide_visible_paragraphs[s_idx] = []
        title_candidates: list[tuple[float, str]] = []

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

            if x1 < -0.05 or y1 < -0.05 or x2 > w_in + 0.05 or y2 > h_in + 0.05:
                findings.append(
                    Finding("P0", s_idx, "Bounds", f"Shape `{shp.name}` extends outside slide bounds ({x1:.2f},{y1:.2f})-({x2:.2f},{y2:.2f}).")
                )

            is_hairline = (shp.height / EMU_PER_INCH) < 0.06 or (shp.width / EMU_PER_INCH) < 0.06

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

            # Picture & User Asset tracking
            if shp.shape_type == MSO_SHAPE_TYPE.PICTURE:
                rend_ar = (shp.width / EMU_PER_INCH) / max(1e-6, shp.height / EMU_PER_INCH)
                crop_pct = get_picture_crop_pct(shp)
                if shp.name.startswith("user_asset::"):
                    aid = shp.name.split("user_asset::", 1)[1]
                    placed_assets.setdefault(aid, []).append({
                        "slide": s_idx,
                        "shape_name": shp.name,
                        "rendered_ar": rend_ar,
                        "crop_pct": crop_pct,
                    })
                    ua = all_assets_by_id.get(aid)
                    if ua and ua.get("crop_policy", "preserve_full") == "preserve_full":
                        if any(abs(v) > 0.5 for v in crop_pct):
                            findings.append(
                                Finding("P0", s_idx, "AssetFidelity", f"User asset `{aid}` has non-zero crop srcRect={crop_pct} violating preserve_full.")
                            )
                        apath = resolve_asset_path(ua.get("path", ""), brief_dir)
                        if apath.exists():
                            with Image.open(apath) as im:
                                orig_ar = im.width / max(1, im.height)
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
                else:
                    untagged_pictures.append({"slide": s_idx, "shape_name": shp.name, "rendered_ar": rend_ar})

            has_text = shp.has_text_frame and shp.text_frame.text.strip() != ""
            if has_text and not is_hairline:
                # Merge runs per paragraph for accurate verbatim checking
                merged_paras = ["".join(r.text for r in p.runs).strip() for p in shp.text_frame.paragraphs]
                merged_paras = [mp for mp in merged_paras if mp]
                slide_visible_paragraphs[s_idx].extend(merged_paras)
                txt = "\n".join(merged_paras)
                full_deck_text_chunks.append(txt)

                if shp.name in ("title", "cover_title", "closing_title", "t1", "t2") or y1 < 1.35:
                    title_candidates.append((y1, txt))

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
                            elif not shp.name.startswith(("step_badge_", "rm_node_", "num_b_")):
                                if pt < limits["min_body_pt"]:
                                    findings.append(Finding("P1", s_idx, "Typography", f"Body `{shp.name}` font {pt:.1f}pt < floor {limits['min_body_pt']}pt."))

                        if enforced_fonts:
                            ea_f = get_run_ea_font(r)
                            actual_f = ea_f or r.font.name
                            if actual_f and actual_f not in enforced_fonts:
                                findings.append(
                                    Finding("P1", s_idx, "CustomFont", f"Shape `{shp.name}` uses font `{actual_f}`, outside user-enforced fonts {sorted(enforced_fonts)}.")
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
                            slide_visible_paragraphs[s_idx].append(ct)
                            full_deck_text_chunks.append(ct)
                        for p in cell.text_frame.paragraphs:
                            for r in p.runs:
                                if r.text.strip() and r.font.size and r.font.size.pt < limits["min_table_pt"]:
                                    findings.append(
                                        Finding("P1", s_idx, "Typography", f"Table cell font {r.font.size.pt:.1f}pt < floor {limits['min_table_pt']}pt.")
                                    )

        title_candidates.sort(key=lambda t: t[0])
        slide_titles[s_idx] = " ".join(t[1] for t in title_candidates)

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

    # Custom deck-level mandatory asset & verbatim baseline checks
    if mode == "custom" and br:
        for aid, ua in mandatory_assets.items():
            if aid not in placed_assets:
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

    # Independent per-criterion evidence evaluation (v1.1.0)
    ac_results = evaluate_acceptance_criteria(
        br, prs, slide_visible_paragraphs, slide_titles, placed_assets, untagged_pictures, all_assets_by_id, brief_dir
    )
    for acr in ac_results:
        if acr.status == "FAIL":
            findings.append(
                Finding("P0", 0, "AcceptanceCriteria", f"{acr.ac_id} (`{acr.check}`) FAILED: {acr.evidence}")
            )

    stats["found_user_assets"] = sorted(placed_assets.keys())
    return findings, ac_results, stats


def write_report(
    report_path: Path,
    pptx_path: Path,
    findings: list[Finding],
    ac_results: list[ACResult],
    stats: dict,
    visual_verified: bool = False,
):
    p0 = [f for f in findings if f.severity == "P0"]
    p1 = [f for f in findings if f.severity == "P1"]
    p2 = [f for f in findings if f.severity == "P2"]
    ac_fail = [a for a in ac_results if a.status == "FAIL"]
    ac_pend = [a for a in ac_results if a.status == "PENDING"]
    ac_pass = [a for a in ac_results if a.status == "PASS"]
    mode = stats.get("mode", "preset")

    if p0 or p1 or ac_fail:
        final_status = f"REJECTED (FAIL · {mode.upper()} MODE)"
    elif ac_pend or not visual_verified:
        final_status = f"GATE A AUTO-CHECK PASS — PENDING MANUAL/VISUAL REVIEW ({mode.upper()} MODE)"
    else:
        final_status = f"FINAL QUALIFIED (PASS · {mode.upper()} MODE)"

    lines = [
        f"# Gate A Evidence-Based QA Report — `{pptx_path.name}`",
        "",
        f"- **Mode**: `{mode}`",
        f"- **Status**: **{final_status}**",
        f"- **Slides Audited**: {stats['total_slides']}",
        f"- **Shapes Inspected**: {stats['checked_shapes']}",
        f"- **Static Defect Summary**: `P0 (Blocker): {len(p0)}` | `P1 (Major): {len(p1)}` | `P2 (Minor): {len(p2)}`",
        f"- **Acceptance Criteria Summary**: `PASS: {len(ac_pass)}` | `FAIL: {len(ac_fail)}` | `PENDING: {len(ac_pend)}`",
        "",
    ]

    if not findings:
        lines.append("> All automated static checks passed with zero P0/P1 defects.")
    else:
        lines.append("## Static & Contract Findings")
        lines.append("")
        lines.append("| Severity | Slide | Category | Details |")
        lines.append("| :--- | :---: | :--- | :--- |")
        for f in findings:
            s_lbl = "Deck" if f.slide == 0 else f"Slide {f.slide:02d}"
            lines.append(f"| **{f.severity}** | {s_lbl} | {f.category} | {f.message} |")

    if ac_results:
        lines.extend([
            "",
            "## Acceptance Criteria Evidence Table (Per-Item Independent Audit)",
            "",
            "| ID | Check | Expected | Actual | Evidence | Status |",
            "| :--- | :--- | :--- | :--- | :--- | :---: |",
        ])
        for a in ac_results:
            ev_clean = a.evidence.replace("|", "\\|")
            lines.append(f"| **{a.ac_id}** | `{a.check}` | {a.expected} | {a.actual} | {ev_clean} | **{a.status}** |")

    lines.extend([
        "",
        "## Sign-Off Rule (v1.1.0)",
        "- Only when `P0 = 0`, `P1 = 0`, `AC FAIL = 0`, `AC PENDING = 0`, AND slide-by-slide visual/manual review is complete may the deck be marked `FINAL QUALIFIED (PASS)`.",
        f"- Visual slide-by-slide review recorded: `{'YES' if visual_verified else 'NO (PENDING)'}`",
    ])

    report_path.parent.mkdir(parents=True, exist_ok=True)
    report_path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description="Gate A: Evidence-Based Static & Custom-Contract QA Audit (v1.1.0).")
    parser.add_argument("--pptx", type=Path, required=True)
    parser.add_argument("--tokens", type=Path, required=True)
    parser.add_argument("--blueprint", type=Path, default=None)
    parser.add_argument("--brief", type=Path, default=None)
    parser.add_argument("--template-profile", type=Path, default=None)
    parser.add_argument("--report", type=Path, required=True)
    parser.add_argument("--visual-verified", action="store_true", help="Mark slide-by-slide visual review as completed.")
    parser.add_argument("--strict-final", action="store_true", help="Exit non-zero if any PENDING criteria remain.")
    args = parser.parse_args()

    tokens = yaml.safe_load(args.tokens.open("r", encoding="utf-8"))
    bp = yaml.safe_load(args.blueprint.open("r", encoding="utf-8")) if (args.blueprint and args.blueprint.exists()) else None
    brief = yaml.safe_load(args.brief.open("r", encoding="utf-8")) if (args.brief and args.brief.exists()) else None
    tpl_profile = yaml.safe_load(args.template_profile.open("r", encoding="utf-8")) if (args.template_profile and args.template_profile.exists()) else None
    brief_dir = args.brief.parent if args.brief else None

    findings, ac_results, stats = audit_deck(
        args.pptx, tokens, blueprint=bp, brief=brief, template_profile=tpl_profile, brief_dir=brief_dir
    )
    write_report(args.report, args.pptx, findings, ac_results, stats, visual_verified=args.visual_verified)

    p0 = sum(1 for f in findings if f.severity == "P0")
    p1 = sum(1 for f in findings if f.severity == "P1")
    p2 = sum(1 for f in findings if f.severity == "P2")
    ac_fail = sum(1 for a in ac_results if a.status == "FAIL")
    ac_pend = sum(1 for a in ac_results if a.status == "PENDING")

    print(f"=== Gate A Evidence QA ({stats['mode']} mode): {args.pptx.name} ===")
    print(f"  Static: P0={p0}, P1={p1}, P2={p2} | AC: FAIL={ac_fail}, PENDING={ac_pend} -> Report: {args.report}")
    for a in ac_results:
        print(f"  [AC {a.status:<7}] {a.ac_id} ({a.check}): {a.evidence}")

    if p0 or p1 or ac_fail:
        for f in findings:
            if f.severity in ("P0", "P1") and f.category != "AcceptanceCriteria":
                print(f"  [{f.severity}] Slide {f.slide:02d} ({f.category}): {f.message}")
        print("RESULT: FAIL")
        return 1
    if args.strict_final and (ac_pend > 0 or not args.visual_verified):
        print("RESULT: PENDING (strict-final blocks sign-off while PENDING items remain)")
        return 2
    print("RESULT: PASS" if (ac_pend == 0 and args.visual_verified) else "RESULT: GATE_A_PASS_PENDING_REVIEW")
    return 0


if __name__ == "__main__":
    sys.exit(main())
