#!/usr/bin/env python3
"""
Gate 2 Validator: Validate a Stage 2 Deck Blueprint (deck_blueprint.yaml).
Supports Mode A (`preset`), Mode B (`custom`), and Visual Upgrade capabilities (F01–F04)
while remaining 100% backward compatible with v1.1.0 blueprints.
"""

import argparse
import re
import sys
from pathlib import Path
import yaml

sys.path.insert(0, str(Path(__file__).resolve().parent))
from asset_lineage import (
    compare_image_to_file,
    exif_oriented_size,
    find_matching_registered_asset,
    resolve_asset_path,
)

VALID_LAYOUTS = {f"L{i:02d}" for i in range(1, 14)}
VALID_BG_TIERS = {
    "cover_photo_scrim",
    "photo_veil",
    "gradient_warm_left",
    "gradient_cool_left",
    "template_inherited",
    "paper_neutral",
    "dark_neutral",
}
VALID_SLIDE_TASKS = {
    "contextualize_scene",
    "inspect_object",
    "compare_conditions",
    "trace_process",
    "evaluate_claim",
    "data_only_evidence",
}
CJK_FULLWIDTH_PUNCT = re.compile(r"[：，。；（）！？【】《》]")
CONCEPTUAL_HINTS = ("示意", "假设", "非实测", "非 SEM", "推演", "conceptual", "simplified", "not actual", "illustrative", "schematic")
HYPOTHESIS_HINTS = ("待验证", "拟", "假设", "候选", "计划", "尚无", "未", "proposed", "target", "hypothesis", "plan")


def extract_body_text(slide: dict) -> str:
    parts: list[str] = []
    content = slide.get("content") or {}

    def walk(obj):
        if isinstance(obj, str):
            parts.append(obj)
        elif isinstance(obj, list):
            for x in obj:
                walk(x)
        elif isinstance(obj, dict):
            for k, v in obj.items():
                if k in ("accent", "color", "start", "span", "tag"):
                    continue
                walk(v)

    walk(content)
    for row in slide.get("text_rows") or []:
        if isinstance(row, dict) and row.get("id") not in ("title", "cover_title", "footer_left", "page_num"):
            if row.get("text"):
                parts.append(str(row["text"]))
    if slide.get("takeaway"):
        parts.append(str(slide["takeaway"]))
    return " ".join(parts)


def count_zh_chars(text: str) -> int:
    clean = re.sub(r"[_^]\{([^}]+)\}", r"\1", text)
    return len(re.findall(r"[\u4e00-\u9fff]", clean)) + len(re.findall(r"[A-Za-z0-9]+", clean))


def count_en_words(text: str) -> int:
    clean = re.sub(r"[_^]\{([^}]+)\}", r"\1", text)
    return len(re.findall(r"[A-Za-z0-9]+(?:'[A-Za-z]+)?", clean))


def validate_blueprint(
    bp_data: dict,
    brief_data: dict | None = None,
    tokens: dict | None = None,
    template_profile: dict | None = None,
    brief_dir: Path | None = None,
) -> tuple[list[str], list[str]]:
    errors: list[str] = []
    warnings: list[str] = []

    bp = bp_data.get("blueprint", bp_data)
    brief = None
    if brief_data is not None:
        brief = brief_data.get("brief", brief_data)
    elif "brief" in bp_data:
        brief = bp_data["brief"]

    meta = bp.get("deck_meta")
    if not isinstance(meta, dict):
        return ["Missing `deck_meta` in blueprint."], []

    mode = meta.get("mode") or (brief.get("mode") if brief else "preset") or "preset"
    lang = meta.get("language", "zh")
    allow_custom_opening = bool(meta.get("allow_custom_opening", False))
    allow_custom_closing = bool(meta.get("allow_custom_closing", False))

    slides = bp.get("slides")
    if not isinstance(slides, list) or len(slides) < 3:
        return ["`slides` must be a list of at least 3 slides."], []

    ql = (tokens or {}).get("qa_limits") or {}
    zh_warn = int(ql.get("max_body_chars_zh_warn", 85))
    zh_fail = int(ql.get("max_body_chars_zh_fail", 115))
    en_warn = int(ql.get("max_body_words_en_warn", 65))
    en_fail = int(ql.get("max_body_words_en_fail", 90))

    if brief and isinstance(brief.get("meta", {}).get("target_slides"), dict):
        ts = brief["meta"]["target_slides"]
        if not (ts["min"] <= len(slides) <= ts["max"]):
            warnings.append(f"Slide count ({len(slides)}) outside brief target_slides [{ts['min']}, {ts['max']}].")

    ledger_ids = set()
    if brief and isinstance(brief.get("ground_truth_ledger"), list):
        ledger_ids = {item["id"] for item in brief["ground_truth_ledger"] if isinstance(item, dict) and "id" in item}

    num_tpl_layouts = len((template_profile or {}).get("slide_layouts") or [])
    brief_assets_by_id: dict[str, dict] = {}
    if brief:
        for ua in brief.get("user_assets") or []:
            if isinstance(ua, dict) and ua.get("asset_id"):
                brief_assets_by_id[ua["asset_id"]] = ua

    referenced_whole_asset_ids: set[str] = set()
    referenced_asset_paths: set[str] = set()
    asset_slide_mentions: dict[str, list[int]] = {}
    all_deck_text_chunks: list[str] = []
    all_section_tags: list[str] = []

    canvas_w_cm = float(((tokens or {}).get("canvas") or {}).get("width_in", 13.333)) * 2.54
    canvas_h_cm = float(((tokens or {}).get("canvas") or {}).get("height_in", 7.500)) * 2.54

    prev_layout = None
    prev_slide = None
    for idx, slide in enumerate(slides, 1):
        snum = slide.get("slide_number")
        if snum != idx:
            errors.append(f"Slide index {idx}: slide_number is `{snum}`, expected `{idx}`.")

        lid = slide.get("layout_id")
        if lid not in VALID_LAYOUTS:
            errors.append(f"Slide {idx}: invalid layout_id `{lid}`.")

        if idx == 1 and lid != "L01" and not allow_custom_opening:
            errors.append(f"Slide 1 must use cover layout `L01`, got `{lid}` (or set deck_meta.allow_custom_opening: true).")
        if idx == len(slides) and lid != "L13" and not allow_custom_closing:
            errors.append(f"Final slide ({idx}) must use closing layout `L13`, got `{lid}` (or set deck_meta.allow_custom_closing: true).")

        stask = slide.get("slide_task")
        if stask is not None and stask not in VALID_SLIDE_TASKS:
            errors.append(f"Slide {idx}: invalid slide_task `{stask}`; use {sorted(VALID_SLIDE_TASKS)}.")

        # F03 Consecutive same-layout validation with explicit comparison_group / continuity_exception
        if prev_layout and lid == prev_layout and lid not in ("L01", "L13"):
            cg_prev = (prev_slide or {}).get("comparison_group")
            cg_cur = slide.get("comparison_group")
            ce_prev = (prev_slide or {}).get("continuity_exception")
            ce_cur = slide.get("continuity_exception")
            if isinstance(cg_prev, dict) and isinstance(cg_cur, dict) and cg_prev.get("id") and cg_prev.get("id") == cg_cur.get("id"):
                mismatches = []
                if cg_prev.get("unit") != cg_cur.get("unit"):
                    mismatches.append(f"unit `{cg_prev.get('unit')}` vs `{cg_cur.get('unit')}`")
                if cg_prev.get("axis_range") != cg_cur.get("axis_range"):
                    mismatches.append(f"axis_range `{cg_prev.get('axis_range')}` vs `{cg_cur.get('axis_range')}`")
                if cg_prev.get("frame_rect_cm") != cg_cur.get("frame_rect_cm"):
                    mismatches.append("frame_rect_cm differs")
                if mismatches:
                    warnings.append(
                        f"Slide {idx}: comparison_group `{cg_cur['id']}` mismatch ({', '.join(mismatches)}); "
                        "单位或坐标变化，请人工核对并显式说明，严禁未经说明直接比较或自动换算。"
                    )
            elif (
                isinstance(ce_prev, dict) and isinstance(ce_cur, dict)
                and ce_prev.get("group_id") and ce_prev.get("group_id") == ce_cur.get("group_id")
                and ce_cur.get("reason")
            ):
                pass  # Explicit justified progression/comparison continuity exception
            else:
                errors.append(
                    f"Slide {idx}: consecutive duplicate layout `{lid}` breaks visual rhythm "
                    "(declare matching `comparison_group` or `continuity_exception` if intentional)."
                )
        prev_layout = lid
        prev_slide = slide

        bg = slide.get("background_tier")
        if bg not in VALID_BG_TIERS:
            errors.append(f"Slide {idx}: invalid background_tier `{bg}`.")

        if num_tpl_layouts > 0 and slide.get("template_layout_index") is not None:
            tli = slide["template_layout_index"]
            if not isinstance(tli, int) or not (0 <= tli < num_tpl_layouts):
                errors.append(f"Slide {idx}: template_layout_index `{tli}` out of range [0, {num_tpl_layouts - 1}].")

        title = str(slide.get("title") or "").strip()
        if not title:
            errors.append(f"Slide {idx}: missing `title`.")

        notes = str(slide.get("speaker_notes") or "").strip()
        if not notes:
            errors.append(f"Slide {idx}: missing `speaker_notes` (must hold full spoken narrative/details).")

        footer = str(slide.get("footer_left") or "").strip()
        is_content_slide = 1 < idx < len(slides)
        if is_content_slide and not footer:
            errors.append(f"Slide {idx}: content slide missing `footer_left` (source or epistemic disclaimer).")

        # Validate data_check entries (Page 16 / D01: per-datum binding & denominator guard)
        dc_denoms_by_unit: dict[str, set[str]] = {}
        for dc_i, dc in enumerate(slide.get("data_check") or [], 1):
            if not isinstance(dc, dict) or not dc.get("label") or dc.get("value") is None:
                errors.append(f"Slide {idx}: data_check[{dc_i}] must specify `label` and `value`.")
            elif dc.get("unit") and dc.get("denominator"):
                dc_denoms_by_unit.setdefault(str(dc["unit"]).strip(), set()).add(str(dc["denominator"]).strip())
        for u_k, d_set in dc_denoms_by_unit.items():
            if len(d_set) > 1 and not slide.get("separate_denominator_panels"):
                errors.append(
                    f"Slide {idx}: same unit `{u_k}` mixes different denominators {sorted(d_set)}; "
                    "separate panels/columns are required (`separate_denominator_panels: true`), never add/subtract across denominators."
                )

        # Validate same_location_over_time metadata (研测 1)
        cg_cur_slide = slide.get("comparison_group") or {}
        if isinstance(cg_cur_slide, dict) and cg_cur_slide.get("kind") == "same_location_over_time":
            locs = set()
            missing_loc = False
            missing_date = False
            for vo_c in slide.get("visuals") or []:
                ua_c = brief_assets_by_id.get(str(vo_c.get("asset_id") or "")) or {}
                loc_v = vo_c.get("location_id") or ua_c.get("location_id")
                dt_v = vo_c.get("observation_date") or ua_c.get("observation_date")
                if loc_v:
                    locs.add(str(loc_v))
                else:
                    missing_loc = True
                if not dt_v:
                    missing_date = True
            if len(locs) > 1:
                errors.append(
                    f"Slide {idx}: same_location_over_time comparison mixes different locations {sorted(locs)}; "
                    "禁止将不同地点的照片作为同地貌前后对照输出。"
                )
            if missing_loc:
                warnings.append(f"Slide {idx}: same_location_over_time comparison has missing `location_id` metadata; manual location verification required.")
            if missing_date:
                warnings.append(f"Slide {idx}: same_location_over_time comparison has missing `observation_date`; date verification PENDING.")

        # Track assets (`visuals:` vs legacy `primary_visual`)
        pv = slide.get("primary_visual") or {}
        visuals = slide.get("visuals")
        has_pv = bool(pv and pv.get("type") not in (None, "none"))
        has_visuals = isinstance(visuals, list) and len(visuals) > 0

        if has_pv and has_visuals:
            errors.append(f"Slide {idx}: configuration conflict — cannot specify both `visuals` and `primary_visual` on the same slide.")

        if has_pv:
            if pv.get("asset_id"):
                aid = pv["asset_id"]
                asset_slide_mentions.setdefault(aid, []).append(idx)
                if brief_assets_by_id and aid not in brief_assets_by_id:
                    errors.append(f"Slide {idx}: unknown primary_visual.asset_id `{aid}` not found in brief.user_assets.")
                elif brief_assets_by_id:
                    ua = brief_assets_by_id[aid]
                    reg_p = resolve_asset_path(str(ua.get("path") or ""), brief_dir=brief_dir)
                    if not reg_p.exists():
                        errors.append(f"Slide {idx}: primary_visual asset `{aid}` missing file `{ua.get('path')}`.")
                    elif pv.get("asset_path"):
                        ov_p = resolve_asset_path(str(pv["asset_path"]), brief_dir=brief_dir)
                        if not ov_p.exists():
                            errors.append(f"Slide {idx}: primary_visual.asset_path `{pv['asset_path']}` not found.")
                        elif ov_p.resolve() != reg_p.resolve():
                            verdict, detail = compare_image_to_file(ov_p, reg_p)
                            if verdict not in ("EXACT_BYTES", "EXACT_PIXELS"):
                                other_aid, _, other_rel = find_matching_registered_asset(ov_p, brief_assets_by_id, brief_dir, exclude_aid=aid)
                                extra = f" (实际内容与 `{other_aid}` [{other_rel}] 一致)" if other_aid else ""
                                errors.append(
                                    f"Slide {idx}: primary_visual.asset_path `{pv['asset_path']}` conflicts with registered `{aid}` (`{ua.get('path')}`){extra}; {detail}."
                                )
                referenced_whole_asset_ids.add(aid)
            if pv.get("asset_path"):
                referenced_asset_paths.add(str(pv["asset_path"]))

        if has_visuals:
            seen_oids = set()
            for v_i, vo in enumerate(visuals, 1):
                if not isinstance(vo, dict):
                    errors.append(f"Slide {idx}: visuals[{v_i}] must be a mapping.")
                    continue
                aid = vo.get("asset_id")
                oid = vo.get("object_id")
                if not aid or not isinstance(aid, str):
                    errors.append(f"Slide {idx}: visuals[{v_i}] missing `asset_id`.")
                else:
                    asset_slide_mentions.setdefault(aid, []).append(idx)
                    if brief_assets_by_id and aid not in brief_assets_by_id:
                        errors.append(f"Slide {idx} object `{oid or v_i}`: unknown asset_id `{aid}` not found in brief.user_assets.")

                if not oid or not isinstance(oid, str):
                    errors.append(f"Slide {idx}: visuals[{v_i}] missing unique `object_id`.")
                elif oid in seen_oids:
                    errors.append(f"Slide {idx}: duplicate visuals object_id `{oid}` on the same slide.")
                else:
                    seen_oids.add(oid)

                rcm = vo.get("rect_cm")
                if not (isinstance(rcm, list) and len(rcm) == 4 and all(isinstance(v, (int, float)) for v in rcm)):
                    errors.append(f"Slide {idx} object `{oid or v_i}`: missing valid rect_cm [left, top, width, height].")
                else:
                    lx, ty, ww, hh = [float(v) for v in rcm]
                    if ww <= 0 or hh <= 0 or lx < -0.15 or ty < -0.15 or lx + ww > canvas_w_cm + 0.15 or ty + hh > canvas_h_cm + 0.15:
                        errors.append(
                            f"Slide {idx} object `{oid or v_i}`: rect_cm {rcm} out of canvas bounds ({canvas_w_cm:.2f}x{canvas_h_cm:.2f} cm)."
                        )

                derived = vo.get("derived_from_asset_id")
                if derived and aid and derived != aid:
                    errors.append(
                        f"Slide {idx} object `{oid or v_i}`: non-homologous detail claim — asset_id `{aid}` != derived_from_asset_id `{derived}`."
                    )

                # Registered file existence & explicit asset_path lineage consistency
                ua = brief_assets_by_id.get(aid) if aid else None
                reg_p = resolve_asset_path(str(ua.get("path") or ""), brief_dir=brief_dir) if ua else None
                if ua and reg_p and not reg_p.exists():
                    errors.append(f"Slide {idx} object `{oid or v_i}` (`{aid}`): missing registered asset file `{ua.get('path')}`.")
                elif ua and vo.get("asset_path"):
                    ov_rel = str(vo["asset_path"]).strip()
                    ov_p = resolve_asset_path(ov_rel, brief_dir=brief_dir)
                    if not ov_p.exists():
                        errors.append(f"Slide {idx} object `{oid or v_i}` (`{aid}`): asset_path `{ov_rel}` not found.")
                    elif reg_p and ov_p.resolve() != reg_p.resolve():
                        verdict, detail = compare_image_to_file(ov_p, reg_p)
                        if verdict not in ("EXACT_BYTES", "EXACT_PIXELS"):
                            other_aid, _, other_rel = find_matching_registered_asset(ov_p, brief_assets_by_id, brief_dir, exclude_aid=aid)
                            extra = f"；实际文件内容与 `{other_aid}`（{other_rel}）一致" if other_aid else ""
                            errors.append(
                                f"Slide {idx} object `{oid or v_i}`: asset_path `{ov_rel}` conflicts with registered `{aid}` (`{ua.get('path')}`){extra} ({detail})."
                            )

                srect = vo.get("source_rect")
                if srect is not None:
                    if not (isinstance(srect, list) and len(srect) == 4 and all(isinstance(v, (int, float)) for v in srect)):
                        errors.append(f"Slide {idx} object `{oid or v_i}`: source_rect must be 4 numbers [x, y, w, h].")
                    else:
                        sx, sy, sw, sh = [float(v) for v in srect]
                        if not (sw > 0 and sh > 0 and sx >= 0 and sy >= 0 and sx + sw <= 1.0001 and sy + sh <= 1.0001):
                            errors.append(
                                f"Slide {idx} object `{oid or v_i}`: source_rect {srect} out of normalized [0, 1] bounds."
                            )
                        else:
                            if ua and ua.get("allow_detail_crop") is False:
                                errors.append(f"Slide {idx} object `{oid or v_i}`: asset `{aid}` forbids detail cropping (`allow_detail_crop: false`).")
                            if ua and (vo.get("crop_policy") == "preserve_full" or vo.get("require_protected_regions")):
                                for pr in ua.get("protected_regions") or []:
                                    px, py, pw_r, ph_r = [float(v) for v in pr.get("rect", [0, 0, 0, 0])]
                                    if px < sx - 1e-4 or py < sy - 1e-4 or px + pw_r > sx + sw + 1e-4 or py + ph_r > sy + sh + 1e-4:
                                        errors.append(
                                            f"Slide {idx} object `{oid or v_i}`: source_rect crops protected region `{pr.get('label', 'scale_bar')}`."
                                        )
                            # F01/F02/A01: detail clarity pixel check
                            if reg_p and reg_p.exists():
                                min_px = int(vo.get("min_detail_px", 220))
                                iw, ih = exif_oriented_size(reg_p)
                                cw_px, ch_px = int(round(iw * sw)), int(round(ih * sh))
                                if min(cw_px, ch_px) < min_px:
                                    warnings.append(
                                        f"Slide {idx} object `{oid or v_i}` (`{aid}`): 原图局部裁切仅 {cw_px}x{ch_px} px（低于 {min_px} px），"
                                        "细节不可辨，请补充该部位近照，严禁凭空补画裂纹或纹理。"
                                    )
                else:
                    if aid:
                        referenced_whole_asset_ids.add(aid)

        body = extract_body_text(slide)
        all_deck_text_chunks.append(f"{title} {body} {footer}")
        if slide.get("section_tag"):
            all_section_tags.append(str(slide["section_tag"]))

        ev_ids = slide.get("evidence_ids") or []
        if ledger_ids:
            for eid in ev_ids:
                if eid not in ledger_ids:
                    errors.append(f"Slide {idx}: evidence_id `{eid}` not found in brief.ground_truth_ledger.")

        ep_tags = set(slide.get("epistemic_tags") or [])
        visible_text = f"{title} {body} {footer}".lower()
        if "CONCEPTUAL_MODEL" in ep_tags:
            if not any(h.lower() in visible_text for h in CONCEPTUAL_HINTS):
                errors.append(
                    f"Slide {idx}: tagged CONCEPTUAL_MODEL but lacks explicit disclaimer "
                    f"(e.g., 示意/假设/非实测 or conceptual/simplified) in footer or body."
                )
        if "HYPOTHESIS_UNVERIFIED" in ep_tags:
            if not any(h.lower() in visible_text for h in HYPOTHESIS_HINTS):
                warnings.append(
                    f"Slide {idx}: tagged HYPOTHESIS_UNVERIFIED — ensure wording clearly indicates proposed/unverified status."
                )

        if is_content_slide:
            if lang == "zh":
                n_zh = count_zh_chars(body)
                if n_zh > zh_fail:
                    errors.append(f"Slide {idx}: canvas text too dense ({n_zh} chars/tokens > {zh_fail}). Move prose to speaker_notes.")
                elif n_zh > zh_warn:
                    warnings.append(f"Slide {idx}: canvas text getting dense ({n_zh} chars/tokens > {zh_warn}).")
            elif lang == "en":
                n_en = count_en_words(body)
                if n_en > en_fail:
                    errors.append(f"Slide {idx}: canvas text too dense ({n_en} words > {en_fail}). Move prose to speaker_notes.")
                elif n_en > en_warn:
                    warnings.append(f"Slide {idx}: canvas text getting dense ({n_en} words > {en_warn}).")

        if lang == "en":
            check_str = f"{title} {body} {footer}"
            m = CJK_FULLWIDTH_PUNCT.search(check_str)
            if m:
                errors.append(f"Slide {idx}: English deck contains full-width CJK punctuation `{m.group(0)}`.")

    # Custom Mode Contract Validations
    if mode == "custom" and brief:
        for asset in brief.get("user_assets") or []:
            if asset.get("usage_rule") == "mandatory":
                aid = asset.get("asset_id")
                apath = str(asset.get("path") or "")
                pages = sorted(set(asset_slide_mentions.get(aid) or []))
                page_note = f" (关联页面: 第 {', '.join(str(p) for p in pages)} 页)" if pages else " (未分配到任何页面)"
                if aid not in referenced_whole_asset_ids and apath not in referenced_asset_paths:
                    errors.append(
                        f"Custom contract violation: mandatory whole user asset `{aid}` ({apath}) is not placed as a whole image{page_note}."
                    )

        full_deck_text = " ".join(all_deck_text_chunks)
        full_deck_clean = re.sub(r"[_^]\{([^}]+)\}", r"\1", full_deck_text)
        creq = brief.get("content_requirements") or {}
        for sec in creq.get("mandatory_outline") or []:
            sec_name = sec.get("section", "") if isinstance(sec, dict) else str(sec)
            keywords = sec.get("keywords", [sec_name]) if isinstance(sec, dict) else [sec_name]
            matched_tag = any(sec_name in tag for tag in all_section_tags)
            matched_kw = any(kw in full_deck_clean for kw in keywords if kw)
            if not (matched_tag or matched_kw):
                errors.append(f"Custom contract violation: mandatory outline section `{sec_name}` not covered by any slide.")

        for vp in creq.get("verbatim_phrases") or []:
            if vp and vp not in full_deck_clean:
                errors.append(f"Custom contract violation: verbatim phrase `{vp}` missing from blueprint slides.")

    return errors, warnings


def main() -> int:
    parser = argparse.ArgumentParser(description="Gate 2: Validate Deck Blueprint (preset or custom).")
    parser.add_argument("blueprint_path", type=Path, help="Path to deck_blueprint.yaml")
    parser.add_argument("--brief", type=Path, default=None, help="Optional brief.yaml for traceability & custom contracts")
    parser.add_argument("--tokens", type=Path, default=None, help="Optional effective_tokens.yaml or theme_tokens.yaml")
    parser.add_argument("--template-profile", type=Path, default=None, help="Optional template_profile.yaml")
    args = parser.parse_args()

    if not args.blueprint_path.exists():
        print(f"[ERROR] Blueprint not found: {args.blueprint_path}", file=sys.stderr)
        return 1

    with args.blueprint_path.open("r", encoding="utf-8") as f:
        bp_data = yaml.safe_load(f)

    brief_data = yaml.safe_load(args.brief.open("r", encoding="utf-8")) if args.brief else None
    tokens = yaml.safe_load(args.tokens.open("r", encoding="utf-8")) if args.tokens else None
    tpl_profile = yaml.safe_load(args.template_profile.open("r", encoding="utf-8")) if args.template_profile else None
    brief_dir = args.brief.parent if args.brief else args.blueprint_path.parent

    errors, warnings = validate_blueprint(bp_data, brief_data, tokens, tpl_profile, brief_dir=brief_dir)

    print(f"=== Gate 2 Blueprint Validation: {args.blueprint_path.name} ===")
    for w in warnings:
        print(f"  [WARN]  {w}")
    for e in errors:
        print(f"  [ERROR] {e}")

    if errors:
        print(f"RESULT: FAIL ({len(errors)} errors, {len(warnings)} warnings)")
        return 1

    print(f"RESULT: PASS (0 errors, {len(warnings)} warnings)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
