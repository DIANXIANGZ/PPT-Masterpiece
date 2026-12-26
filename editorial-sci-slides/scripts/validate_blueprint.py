#!/usr/bin/env python3
"""
Gate 2 Validator: Validate a Stage 2 Deck Blueprint (deck_blueprint.yaml).
Supports BOTH Mode A (`preset`) and Mode B (`custom`).

Checks:
  1. Sequential slide numbers & count within brief target_slides
  2. Valid layout_id (L01..L13), cover=L01, closing=L13, no consecutive duplicate layouts
  3. Dynamic canvas text density limits (reads from `--tokens` effective_tokens.yaml if given)
  4. Evidence ID traceability against brief.ground_truth_ledger
  5. Epistemic disclaimer enforcement for CONCEPTUAL_MODEL & HYPOTHESIS_UNVERIFIED
  6. Language punctuation hygiene (no CJK full-width punct on EN decks)
  7. Custom Mode Contract Checks:
     - 100% of brief.user_assets[usage_rule=mandatory] mapped to slides
     - 100% of brief.content_requirements.mandatory_outline sections covered
     - 100% of brief.content_requirements.verbatim_phrases retained verbatim
     - Valid template_layout_index against template_profile.yaml
"""

import argparse
import re
import sys
from pathlib import Path
import yaml

VALID_LAYOUTS = {f"L{i:02d}" for i in range(1, 14)}
VALID_BG_TIERS = {
    "cover_photo_scrim",
    "photo_veil",
    "gradient_warm_left",
    "gradient_cool_left",
    "template_inherited",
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
    if slide.get("takeaway"):
        parts.append(str(slide["takeaway"]))
    return " ".join(parts)


def count_zh_chars(text: str) -> int:
    # Strip _{...} / ^{...} syntax markers before counting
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
    slides = bp.get("slides")
    if not isinstance(slides, list) or len(slides) < 3:
        return ["`slides` must be a list of at least 3 slides."], []

    # Dynamic density thresholds from effective tokens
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
    referenced_asset_ids = set()
    referenced_asset_paths = set()
    all_deck_text_chunks: list[str] = []
    all_section_tags: list[str] = []

    prev_layout = None
    for idx, slide in enumerate(slides, 1):
        snum = slide.get("slide_number")
        if snum != idx:
            errors.append(f"Slide index {idx}: slide_number is `{snum}`, expected `{idx}`.")

        lid = slide.get("layout_id")
        if lid not in VALID_LAYOUTS:
            errors.append(f"Slide {idx}: invalid layout_id `{lid}`.")

        if idx == 1 and lid != "L01":
            errors.append(f"Slide 1 must use cover layout `L01`, got `{lid}`.")
        if idx == len(slides) and lid != "L13":
            errors.append(f"Final slide ({idx}) must use closing layout `L13`, got `{lid}`.")

        if prev_layout and lid == prev_layout and lid not in ("L01", "L13"):
            errors.append(f"Slide {idx}: consecutive duplicate layout `{lid}` breaks visual rhythm.")
        prev_layout = lid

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

        # Track assets & full deck text for custom contract checks
        pv = slide.get("primary_visual") or {}
        if pv.get("asset_id"):
            referenced_asset_ids.add(pv["asset_id"])
        if pv.get("asset_path"):
            referenced_asset_paths.add(str(pv["asset_path"]))

        body = extract_body_text(slide)
        all_deck_text_chunks.append(f"{title} {body} {footer}")
        if slide.get("section_tag"):
            all_section_tags.append(str(slide["section_tag"]))

        # Evidence traceability
        ev_ids = slide.get("evidence_ids") or []
        if ledger_ids:
            for eid in ev_ids:
                if eid not in ledger_ids:
                    errors.append(f"Slide {idx}: evidence_id `{eid}` not found in brief.ground_truth_ledger.")

        # Epistemic disclaimer checks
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

        # Text density check (content slides only)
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
        # 1. Mandatory user assets 100% mapped
        for asset in brief.get("user_assets") or []:
            if asset.get("usage_rule") == "mandatory":
                aid = asset.get("asset_id")
                apath = str(asset.get("path") or "")
                if aid not in referenced_asset_ids and apath not in referenced_asset_paths:
                    errors.append(f"Custom contract violation: mandatory user asset `{aid}` ({apath}) is not placed on any slide.")

        # 2. Mandatory outline coverage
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

        # 3. Verbatim phrases retention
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

    errors, warnings = validate_blueprint(bp_data, brief_data, tokens, tpl_profile)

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
