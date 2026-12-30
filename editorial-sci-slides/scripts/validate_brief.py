#!/usr/bin/env python3
"""
Gate 1 Validator: Validate a Stage 1 PPT Development Brief (brief.yaml) — v1.1.0.
Supports BOTH Mode A (`preset`) and Mode B (`custom`).

v1.1.0 Acceptance Criteria Validation:
  - Preserves backward compatibility with legacy free-text rules (without `check`).
  - Enforces unique `id`, valid `check_type` (auto | visual | manual).
  - For `check: slide_count`, validates `expected` is a positive integer (> 0, non-bool).
  - Unknown `check` values emit a warning (and will be marked PENDING in qa_audit.py, never auto-passed).
"""

import argparse
import re
import sys
from pathlib import Path
import yaml

sys.path.insert(0, str(Path(__file__).resolve().parent))
from asset_lineage import sha256_file

VALID_MODES = {"preset", "custom"}
VALID_DECK_TYPES = {"course_report", "thesis_proposal", "paper_talk", "tech_briefing"}
VALID_LANGUAGES = {"zh", "en", "bilingual"}
VALID_EPISTEMIC_TAGS = {
    "VERIFIED_DATA",
    "LITERATURE_CITED",
    "CONCEPTUAL_MODEL",
    "HYPOTHESIS_UNVERIFIED",
}
VALID_INHERITANCE = {"strict_master", "layout_adapt", "style_reference"}
VALID_ASSET_KINDS = {"figure", "photo", "logo", "table_data", "icon"}
VALID_USAGE_RULES = {"mandatory", "optional"}
VALID_CROP_POLICIES = {"preserve_full", "allow_crop_fill", "allow_detail_crop", "detail_crop"}
VALID_PURPOSES = {"evidence", "atmosphere", "detail_source", "artwork"}
VALID_CHECK_TYPES = {"auto", "visual", "manual"}
KNOWN_STRUCTURED_CHECKS = {"slide_count", "verbatim", "outline_order", "required_assets"}
HEX_RE = re.compile(r"^#[0-9A-Fa-f]{6}$")
PLACEHOLDER_MARKERS = ("暂定", "精确事实描述", "明确受众背景", "开场要抛出", "填写必须一字不差", "/abs/path/to/")


def is_placeholder(text: str) -> bool:
    if not isinstance(text, str):
        return False
    return any(m in text for m in PLACEHOLDER_MARKERS)


def resolve_path(raw: str, base_dir: Path | None) -> Path:
    p = Path(raw)
    if p.is_absolute() or base_dir is None:
        return p
    return base_dir / p


def validate_acceptance_criteria(acs, errors: list[str], warnings: list[str], mode: str):
    if acs is None:
        if mode == "custom":
            warnings.append("Custom mode brief has no `acceptance_criteria`. Adding AC1..ACn enables Gate C sign-off.")
        return
    if not isinstance(acs, list):
        errors.append("`acceptance_criteria` must be a list.")
        return
    if len(acs) == 0 and mode == "custom":
        warnings.append("Custom mode brief has empty `acceptance_criteria`.")
        return

    seen_ac = set()
    for idx, ac in enumerate(acs, 1):
        if not isinstance(ac, dict) or not ac.get("id") or not ac.get("rule"):
            errors.append(f"acceptance_criteria[{idx}] must specify `id` and `rule`.")
            continue
        cid = str(ac["id"]).strip()
        if cid in seen_ac:
            errors.append(f"Duplicate acceptance_criteria id: `{cid}`.")
            continue
        seen_ac.add(cid)

        ctype = ac.get("check_type", "manual")
        if ctype not in VALID_CHECK_TYPES:
            errors.append(
                f"acceptance_criteria[{cid}].check_type `{ctype}` invalid; must be one of {sorted(VALID_CHECK_TYPES)}."
            )

        chk = ac.get("check")
        if chk is not None:
            chk_str = str(chk).strip()
            if chk_str not in KNOWN_STRUCTURED_CHECKS:
                warnings.append(
                    f"acceptance_criteria[{cid}].check `{chk_str}` is not a built-in check "
                    f"({sorted(KNOWN_STRUCTURED_CHECKS)}); QA will mark it PENDING for manual verification."
                )
            elif chk_str == "slide_count":
                exp = ac.get("expected")
                if isinstance(exp, bool) or not isinstance(exp, int) or exp <= 0:
                    errors.append(
                        f"acceptance_criteria[{cid}] (`slide_count`) requires `expected` to be a positive integer, got `{exp}`."
                    )
            elif chk_str in ("verbatim", "outline_order", "required_assets"):
                exp = ac.get("expected")
                if exp is not None and not isinstance(exp, (str, list)):
                    errors.append(
                        f"acceptance_criteria[{cid}] (`{chk_str}`) `expected` must be a string or list."
                    )
        elif ctype == "auto":
            warnings.append(
                f"acceptance_criteria[{cid}] has `check_type: auto` without a structured `check` field; "
                "legacy free-text rule will be preserved and marked PENDING (never guessed)."
            )


def validate_custom_sections(brief: dict, errors: list[str], warnings: list[str], base_dir: Path | None):
    tspec = brief.get("template_spec")
    if isinstance(tspec, dict):
        policy = tspec.get("inheritance_policy", "layout_adapt")
        if policy not in VALID_INHERITANCE:
            errors.append(f"template_spec.inheritance_policy `{policy}` invalid; use {sorted(VALID_INHERITANCE)}.")
        tpl = (tspec.get("template_pptx") or "").strip()
        if tpl:
            p = resolve_path(tpl, base_dir)
            if not p.exists():
                errors.append(f"template_spec.template_pptx not found: `{tpl}`.")
            elif p.suffix.lower() != ".pptx":
                errors.append(f"template_spec.template_pptx must be a .pptx file: `{tpl}`.")

    assets = brief.get("user_assets")
    if assets is not None:
        if not isinstance(assets, list):
            errors.append("`user_assets` must be a list.")
        else:
            seen_aids = set()
            for idx, item in enumerate(assets, 1):
                if not isinstance(item, dict):
                    errors.append(f"user_assets[{idx}] must be a mapping.")
                    continue
                aid = item.get("asset_id")
                if not aid or not isinstance(aid, str):
                    errors.append(f"user_assets[{idx}] missing string `asset_id`.")
                elif aid in seen_aids:
                    errors.append(f"Duplicate asset_id in user_assets: `{aid}`.")
                else:
                    seen_aids.add(aid)

                if item.get("kind", "figure") not in VALID_ASSET_KINDS:
                    errors.append(f"user_assets[{aid or idx}].kind invalid; use {sorted(VALID_ASSET_KINDS)}.")
                usage = item.get("usage_rule", "optional")
                if usage not in VALID_USAGE_RULES:
                    errors.append(f"user_assets[{aid or idx}].usage_rule invalid; use {sorted(VALID_USAGE_RULES)}.")
                crop = item.get("crop_policy", "preserve_full")
                if crop not in VALID_CROP_POLICIES:
                    errors.append(f"user_assets[{aid or idx}].crop_policy invalid; use {sorted(VALID_CROP_POLICIES)}.")

                purpose = item.get("purpose")
                if purpose is not None and purpose not in VALID_PURPOSES:
                    errors.append(f"user_assets[{aid or idx}].purpose `{purpose}` invalid; use {sorted(VALID_PURPOSES)}.")

                for reg_field in ("protected_regions", "focus_regions"):
                    pregs = item.get(reg_field)
                    if pregs is not None:
                        if not isinstance(pregs, list):
                            errors.append(f"user_assets[{aid or idx}].{reg_field} must be a list.")
                        else:
                            for pr_i, pr in enumerate(pregs, 1):
                                rect = pr.get("rect") if isinstance(pr, dict) else None
                                if not (isinstance(rect, list) and len(rect) == 4 and all(isinstance(v, (int, float)) for v in rect)):
                                    errors.append(f"user_assets[{aid or idx}].{reg_field}[{pr_i}] must specify rect: [x, y, w, h].")
                                else:
                                    rx, ry, rw, rh = [float(v) for v in rect]
                                    if not (rw > 0 and rh > 0 and rx >= 0 and ry >= 0 and rx + rw <= 1.0001 and ry + rh <= 1.0001):
                                        errors.append(
                                            f"user_assets[{aid or idx}].{reg_field}[{pr_i}] rect {rect} out of normalized [0,1] bounds."
                                        )

                if purpose == "evidence" and (not item.get("source") or not item.get("license")):
                    warnings.append(
                        f"user_assets[{aid or idx}] (`evidence`) missing `source` or `license`; QA will flag provenance as PENDING."
                    )

                apath = str(item.get("path") or "").strip()
                if not apath or is_placeholder(apath):
                    errors.append(f"user_assets[{aid or idx}].path is empty or placeholder.")
                else:
                    resolved = resolve_path(apath, base_dir)
                    if not resolved.exists():
                        if usage == "mandatory":
                            errors.append(f"Mandatory user asset `{aid}` file not found: `{apath}` (keep draft status until supplied).")
                        else:
                            warnings.append(f"Optional user asset `{aid}` file not found: `{apath}`.")
                    elif resolved.is_file():
                        actual_digest = sha256_file(resolved)
                        declared_digest = str(item.get("sha256") or "").strip().lower()
                        if declared_digest and declared_digest != actual_digest:
                            errors.append(
                                f"user_assets[{aid or idx}] sha256 mismatch: declared `{declared_digest[:12]}` vs actual `{actual_digest[:12]}`."
                            )

    fmt = brief.get("format_requirements")
    if isinstance(fmt, dict):
        ar = fmt.get("aspect_ratio", "inherit_template")
        if ar not in ("inherit_template", "16:9", "4:3"):
            errors.append(f"format_requirements.aspect_ratio `{ar}` invalid; use inherit_template | 16:9 | 4:3.")
        pal = fmt.get("palette_override") or {}
        if isinstance(pal, dict):
            for k, v in pal.items():
                if v and v != "inherit_template" and not HEX_RE.match(str(v)):
                    errors.append(f"format_requirements.palette_override.{k} `{v}` must be a 6-digit HEX (e.g. #8B1A1A).")

    creq = brief.get("content_requirements")
    if isinstance(creq, dict):
        for idx, vp in enumerate(creq.get("verbatim_phrases") or [], 1):
            if is_placeholder(str(vp)):
                warnings.append(f"content_requirements.verbatim_phrases[{idx}] appears to contain placeholder text.")


def validate_brief(data: dict, base_dir: Path | None = None) -> tuple[list[str], list[str], str]:
    errors: list[str] = []
    warnings: list[str] = []

    brief = data.get("brief", data)
    if not isinstance(brief, dict):
        return ["Root YAML must be a mapping (or contain a `brief:` mapping)."], [], "preset"

    mode = brief.get("mode", "preset")
    if mode not in VALID_MODES:
        errors.append(f"`mode` must be one of {sorted(VALID_MODES)}, got `{mode}`.")

    meta = brief.get("meta")
    if not isinstance(meta, dict):
        errors.append("Missing required section: `meta`.")
    else:
        for req in ("project_id", "title", "context_label", "deck_type", "language", "audience", "duration_min"):
            val = meta.get(req)
            if val is None or (isinstance(val, str) and not val.strip()):
                errors.append(f"meta.{req} is required and cannot be empty.")
            elif isinstance(val, str) and is_placeholder(val):
                warnings.append(f"meta.{req} appears to still contain template placeholder text.")

        if meta.get("deck_type") not in VALID_DECK_TYPES:
            errors.append(f"meta.deck_type must be one of {sorted(VALID_DECK_TYPES)}.")
        if meta.get("language") not in VALID_LANGUAGES:
            errors.append(f"meta.language must be one of {sorted(VALID_LANGUAGES)}.")

        ts = meta.get("target_slides")
        if not isinstance(ts, dict) or "min" not in ts or "max" not in ts:
            errors.append("meta.target_slides must specify `min` and `max` integers.")
        else:
            if not (isinstance(ts["min"], int) and isinstance(ts["max"], int) and 3 <= ts["min"] <= ts["max"] <= 60):
                errors.append("meta.target_slides min/max must satisfy 3 <= min <= max <= 60.")

    narrative = brief.get("narrative")
    if not isinstance(narrative, dict):
        errors.append("Missing required section: `narrative`.")
    else:
        for req in ("central_hook", "take_home_message"):
            val = narrative.get(req)
            if not isinstance(val, str) or not val.strip():
                errors.append(f"narrative.{req} is required.")
            elif is_placeholder(val):
                warnings.append(f"narrative.{req} appears to contain template placeholder text.")
        beats = narrative.get("story_beats")
        if not isinstance(beats, list) or len(beats) < 3:
            errors.append("narrative.story_beats must contain at least 3 logical beats.")

    ledger = brief.get("ground_truth_ledger")
    if not isinstance(ledger, list) or len(ledger) == 0:
        errors.append("Missing or empty `ground_truth_ledger`: register at least 1 verifiable claim or model.")
    else:
        seen_ids = set()
        for idx, item in enumerate(ledger, 1):
            if not isinstance(item, dict):
                errors.append(f"ground_truth_ledger[{idx}] must be a mapping.")
                continue
            eid = item.get("id")
            if not eid or not isinstance(eid, str):
                errors.append(f"ground_truth_ledger[{idx}] missing string `id`.")
            elif eid in seen_ids:
                errors.append(f"Duplicate evidence id in ground_truth_ledger: `{eid}`.")
            else:
                seen_ids.add(eid)

            tag = item.get("epistemic_tag")
            if tag not in VALID_EPISTEMIC_TAGS:
                errors.append(
                    f"ground_truth_ledger[{eid or idx}].epistemic_tag `{tag}` invalid; "
                    f"must be one of {sorted(VALID_EPISTEMIC_TAGS)}."
                )
            if not item.get("claim"):
                errors.append(f"ground_truth_ledger[{eid or idx}] missing `claim`.")
            if not item.get("source"):
                errors.append(f"ground_truth_ledger[{eid or idx}] missing `source` (required for traceability).")

    if mode == "custom":
        validate_custom_sections(brief, errors, warnings, base_dir)
    else:
        vc = brief.get("visual_constraints")
        if not isinstance(vc, dict):
            warnings.append("Missing `visual_constraints`; default `editorial_sci_warm_cool` preset will be assumed.")
        else:
            cp = vc.get("cover_photo", {})
            if isinstance(cp, dict) and cp.get("source") and not cp.get("attribution"):
                warnings.append("visual_constraints.cover_photo has `source` but no `attribution` for Slide 2 footer.")

    validate_acceptance_criteria(brief.get("acceptance_criteria"), errors, warnings, mode)

    rl = brief.get("red_lines")
    if not isinstance(rl, list) or len(rl) == 0:
        warnings.append("No `red_lines` specified. Consider adding explicit epistemic or style guardrails.")

    return errors, warnings, mode


def main() -> int:
    parser = argparse.ArgumentParser(description="Gate 1: Validate PPT Development Brief (preset or custom YAML).")
    parser.add_argument("brief_path", type=Path, help="Path to brief.yaml")
    args = parser.parse_args()

    if not args.brief_path.exists():
        print(f"[ERROR] File not found: {args.brief_path}", file=sys.stderr)
        return 1

    with args.brief_path.open("r", encoding="utf-8") as f:
        data = yaml.safe_load(f)

    errors, warnings, mode = validate_brief(data, base_dir=args.brief_path.parent)

    print(f"=== Gate 1 Brief Validation ({mode} mode): {args.brief_path.name} ===")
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
