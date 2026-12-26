#!/usr/bin/env python3
"""
Custom Mode Step 0: Template Reverse-Engineer & Effective Token Merger (`inspect_template.py`).

Inspects a user-provided `.pptx` template (if present) and `brief.yaml` to produce:
  1. `template_profile.yaml`: canvas size, every slide_layout & its placeholders,
     master/layout fixed non-background shapes (`protected_zones` like logos/headers),
     extracted theme colors & fonts, and user_assets file/resolution/aspect audit.
  2. `effective_tokens.yaml`: 3-layer merged tokens obeying strict precedence:
       User Brief (`format_requirements`) > User Template (`template_profile`) > Base Preset (`theme_tokens.yaml`)
"""

import argparse
import copy
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from PIL import Image
import yaml
from pptx import Presentation

EMU_PER_INCH = 914400.0
DRAWINGML_NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}


def extract_theme_xml(pptx_path: Path) -> tuple[dict[str, str], dict[str, str]]:
    """Parse ppt/theme/theme1.xml for color scheme and major/minor font names."""
    colors: dict[str, str] = {}
    fonts: dict[str, str] = {}
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            theme_names = [n for n in zf.namelist() if n.startswith("ppt/theme/theme") and n.endswith(".xml")]
            if not theme_names:
                return colors, fonts
            root = ET.fromstring(zf.read(sorted(theme_names)[0]))

            clr_scheme = root.find(".//a:clrScheme", DRAWINGML_NS)
            if clr_scheme is not None:
                for child in clr_scheme:
                    tag = child.tag.split("}")[-1]
                    srgb = child.find("a:srgbClr", DRAWINGML_NS)
                    sys_clr = child.find("a:sysClr", DRAWINGML_NS)
                    if srgb is not None and srgb.get("val"):
                        colors[tag] = "#" + srgb.get("val").upper()
                    elif sys_clr is not None and sys_clr.get("lastClr"):
                        colors[tag] = "#" + sys_clr.get("lastClr").upper()

            font_scheme = root.find(".//a:fontScheme", DRAWINGML_NS)
            if font_scheme is not None:
                for key, path in (
                    ("major_latin", ".//a:majorFont/a:latin"),
                    ("major_ea", ".//a:majorFont/a:ea"),
                    ("minor_latin", ".//a:minorFont/a:latin"),
                    ("minor_ea", ".//a:minorFont/a:ea"),
                ):
                    el = font_scheme.find(path, DRAWINGML_NS)
                    if el is not None and el.get("typeface"):
                        fonts[key] = el.get("typeface")
    except Exception:
        pass
    return colors, fonts


def shape_box_in(shp) -> dict:
    x1 = round(shp.left / EMU_PER_INCH, 3)
    y1 = round(shp.top / EMU_PER_INCH, 3)
    w = round(shp.width / EMU_PER_INCH, 3)
    h = round(shp.height / EMU_PER_INCH, 3)
    return {"x1": x1, "y1": y1, "x2": round(x1 + w, 3), "y2": round(y1 + h, 3), "w": w, "h": h}


def is_full_bleed_bg(box: dict, slide_w: float, slide_h: float) -> bool:
    area_ratio = (box["w"] * box["h"]) / max(1e-6, slide_w * slide_h)
    return area_ratio >= 0.78


def inspect_pptx_template(pptx_path: Path) -> dict:
    prs = Presentation(str(pptx_path))
    w_in = round(prs.slide_width / EMU_PER_INCH, 3)
    h_in = round(prs.slide_height / EMU_PER_INCH, 3)
    ratio = w_in / max(1e-6, h_in)
    if abs(ratio - 16 / 9) < 0.05:
        ar_label = "16:9"
    elif abs(ratio - 4 / 3) < 0.05:
        ar_label = "4:3"
    else:
        ar_label = f"{w_in:.2f}:{h_in:.2f}"

    theme_colors, theme_fonts = extract_theme_xml(pptx_path)

    # Extract protected zones from slide masters (non-placeholder, non-full-bleed fixed elements like logos/bars)
    master_protected = []
    for m_idx, master in enumerate(prs.slide_masters):
        for shp in master.shapes:
            if shp.is_placeholder:
                continue
            box = shape_box_in(shp)
            if is_full_bleed_bg(box, w_in, h_in):
                continue
            if box["w"] <= 0.02 or box["h"] <= 0.02:
                continue
            master_protected.append({
                "source": f"master_{m_idx}",
                "name": shp.name,
                "shape_type": str(shp.shape_type),
                **box,
            })

    layouts = []
    for idx, layout in enumerate(prs.slide_layouts):
        phs = []
        layout_protected = []
        for shp in layout.shapes:
            box = shape_box_in(shp)
            if shp.is_placeholder:
                ph_fmt = shp.placeholder_format
                phs.append({
                    "idx": ph_fmt.idx,
                    "type": str(ph_fmt.type),
                    "name": shp.name,
                    **box,
                })
            else:
                if not is_full_bleed_bg(box, w_in, h_in) and box["w"] > 0.02 and box["h"] > 0.02:
                    layout_protected.append({
                        "source": f"layout_{idx}",
                        "name": shp.name,
                        "shape_type": str(shp.shape_type),
                        **box,
                    })
        layouts.append({
            "index": idx,
            "name": layout.name,
            "placeholders": phs,
            "protected_zones": layout_protected,
        })

    return {
        "template_pptx": str(pptx_path.resolve()),
        "existing_sample_slides": len(prs.slides),
        "canvas": {
            "width_in": w_in,
            "height_in": h_in,
            "aspect_ratio": ar_label,
        },
        "theme_colors": theme_colors,
        "theme_fonts": theme_fonts,
        "master_protected_zones": master_protected,
        "slide_layouts": layouts,
    }


def inspect_user_assets(brief: dict, brief_dir: Path | None = None) -> list[dict]:
    results = []
    for item in brief.get("user_assets") or []:
        if not isinstance(item, dict):
            continue
        p = Path(str(item.get("path", "")))
        if not p.is_absolute() and brief_dir is not None:
            p = brief_dir / p
        rec = {
            "asset_id": item.get("asset_id"),
            "path": str(item.get("path", "")),
            "kind": item.get("kind", "figure"),
            "usage_rule": item.get("usage_rule", "optional"),
            "crop_policy": item.get("crop_policy", "preserve_full"),
            "exists": p.exists(),
        }
        if p.exists() and p.suffix.lower() in (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff"):
            try:
                with Image.open(p) as im:
                    rec["width_px"] = im.width
                    rec["height_px"] = im.height
                    rec["aspect_ratio"] = round(im.width / max(1, im.height), 4)
                    if min(im.width, im.height) < 500:
                        rec["warning"] = f"Low resolution ({im.width}x{im.height}px < 500px)"
            except Exception as exc:
                rec["warning"] = f"Could not inspect image: {exc}"
        results.append(rec)
    return results


def merge_effective_tokens(base_tokens: dict, template_profile: dict | None, brief: dict) -> dict:
    """
    Merge order (lowest -> highest):
      1. base_tokens (theme_tokens.yaml)
      2. template_profile (canvas size, theme colors, theme fonts)
      3. brief.format_requirements (explicit user overrides)
    """
    eff = copy.deepcopy(base_tokens)
    fmt = brief.get("format_requirements") or {}
    lang = (brief.get("meta") or {}).get("language", "zh")
    lang_key = "en" if lang == "en" else "zh"

    # Layer 2: Template overrides
    if template_profile and template_profile.get("canvas"):
        tc = template_profile["canvas"]
        eff["canvas"]["width_in"] = tc["width_in"]
        eff["canvas"]["height_in"] = tc["height_in"]
        eff["canvas"]["aspect_ratio"] = tc["aspect_ratio"]
        # Scale vertical anchors proportionally if template height differs (e.g. 4:3 vs 16:9)
        if abs(tc["height_in"] - base_tokens["canvas"]["height_in"]) > 0.05:
            s = tc["height_in"] / base_tokens["canvas"]["height_in"]
            for k in ("header_rule_y_in", "content_top_in", "content_bottom_in", "takeaway_y_in", "footer_rule_y_in", "footer_y_in"):
                eff["canvas"][k] = round(base_tokens["canvas"][k] * s, 3)

        # Pull theme colors into palette defaults & allowed QA colors
        tcols = template_profile.get("theme_colors") or {}
        if tcols.get("dk2"):
            eff["palette"]["navy"] = tcols["dk2"]
        if tcols.get("accent1"):
            eff["palette"]["terracotta"] = tcols["accent1"]
        if tcols.get("accent2"):
            eff["palette"]["steel"] = tcols["accent2"]
        for hx in tcols.values():
            if isinstance(hx, str) and hx.startswith("#"):
                eff["qa_limits"].setdefault("allowed_extra_colors", []).append(hx)

        # Pull theme fonts if present
        tfonts = template_profile.get("theme_fonts") or {}
        if lang_key == "zh":
            if tfonts.get("major_ea"):
                eff["typography"]["zh"]["title_font"] = tfonts["major_ea"]
            if tfonts.get("minor_ea"):
                eff["typography"]["zh"]["body_font"] = tfonts["minor_ea"]
        else:
            if tfonts.get("major_latin"):
                eff["typography"]["en"]["title_font"] = tfonts["major_latin"]
            if tfonts.get("minor_latin"):
                eff["typography"]["en"]["body_font"] = tfonts["minor_latin"]

        # Adjust safe content bounds to stay clear of master top/bottom bars if detected
        for pz in template_profile.get("master_protected_zones") or []:
            # Top horizontal banner across >50% width
            if pz["w"] > tc["width_in"] * 0.50 and pz["y2"] < tc["height_in"] * 0.22:
                eff["canvas"]["margin_top_in"] = max(eff["canvas"]["margin_top_in"], round(pz["y2"] + 0.14, 3))
            # Bottom horizontal banner across >50% width
            if pz["w"] > tc["width_in"] * 0.50 and pz["y1"] > tc["height_in"] * 0.84:
                eff["canvas"]["footer_rule_y_in"] = min(eff["canvas"]["footer_rule_y_in"], round(pz["y1"] - 0.52, 3))
                eff["canvas"]["footer_y_in"] = round(eff["canvas"]["footer_rule_y_in"] + 0.08, 3)
                eff["canvas"]["takeaway_y_in"] = min(eff["canvas"]["takeaway_y_in"], round(eff["canvas"]["footer_rule_y_in"] - 0.62, 3))
                eff["canvas"]["content_bottom_in"] = min(eff["canvas"]["content_bottom_in"], round(eff["canvas"]["takeaway_y_in"] - 0.16, 3))

    # Layer 3: Explicit User Brief overrides (Highest priority)
    ar = fmt.get("aspect_ratio")
    if ar == "4:3":
        eff["canvas"]["width_in"] = 10.000
        eff["canvas"]["height_in"] = 7.500
        eff["canvas"]["aspect_ratio"] = "4:3"
        eff["canvas"]["render_width_px"] = 1600
        eff["canvas"]["render_height_px"] = 1200
    elif ar == "16:9":
        eff["canvas"]["width_in"] = 13.333
        eff["canvas"]["height_in"] = 7.500
        eff["canvas"]["aspect_ratio"] = "16:9"

    pal_ov = fmt.get("palette_override") or {}
    for k, v in pal_ov.items():
        if isinstance(v, str) and v.startswith("#"):
            eff["palette"][k] = v.upper()
            eff["qa_limits"].setdefault("allowed_extra_colors", []).append(v.upper())

    typ_ov = fmt.get("typography_override") or {}
    enforced_fonts = []
    for k in ("title_font", "body_font", "kpi_font", "footer_font"):
        if typ_ov.get(k):
            eff["typography"][lang_key][k] = typ_ov[k]
            enforced_fonts.append(typ_ov[k])
    if enforced_fonts:
        eff["qa_limits"]["enforced_fonts"] = sorted(set(enforced_fonts))
    for k in ("min_title_pt", "min_body_pt", "min_table_pt", "min_footer_pt"):
        if typ_ov.get(k) is not None:
            eff["qa_limits"][k] = typ_ov[k]

    dens_ov = fmt.get("density_override") or {}
    for k in ("max_body_chars_zh_warn", "max_body_chars_zh_fail", "max_body_words_en_warn", "max_body_words_en_fail"):
        if dens_ov.get(k) is not None:
            eff["qa_limits"][k] = dens_ov[k]

    chrome = fmt.get("chrome_requirements") or {}
    eff["chrome"] = {
        "show_header_rule": chrome.get("show_header_rule", True),
        "show_footer_rule": chrome.get("show_footer_rule", True),
        "show_takeaway": chrome.get("show_takeaway", True),
        "show_page_num": chrome.get("show_page_num", True),
        "page_num_format": chrome.get("page_num_format", "padded"),
    }

    # Deduplicate allowed_extra_colors
    eff["qa_limits"]["allowed_extra_colors"] = sorted(set(eff["qa_limits"].get("allowed_extra_colors", [])))
    eff["preset_name"] = "custom_merged" if brief.get("mode") == "custom" else eff.get("preset_name", "editorial_sci_warm_cool")
    return eff


def main() -> int:
    parser = argparse.ArgumentParser(description="Inspect custom PPTX template & user assets, and merge effective tokens.")
    parser.add_argument("--brief", type=Path, required=True, help="Path to brief.yaml")
    parser.add_argument("--base-tokens", type=Path, required=True, help="Path to resources/theme_tokens.yaml")
    parser.add_argument("--out-profile", type=Path, required=True, help="Output path for template_profile.yaml")
    parser.add_argument("--out-tokens", type=Path, required=True, help="Output path for effective_tokens.yaml")
    args = parser.parse_args()

    with args.brief.open("r", encoding="utf-8") as f:
        raw_brief = yaml.safe_load(f)
    brief = raw_brief.get("brief", raw_brief)

    with args.base_tokens.open("r", encoding="utf-8") as f:
        base_tokens = yaml.safe_load(f)

    tspec = brief.get("template_spec") or {}
    tpl_str = (tspec.get("template_pptx") or "").strip()
    tpl_profile = None
    brief_dir = args.brief.parent
    if tpl_str:
        tpl_path = Path(tpl_str)
        if not tpl_path.is_absolute():
            tpl_path = brief_dir / tpl_path
        if not tpl_path.exists():
            print(f"[ERROR] Template PPTX not found: {tpl_path}", file=sys.stderr)
            return 1
        tpl_profile = inspect_pptx_template(tpl_path)
        tpl_profile["template_pptx"] = tpl_str
    else:
        tpl_profile = {
            "template_pptx": "",
            "canvas": None,
            "theme_colors": {},
            "theme_fonts": {},
            "master_protected_zones": [],
            "slide_layouts": [],
        }

    tpl_profile["inheritance_policy"] = tspec.get("inheritance_policy", "layout_adapt")
    tpl_profile["declared_protected_elements"] = tspec.get("protected_elements") or []
    tpl_profile["user_assets_audit"] = inspect_user_assets(brief, brief_dir=brief_dir)

    eff_tokens = merge_effective_tokens(base_tokens, tpl_profile if tpl_str else None, brief)

    args.out_profile.parent.mkdir(parents=True, exist_ok=True)
    with args.out_profile.open("w", encoding="utf-8") as f:
        yaml.safe_dump(tpl_profile, f, allow_unicode=True, sort_keys=False)

    args.out_tokens.parent.mkdir(parents=True, exist_ok=True)
    with args.out_tokens.open("w", encoding="utf-8") as f:
        yaml.safe_dump(eff_tokens, f, allow_unicode=True, sort_keys=False)

    print(f"=== Template & Asset Inspection Complete ===")
    if tpl_str:
        print(f"  Template: {tpl_profile['template_pptx']}")
        print(f"  Canvas:   {tpl_profile['canvas']['width_in']}x{tpl_profile['canvas']['height_in']} in ({tpl_profile['canvas']['aspect_ratio']})")
        print(f"  Layouts:  {len(tpl_profile['slide_layouts'])} | Master Protected Zones: {len(tpl_profile['master_protected_zones'])}")
    else:
        print("  Template: None (custom spec from scratch)")
    print(f"  Assets:   {len(tpl_profile['user_assets_audit'])} registered")
    print(f"  Outputs:  {args.out_profile} & {args.out_tokens}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
