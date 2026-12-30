#!/usr/bin/env python3
"""
F02 Real Material Content Analyzer (`analyze_assets.py`).

Inspects registered image assets (read-only) before blueprint authoring:
  - True EXIF-oriented dimensions `(width_px, height_px)`, aspect ratio, orientation (`landscape`|`portrait`|`square`)
  - Sharpness / edge-energy metric (Pillow FIND_EDGES variance)
  - Meaningful low-variance negative-space zone detection (4 quadrants: luminance + edge energy)
    -> Only recommends in-photo negative-space title placement when confidence is high;
       otherwise recommends `preserve_full` + external text column!
  - Respects explicit user annotations (`protected_regions`, `focus_regions`) as highest priority.
  - Evaluates requested detail windows (`source_rect`) against `min_detail_px` (default 220px):
    flags `INSUFFICIENT_DETAIL` with a concrete close-up photo request instead of inventing detail.
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path
from PIL import Image, ImageFilter, ImageOps, ImageStat
import yaml

sys.path.insert(0, str(Path(__file__).resolve().parent))
from asset_lineage import resolve_asset_path, sha256_file


def _region_stats(gray: Image.Image, edges: Image.Image, box_norm: tuple[float, float, float, float]) -> dict:
    w, h = gray.size
    x, y, bw, bh = box_norm
    crop_box = (
        int(round(x * w)),
        int(round(y * h)),
        max(1, int(round((x + bw) * w))),
        max(1, int(round((y + bh) * h))),
    )
    g_crop = gray.crop(crop_box)
    e_crop = edges.crop(crop_box)
    g_stat = ImageStat.Stat(g_crop)
    e_stat = ImageStat.Stat(e_crop)
    return {
        "mean_luma": round(float(g_stat.mean[0]), 1),
        "luma_std": round(float(g_stat.stddev[0]), 1),
        "edge_energy": round(float(e_stat.mean[0]), 2),
    }


def _boxes_overlap(a: tuple[float, float, float, float], b: tuple[float, float, float, float]) -> bool:
    ax, ay, aw, ah = a
    bx, by, bw, bh = b
    return not (ax + aw <= bx or bx + bw <= ax or ay + ah <= by or by + bh <= ay)


def analyze_single_image(
    img_path: Path,
    protected_regions: list[dict] | None = None,
    focus_regions: list[dict] | None = None,
    min_detail_px: int = 220,
    purpose: str = "evidence",
) -> dict:
    if not img_path.exists() or not img_path.is_file():
        return {"status": "MISSING", "error": f"Asset file not found: {img_path.name}"}

    with Image.open(img_path) as raw:
        im = ImageOps.exif_transpose(raw).convert("RGB")
        w, h = im.size
        ar = w / max(1, h)
        if ar >= 1.15:
            orientation = "landscape"
        elif ar <= 0.85:
            orientation = "portrait"
        else:
            orientation = "square"

        # Downsample copy purely in memory for fast, consistent edge/luma statistics
        scale = min(1.0, 640.0 / max(w, h))
        sw, sh = max(16, int(round(w * scale))), max(16, int(round(h * scale)))
        small_gray = im.resize((sw, sh), Image.Resampling.BILINEAR).convert("L")
        small_edges = small_gray.filter(ImageFilter.FIND_EDGES)
        overall_edge = round(float(ImageStat.Stat(small_edges).mean[0]), 2)

        protected_entries = [
            {
                "label": str(pr.get("label", "protected")),
                "rect": [float(v) for v in pr["rect"]],
                "source": "user_annotated",
            }
            for pr in (protected_regions or [])
            if isinstance(pr, dict) and isinstance(pr.get("rect"), list) and len(pr["rect"]) == 4
        ]
        protected_boxes = [tuple(pe["rect"]) for pe in protected_entries]

        # Classify 4 corner regions into: protected_regions (excluded), safe_text_regions, uncertain_regions
        quads = {
            "top_left": (0.04, 0.06, 0.36, 0.30),
            "top_right": (0.60, 0.06, 0.36, 0.30),
            "bottom_left": (0.04, 0.62, 0.36, 0.30),
            "bottom_right": (0.60, 0.62, 0.36, 0.30),
        }
        candidates = []
        safe_text_regions = []
        uncertain_regions = []
        for qname, qbox in quads.items():
            if any(_boxes_overlap(qbox, pb) for pb in protected_boxes):
                continue
            st = _region_stats(small_gray, small_edges, qbox)
            if st["edge_energy"] <= 8.5 and st["luma_std"] <= 26.0:
                tone = "dark" if st["mean_luma"] < 75.0 else ("light" if st["mean_luma"] > 195.0 else "mid")
                if tone in ("dark", "light"):
                    entry = {
                        "zone": qname,
                        "norm_rect": list(qbox),
                        "tone": tone,
                        **st,
                    }
                    candidates.append(entry)
                    if purpose == "atmosphere" and st["edge_energy"] <= 4.5 and st["luma_std"] <= 16.0:
                        safe_text_regions.append({**entry, "reason": "uniform_background_confirmed"})
                    else:
                        uncertain_regions.append({
                            **entry,
                            "reason": "低纹理不代表可覆盖（可能含远景、蒸汽、投影或视线通道），建议优先保留完整图外置排字",
                        })
        candidates.sort(key=lambda c: (c["edge_energy"], c["luma_std"]))
        safe_text_regions.sort(key=lambda c: (c["edge_energy"], c["luma_std"]))
        uncertain_regions.sort(key=lambda c: (c["edge_energy"], c["luma_std"]))

        detail_checks = []
        for fr in (focus_regions or []):
            if not isinstance(fr, dict) or not isinstance(fr.get("rect"), list) or len(fr["rect"]) != 4:
                continue
            fx, fy, fw, fh = [float(v) for v in fr["rect"]]
            cw_px = int(round(w * fw))
            ch_px = int(round(h * fh))
            sub_st = _region_stats(small_gray, small_edges, (fx, fy, fw, fh))
            adequate = min(cw_px, ch_px) >= min_detail_px
            detail_checks.append({
                "label": str(fr.get("label", "focus")),
                "rect": [fx, fy, fw, fh],
                "crop_px": [cw_px, ch_px],
                "edge_energy": sub_st["edge_energy"],
                "status": "OK" if adequate else "INSUFFICIENT_DETAIL",
                "recommendation": (
                    "细节分辨率满足局部放大要求"
                    if adequate
                    else f"原图局部仅 {cw_px}x{ch_px} px（低于阈值 {min_detail_px} px），细节不可辨，请补充该部位近照，严禁凭空补画纹理或裂纹"
                ),
            })

        if orientation == "portrait":
            layout_hint = "split_column_preserve_full"
        elif safe_text_regions and min(w, h) >= 720:
            layout_hint = f"negative_space_{safe_text_regions[0]['tone']}_{safe_text_regions[0]['zone']}"
        elif candidates and min(w, h) >= 720 and purpose == "atmosphere":
            layout_hint = f"negative_space_{candidates[0]['tone']}_{candidates[0]['zone']}"
        else:
            layout_hint = "preserve_full_external_text"

        return {
            "status": "OK",
            "sha256": sha256_file(img_path),
            "width_px": w,
            "height_px": h,
            "aspect_ratio": round(ar, 3),
            "orientation": orientation,
            "overall_edge_energy": overall_edge,
            "resolution_tier": "high" if min(w, h) >= 900 else ("medium" if min(w, h) >= 450 else "low"),
            "protected_regions": protected_entries,
            "safe_text_regions": safe_text_regions,
            "uncertain_regions": uncertain_regions,
            "negative_space_candidates": candidates,
            "recommended_strategy": layout_hint,
            "alternative_layouts": ["preserve_full_external_text", "split_column_preserve_full"],
            "focus_region_checks": detail_checks,
        }


def analyze_brief_assets(brief_data: dict, brief_dir: Path | None = None, min_detail_px: int = 220) -> dict:
    br = brief_data.get("brief", brief_data)
    report: dict[str, dict] = {}
    for ua in br.get("user_assets") or []:
        if not isinstance(ua, dict) or not ua.get("asset_id"):
            continue
        aid = str(ua["asset_id"])
        raw_p = str(ua.get("path") or "").strip()
        resolved = resolve_asset_path(raw_p, brief_dir=brief_dir)
        info = analyze_single_image(
            resolved,
            protected_regions=ua.get("protected_regions"),
            focus_regions=ua.get("focus_regions"),
            min_detail_px=min_detail_px,
            purpose=str(ua.get("purpose", "evidence")),
        )
        info["path"] = raw_p
        info["purpose"] = ua.get("purpose", "evidence")
        info["usage_rule"] = ua.get("usage_rule", "optional")
        report[aid] = info
    return {"assets": report}


def main() -> int:
    parser = argparse.ArgumentParser(description="F02: Read-only material content analysis for slide composition.")
    parser.add_argument("--brief", type=Path, required=True, help="Path to brief.yaml")
    parser.add_argument("--out", type=Path, required=True, help="Output YAML report path")
    parser.add_argument("--min-detail-px", type=int, default=220, help="Minimum cropped short-side pixels for legible detail")
    args = parser.parse_args()

    data = yaml.safe_load(args.brief.open("r", encoding="utf-8"))
    result = analyze_brief_assets(data, brief_dir=args.brief.parent, min_detail_px=args.min_detail_px)
    args.out.parent.mkdir(parents=True, exist_ok=True)
    args.out.write_text(yaml.safe_dump(result, allow_unicode=True, sort_keys=False), encoding="utf-8")

    print(f"=== F02 Asset Content Analysis: {args.brief.name} ===")
    for aid, info in result["assets"].items():
        if info["status"] != "OK":
            print(f"  [MISS] {aid}: {info.get('error')}")
            continue
        print(
            f"  [OK]   {aid}: {info['width_px']}x{info['height_px']} ({info['orientation']}, AR={info['aspect_ratio']}) "
            f"-> strategy={info['recommended_strategy']}"
        )
        for fc in info.get("focus_region_checks") or []:
            if fc["status"] != "OK":
                print(f"         [WARN] focus `{fc['label']}`: {fc['recommendation']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
