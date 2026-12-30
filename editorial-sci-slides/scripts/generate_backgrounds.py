#!/usr/bin/env python3
"""
Stage 3 Asset Generator: Produce crisp 1920x1080 editorial backgrounds matching
the 3-tier visual choreography:
  - cover_photo_scrim: Full-bleed photo (or sleek procedural fallback) + deep-navy left-to-right scrim
  - photo_veil: Same photo bleached (~12% visibility) under warm ivory veil for Slide 2 bridge
  - gradient_warm_left / gradient_cool_left: Warm-sand -> ivory -> ice-blue wash + bottom organic wave + top-right arc
"""

import argparse
import math
from pathlib import Path
from PIL import Image, ImageDraw, ImageFilter
import yaml


def hex_to_rgb(h: str) -> tuple[int, int, int]:
    h = h.lstrip("#")
    return tuple(int(h[i : i + 2], 16) for i in (0, 2, 4))


def lerp(a: float, b: float, t: float) -> float:
    return a + (b - a) * max(0.0, min(1.0, t))


def lerp_rgb(c1: tuple[int, int, int], c2: tuple[int, int, int], t: float) -> tuple[int, int, int]:
    return (int(lerp(c1[0], c2[0], t)), int(lerp(c1[1], c2[1], t)), int(lerp(c1[2], c2[2], t)))


def make_editorial_gradient(width: int, height: int, palette: dict, warm_left: bool = True) -> Image.Image:
    """Create fast smooth 3-stop diagonal editorial wash + organic bottom wave + subtle top-right arc."""
    warm = hex_to_rgb(palette["bg_warm_sand"])
    ivory = hex_to_rgb(palette["bg_ivory"])
    cool = hex_to_rgb(palette["bg_ice_blue"])
    c_left, c_right = (warm, cool) if warm_left else (cool, warm)

    # Render smooth gradient at 1/4 resolution then upscale with BICUBIC for ultra-smooth banding-free wash
    gw, gh = width // 4, height // 4
    grad = Image.new("RGB", (gw, gh))
    px = grad.load()
    for y in range(gh):
        yn = y / max(1, gh - 1)
        for x in range(gw):
            xn = x / max(1, gw - 1)
            # Gentle diagonal bias
            t = 0.78 * xn + 0.22 * yn
            if t < 0.48:
                col = lerp_rgb(c_left, ivory, t / 0.48)
            else:
                col = lerp_rgb(ivory, c_right, (t - 0.48) / 0.52)
            px[x, y] = col

    img = grad.resize((width, height), Image.Resampling.BICUBIC).convert("RGBA")

    # Organic translucent top-right arc
    overlay = Image.new("RGBA", (width, height), (0, 0, 0, 0))
    draw = ImageDraw.Draw(overlay)
    arc_rgb = hex_to_rgb(palette["bg_arc_cool"])
    draw.ellipse(
        [int(width * 0.70), int(-height * 0.36), int(width * 1.18), int(height * 0.18)],
        fill=(*arc_rgb, 115),
    )

    # Organic gentle bottom wave
    wave_rgb = hex_to_rgb(palette["bg_wave_cool"] if warm_left else palette["bg_wave_warm"])
    pts = [(0, height)]
    steps = 48
    for i in range(steps + 1):
        u = i / steps
        x = int(u * width)
        # Smooth hill peaking around x=0.68
        y = int(height * (0.895 - 0.095 * math.sin(u * math.pi * 0.85)))
        pts.append((x, y))
    pts.append((width, height))
    draw.polygon(pts, fill=(*wave_rgb, 130))

    return Image.alpha_composite(img, overlay).convert("RGB")


def fit_cover_photo(photo_path: Path | None, width: int, height: int, palette: dict) -> Image.Image:
    """Load and center-crop photo to 16:9, or generate a clean architectural dark-slate texture fallback."""
    if photo_path and photo_path.exists():
        im = Image.open(photo_path).convert("RGB")
        src_ratio = im.width / im.height
        dst_ratio = width / height
        if src_ratio > dst_ratio:
            new_w = int(im.height * dst_ratio)
            left = (im.width - new_w) // 2
            im = im.crop((left, 0, left + new_w, im.height))
        else:
            new_h = int(im.width / dst_ratio)
            top = (im.height - new_h) // 2
            im = im.crop((0, top, im.width, top + new_h))
        return im.resize((width, height), Image.Resampling.LANCZOS)

    # Procedural editorial fallback when user hasn't supplied a photo yet
    base = Image.new("RGB", (width, height), hex_to_rgb(palette["navy"]))
    draw = ImageDraw.Draw(base, "RGBA")
    steel = hex_to_rgb(palette["steel"])
    terra = hex_to_rgb(palette["terracotta"])
    # Subtle geometric engineering rings on the right half
    cx, cy = int(width * 0.74), int(height * 0.50)
    for r, alpha in [(420, 26), (310, 34), (200, 42), (105, 55)]:
        draw.ellipse([cx - r, cy - r, cx + r, cy + r], outline=(*steel, alpha), width=3)
    draw.ellipse([cx - 55, cy - 55, cx + 55, cy + 55], fill=(*terra, 48))
    return base.filter(ImageFilter.GaussianBlur(radius=1.2))


def make_cover_scrim(photo: Image.Image, palette: dict) -> Image.Image:
    width, height = photo.size
    navy_deep = hex_to_rgb(palette["navy_deep"])
    scrim = Image.new("RGBA", (width, height))
    px = scrim.load()
    for x in range(width):
        u = x / max(1, width - 1)
        # Strong opacity on left ~38% for crystal-clear white typography, gentle reveal on right
        alpha = int(242 * (1.0 - 0.58 * (u ** 1.15)))
        for y in range(height):
            px[x, y] = (*navy_deep, alpha)
    return Image.alpha_composite(photo.convert("RGBA"), scrim).convert("RGB")


def make_photo_veil(photo: Image.Image, palette: dict) -> Image.Image:
    ivory = Image.new("RGB", photo.size, hex_to_rgb(palette["bg_ivory"]))
    return Image.blend(photo, ivory, alpha=0.87)


def main() -> int:
    parser = argparse.ArgumentParser(description="Generate 3-tier editorial slide backgrounds.")
    parser.add_argument("--tokens", type=Path, required=True, help="Path to theme_tokens.yaml")
    parser.add_argument("--blueprint", type=Path, required=True, help="Path to deck_blueprint.yaml")
    parser.add_argument("--out", type=Path, required=True, help="Output directory for PNG backgrounds")
    args = parser.parse_args()

    with args.tokens.open("r", encoding="utf-8") as f:
        tokens = yaml.safe_load(f)
    with args.blueprint.open("r", encoding="utf-8") as f:
        bp_raw = yaml.safe_load(f)
    bp = bp_raw.get("blueprint", bp_raw)

    width = int(tokens["canvas"]["render_width_px"])
    height = int(tokens["canvas"]["render_height_px"])
    palette = tokens["palette"]

    args.out.mkdir(parents=True, exist_ok=True)

    photo_str = (bp.get("visual_plan") or {}).get("cover_photo_path") or ""
    photo_path = Path(photo_str) if photo_str else None
    base_photo = fit_cover_photo(photo_path, width, height, palette)

    cover_img = make_cover_scrim(base_photo, palette)
    cover_img.save(args.out / "cover_photo_scrim.png", optimize=True)

    veil_img = make_photo_veil(base_photo, palette)
    veil_img.save(args.out / "photo_veil.png", optimize=True)

    warm_img = make_editorial_gradient(width, height, palette, warm_left=True)
    warm_img.save(args.out / "gradient_warm_left.png", optimize=True)

    cool_img = make_editorial_gradient(width, height, palette, warm_left=False)
    cool_img.save(args.out / "gradient_cool_left.png", optimize=True)

    # Clean neutral paper & dark canvases for evidence-first / data-first layouts (zero color cast on photos)
    paper_img = Image.new("RGB", (width, height), hex_to_rgb(palette.get("bg_ivory", "#FAF9F6")))
    paper_img.save(args.out / "paper_neutral.png", optimize=True)

    dark_img = Image.new("RGB", (width, height), (17, 22, 27))
    dark_img.save(args.out / "dark_neutral.png", optimize=True)

    print(f"[OK] Generated 6 background tiers in {args.out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
