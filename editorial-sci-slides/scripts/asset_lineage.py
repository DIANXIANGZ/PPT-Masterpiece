#!/usr/bin/env python3
"""
Shared Asset Lineage & Native Crop Verification Utilities.
Provides a single consistent implementation across Gate 1 (`validate_brief.py`),
Material Analysis (`analyze_assets.py`), Gate 2 (`validate_blueprint.py`),
Stage 3 (`build_deck.py`), and Gate A (`qa_audit.py`).
"""

from __future__ import annotations

import hashlib
import io
from pathlib import Path
from PIL import Image, ImageOps


def resolve_asset_path(
    raw_path: str,
    brief_dir: Path | None = None,
    assets_dir: Path | None = None,
) -> Path:
    """Resolve an asset path relative to `brief_dir` first, falling back to `assets_dir`."""
    raw = str(raw_path or "").strip()
    if not raw:
        return Path("")
    p = Path(raw)
    if p.is_absolute():
        return p
    if brief_dir is not None:
        cand = brief_dir / p
        if cand.exists() or assets_dir is None:
            return cand
    if assets_dir is not None:
        return assets_dir / p
    return p


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sha256_file(path: Path) -> str:
    return sha256_bytes(path.read_bytes())


def exif_oriented_size(path: Path) -> tuple[int, int]:
    """Return true displayed `(width, height)` after EXIF orientation without modifying the file."""
    with Image.open(path) as im:
        norm = ImageOps.exif_transpose(im)
        return norm.size


def normalized_rgba_signature(source: Path | bytes) -> tuple[tuple[int, int], str]:
    """Normalize EXIF orientation + RGBA pixel buffer to verify lossless equivalence."""
    if isinstance(source, Path):
        with Image.open(source) as im:
            norm = ImageOps.exif_transpose(im).convert("RGBA")
            return norm.size, sha256_bytes(norm.tobytes())
    with Image.open(io.BytesIO(source)) as im:
        norm = ImageOps.exif_transpose(im).convert("RGBA")
        return norm.size, sha256_bytes(norm.tobytes())


def compare_image_to_file(candidate: Path | bytes, original_path: Path) -> tuple[str, str]:
    """
    Compare candidate image (Path or embedded bytes) against a registered original file.
    Returns `(verdict, detail)` where `verdict` is one of:
      EXACT_BYTES | EXACT_PIXELS | MISMATCH | MISSING_ORIGINAL | UNREADABLE
    """
    if not original_path or not original_path.exists() or not original_path.is_file():
        return "MISSING_ORIGINAL", "缺少登记原件文件，无法比对内容摘要"

    try:
        orig_bytes = original_path.read_bytes()
        cand_bytes = candidate.read_bytes() if isinstance(candidate, Path) else candidate
    except OSError as exc:
        return "UNREADABLE", f"无法读取图片字节 ({exc})"

    h_orig = sha256_bytes(orig_bytes)
    h_cand = sha256_bytes(cand_bytes)
    if h_orig == h_cand:
        return "EXACT_BYTES", f"sha256={h_cand[:12]}"

    try:
        cand_size, cand_px = normalized_rgba_signature(cand_bytes)
        orig_size, orig_px = normalized_rgba_signature(orig_bytes)
    except Exception as exc:
        return "UNREADABLE", f"图像解码失败 ({exc})"

    if cand_size == orig_size and cand_px == orig_px:
        return "EXACT_PIXELS", f"EXIF+RGBA 像素一致 ({cand_size[0]}x{cand_size[1]}, px={cand_px[:12]})"

    return (
        "MISMATCH",
        f"字节与像素均不一致 (实际 {cand_size[0]}x{cand_size[1]} sha256={h_cand[:12]}, 期望 {orig_size[0]}x{orig_size[1]} sha256={h_orig[:12]})",
    )


def find_matching_registered_asset(
    candidate: Path | bytes,
    all_assets_by_id: dict[str, dict],
    brief_dir: Path | None,
    exclude_aid: str | None = None,
    assets_dir: Path | None = None,
) -> tuple[str | None, str | None, str | None]:
    """Check whether `candidate` matches any OTHER registered asset in `brief.user_assets`."""
    for other_aid, ua in all_assets_by_id.items():
        if exclude_aid and other_aid == exclude_aid:
            continue
        raw_p = str(ua.get("path") or "").strip()
        if not raw_p:
            continue
        op = resolve_asset_path(raw_p, brief_dir=brief_dir, assets_dir=assets_dir)
        if not op.exists():
            continue
        verdict, _ = compare_image_to_file(candidate, op)
        if verdict in ("EXACT_BYTES", "EXACT_PIXELS"):
            return other_aid, verdict, raw_p
    return None, None, None


def src_rect_pct_to_normalized(crop_pct: tuple[float, float, float, float]) -> tuple[float, float, float, float]:
    """Convert OOXML a:srcRect (l%, t%, r%, b%) to normalized [x, y, w, h] in [0, 1]."""
    l_pct, t_pct, r_pct, b_pct = crop_pct
    return (
        l_pct / 100.0,
        t_pct / 100.0,
        1.0 - (l_pct + r_pct) / 100.0,
        1.0 - (t_pct + b_pct) / 100.0,
    )
