#!/usr/bin/env python3
"""
Stage 4 Gate B Visual Renderer (`render_slides.py`).
Converts a .pptx deck to per-slide PNG images + a grid overview `contact_sheet.png`
so the agent or human reviewer can inspect visual layout, rhythm, typography, and alignment.

Backend auto-detection order:
  1. LibreOffice (`soffice --headless --convert-to pdf`) + PyMuPDF (`fitz`) or `pdftoppm`
  2. macOS Keynote via AppleScript (`export ... as slide images`)
  3. Pure-Python `pillow_preview` fallback (renders PPTX XML shapes, backgrounds, images,
     tables, and textboxes directly to 1920x1080 PNGs — works inside strict sandboxes!)
"""

import argparse
import io
import math
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from PIL import Image, ImageDraw, ImageFont

EMU_PER_INCH = 914400.0


def pdf_to_pngs(pdf_path: Path, out_dir: Path, dpi: int = 150) -> list[Path]:
    pngs: list[Path] = []
    try:
        import fitz  # PyMuPDF

        doc = fitz.open(str(pdf_path))
        zoom = dpi / 72.0
        mat = fitz.Matrix(zoom, zoom)
        for i, page in enumerate(doc, 1):
            pix = page.get_pixmap(matrix=mat, alpha=False)
            out_p = out_dir / f"slide_{i:02d}.png"
            pix.save(str(out_p))
            pngs.append(out_p)
        doc.close()
        return pngs
    except ImportError:
        pass

    if shutil.which("pdftoppm"):
        subprocess.run(
            ["pdftoppm", "-png", "-r", str(dpi), str(pdf_path), str(out_dir / "page")],
            check=True,
        )
        raw = sorted(out_dir.glob("page-*.png"))
        for i, p in enumerate(raw, 1):
            target = out_dir / f"slide_{i:02d}.png"
            p.rename(target)
            pngs.append(target)
        return pngs

    raise RuntimeError("Neither PyMuPDF (`fitz`) nor `pdftoppm` is installed to rasterize PDF.")


def render_via_libreoffice(pptx_path: Path, out_dir: Path) -> list[Path]:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        raise FileNotFoundError("LibreOffice not found")
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", tmp, str(pptx_path)],
            check=True,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )
        pdf = Path(tmp) / f"{pptx_path.stem}.pdf"
        return pdf_to_pngs(pdf, out_dir)


def render_via_keynote(pptx_path: Path, out_dir: Path) -> list[Path]:
    if sys.platform != "darwin" or not Path("/Applications/Keynote.app").exists():
        raise FileNotFoundError("Keynote.app not available")
    abs_pptx = str(pptx_path.resolve())
    abs_out = str(out_dir.resolve())
    script = f'''
    tell application "Keynote"
        set theDoc to open POSIX file "{abs_pptx}"
        export theDoc to POSIX file "{abs_out}" as slide images with properties {{image format:PNG}}
        close theDoc saving no
    end tell
    '''
    subprocess.run(["osascript", "-e", script], check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
    raw = sorted(out_dir.glob("*.png"))
    pngs: list[Path] = []
    for i, p in enumerate(raw, 1):
        target = out_dir / f"slide_{i:02d}.png"
        if p != target:
            p.rename(target)
        pngs.append(target)
    return pngs


_FONT_FALLBACK_LOG: list[str] = []


def _pick_font(font_name: str | None, bold: bool, size_px: int, italic: bool = False):
    candidates = []
    fn = (font_name or "").lower()
    if fn in ("simhei", "simsun"):
        file = "SimHei.ttf" if fn == "simhei" else "Simsun.ttc"
        candidates += [f"C:/Windows/Fonts/{file}", f"/Applications/Microsoft PowerPoint.app/Contents/Resources/DFonts/{file}"]
        if fn == "simsun":
            candidates.append("/System/Library/Fonts/Supplemental/Songti.ttc")
        else:
            candidates.append("/System/Library/Fonts/STHeiti Medium.ttc" if bold else "/System/Library/Fonts/Hiragino Sans GB.ttc")
    elif "times" in fn:
        if bold and italic:
            candidates.append("/System/Library/Fonts/Supplemental/Times New Roman Bold Italic.ttf")
        elif italic:
            candidates.append("/System/Library/Fonts/Supplemental/Times New Roman Italic.ttf")
        elif bold:
            candidates.append("/System/Library/Fonts/Supplemental/Times New Roman Bold.ttf")
        else:
            candidates.append("/System/Library/Fonts/Supplemental/Times New Roman.ttf")
    elif "songti" in fn or "宋体" in fn:
        candidates += [
            "/System/Library/Fonts/Supplemental/Songti.ttc",
            "/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc",
        ]
    elif "heiti" in fn or "黑体" in fn or "pingfang" in fn:
        candidates += [
            "/System/Library/Fonts/STHeiti Medium.ttc" if bold else "/System/Library/Fonts/Hiragino Sans GB.ttc",
            "/System/Library/Fonts/Hiragino Sans GB.ttc",
            "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc" if bold else "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        ]
    elif "georgia" in fn or "serif" in fn:
        candidates += [
            "/System/Library/Fonts/Supplemental/Georgia Bold.ttf" if bold else "/System/Library/Fonts/Supplemental/Georgia.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf" if bold else "/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf",
        ]
    fallback_candidates = [
        "/System/Library/Fonts/STHeiti Medium.ttc" if bold else "/System/Library/Fonts/Hiragino Sans GB.ttc",
        "/System/Library/Fonts/Hiragino Sans GB.ttc",
        "/System/Library/Fonts/Supplemental/Songti.ttc",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    ]
    for p in candidates:
        if Path(p).exists():
            try:
                idx = 1 if ("Songti.ttc" in p and bold) else 0
                return ImageFont.truetype(p, max(10, size_px), index=idx)
            except Exception:
                try:
                    return ImageFont.truetype(p, max(10, size_px))
                except Exception:
                    continue
    for p in fallback_candidates:
        if Path(p).exists():
            if font_name:
                msg = f"Requested font `{font_name}` unavailable on host; fell back to `{Path(p).name}`"
                if msg not in _FONT_FALLBACK_LOG:
                    _FONT_FALLBACK_LOG.append(msg)
            try:
                return ImageFont.truetype(p, max(10, size_px))
            except Exception:
                continue
    return ImageFont.load_default()


def _wrap_text(draw: ImageDraw.ImageDraw, text: str, fnt, max_w: float) -> list[str]:
    lines: list[str] = []
    for raw_line in text.split("\n"):
        if not raw_line:
            lines.append("")
            continue
        cur = ""
        for ch in raw_line:
            test = cur + ch
            bb = draw.textbbox((0, 0), test, font=fnt)
            if (bb[2] - bb[0]) > max_w and cur:
                lines.append(cur)
                cur = ch
            else:
                cur = test
        if cur:
            lines.append(cur)
    return lines


def _draw_paragraph_runs(draw: ImageDraw.ImageDraw, p, x: int, ty: int, w: int, px_per_pt: float, is_centered_badge: bool, badge_cy: int, align_enum):
    """Draw multi-run paragraph with true subscript/superscript baseline rendering and math-glyph fallback."""
    from pptx.enum.text import PP_ALIGN

    runs = list(p.runs)
    if not runs:
        return ty + 12

    r0 = runs[0]
    base_pt = r0.font.size.pt if (r0.font.size) else 16
    lh = int(base_pt * px_per_pt * (p.line_spacing or 1.25))

    if is_centered_badge:
        txt = p.text
        fnt = _pick_font(r0.font.name, bool(r0.font.bold), int(base_pt * px_per_pt))
        col = tuple(r0.font.color.rgb) + (255,) if (r0.font.color and r0.font.color.type == 1 and r0.font.color.rgb) else (255, 255, 255, 255)
        draw.text((x + w / 2, badge_cy), txt, font=fnt, fill=col, anchor="mm")
        return ty + lh

    # Flatten runs into character-level styled tokens for clean line wrapping + subscript/superscript
    styled_chars = []
    for r in runs:
        f_pt = r.font.size.pt if r.font.size else base_pt
        bold = bool(r.font.bold)
        col = tuple(r.font.color.rgb) + (255,) if (r.font.color and r.font.color.type == 1 and r.font.color.rgb) else (38, 50, 56, 255)
        baseline = 0
        if r._r.rPr is not None and r._r.rPr.get("baseline") is not None:
            try:
                baseline = int(r._r.rPr.get("baseline"))
            except ValueError:
                baseline = 0
        scale = 0.68 if baseline != 0 else 1.0
        dy = int(f_pt * px_per_pt * (0.34 if baseline < 0 else (-0.12 if baseline > 0 else 0.0)))
        for ch in r.text:
            # Use Georgia serif for mathematical symbols & en-dash so they never blank/tofu in CJK Songti fonts
            fname = "Georgia" if ch in "∂μΔ±×÷–—" else r.font.name
            fnt = _pick_font(fname, bold, int(f_pt * px_per_pt * scale), italic=bool(r.font.italic))
            cw = draw.textbbox((0, 0), ch, font=fnt)[2]
            styled_chars.append((ch, fnt, col, dy, cw))

    # Wrap into visual lines
    lines = []
    cur_line = []
    cur_w = 0
    max_w = max(40, w - 8)
    for item in styled_chars:
        if cur_w + item[4] > max_w and cur_line:
            lines.append((cur_line, cur_w))
            cur_line = [item]
            cur_w = item[4]
        else:
            cur_line.append(item)
            cur_w += item[4]
    if cur_line:
        lines.append((cur_line, cur_w))

    for ln_items, ln_w in lines:
        if align_enum == PP_ALIGN.RIGHT:
            cx = x + w - 4 - ln_w
        elif align_enum == PP_ALIGN.CENTER:
            cx = x + (w - ln_w) / 2
        else:
            cx = x + 4
        for ch, fnt, col, dy, cw in ln_items:
            draw.text((cx, ty + dy), ch, font=fnt, fill=col)
            cx += cw
        ty += lh
    return ty


def render_via_pillow_preview(pptx_path: Path, out_dir: Path) -> list[Path]:
    """Pure-Python preview renderer from python-pptx shapes (sandbox-safe visual verification)."""
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE, MSO_SHAPE
    from pptx.enum.text import PP_ALIGN

    prs = Presentation(str(pptx_path))
    w_in = prs.slide_width / EMU_PER_INCH
    h_in = prs.slide_height / EMU_PER_INCH
    W = 1920
    H = int(round(W * (h_in / w_in)))
    px_per_in = W / w_in
    px_per_pt = px_per_in / 72.0

    def to_px(emu):
        return int(round((emu / EMU_PER_INCH) * px_per_in))

    def render_shape_list(shapes, canvas, draw, skip_placeholders: bool):
        from pptx.oxml.ns import qn
        for shp in shapes:
            if skip_placeholders and shp.is_placeholder:
                continue
            # Skip hidden shapes in preview
            hidden = False
            for nv_tag in ("p:nvPicPr", "p:nvSpPr", "p:nvGrpSpPr"):
                nv = shp._element.find(qn(nv_tag))
                if nv is not None:
                    cNvPr = nv.find(qn("p:cNvPr"))
                    if cNvPr is not None and str(cNvPr.get("hidden") or "").lower() in ("1", "true"):
                        hidden = True
            if hidden:
                continue
            if shp.shape_type == MSO_SHAPE_TYPE.GROUP:
                render_shape_list(shp.shapes, canvas, draw, skip_placeholders=skip_placeholders)
                continue
            x, y, w, h = to_px(shp.left), to_px(shp.top), to_px(shp.width), to_px(shp.height)

            if shp.shape_type == MSO_SHAPE_TYPE.PICTURE:
                im = Image.open(io.BytesIO(shp.image.blob)).convert("RGBA")
                sr = shp._element.find(".//" + qn("a:srcRect"))
                if sr is not None:
                    l_f = int(sr.get("l") or 0) / 100000.0
                    t_f = int(sr.get("t") or 0) / 100000.0
                    r_f = int(sr.get("r") or 0) / 100000.0
                    b_f = int(sr.get("b") or 0) / 100000.0
                    if any((l_f, t_f, r_f, b_f)) and (l_f + r_f) < 0.999 and (t_f + b_f) < 0.999:
                        iw, ih = im.size
                        im = im.crop((
                            int(round(iw * max(0.0, l_f))),
                            int(round(ih * max(0.0, t_f))),
                            max(1, int(round(iw * min(1.0, 1.0 - r_f)))),
                            max(1, int(round(ih * min(1.0, 1.0 - b_f)))),
                        ))
                im = im.resize((max(1, w), max(1, h)), Image.Resampling.LANCZOS)
                canvas.alpha_composite(im, (x, y))
                continue

            if shp.has_table:
                tbl = shp.table
                cy = y
                for r_i, row in enumerate(tbl.rows):
                    rh = to_px(row.height)
                    cx = x
                    for c_i, cell in enumerate(row.cells):
                        cw = to_px(tbl.columns[c_i].width)
                        if r_i == 0:
                            draw.line([(cx, cy), (cx + cw, cy)], fill=(19, 52, 71, 255), width=3)
                            draw.line([(cx, cy + rh), (cx + cw, cy + rh)], fill=(19, 52, 71, 255), width=2)
                        elif r_i == len(tbl.rows) - 1:
                            draw.line([(cx, cy + rh), (cx + cw, cy + rh)], fill=(19, 52, 71, 255), width=2)
                        else:
                            draw.line([(cx, cy + rh), (cx + cw, cy + rh)], fill=(197, 205, 210, 255), width=1)
                        txt = cell.text.strip()
                        if txt:
                            _draw_paragraph_runs(
                                draw, cell.text_frame.paragraphs[0], cx + 4, cy + max(10, rh // 3),
                                cw - 8, px_per_pt, False, cy + rh // 2, cell.text_frame.paragraphs[0].alignment
                            )
                        cx += cw
                    cy += rh
                continue

            fill_rgba = None
            try:
                if shp.fill.type == 1 and shp.fill.fore_color and shp.fill.fore_color.rgb:
                    fill_rgba = tuple(shp.fill.fore_color.rgb) + (255,)
            except Exception:
                pass

            if fill_rgba:
                is_oval = shp.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE and shp.auto_shape_type == MSO_SHAPE.OVAL
                if is_oval:
                    draw.ellipse([x, y, x + max(1, w), y + max(1, h)], fill=fill_rgba)
                else:
                    draw.rectangle([x, y, x + max(1, w), y + max(1, h)], fill=fill_rgba)

            if shp.has_text_frame and shp.text_frame.text.strip():
                ty = y + 4
                is_centered_badge = shp.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE and shp.auto_shape_type == MSO_SHAPE.OVAL
                for p in shp.text_frame.paragraphs:
                    if not p.text.strip():
                        ty += 12
                        continue
                    ty = _draw_paragraph_runs(draw, p, x, ty, w, px_per_pt, is_centered_badge, y + h // 2, p.alignment)

    pngs: list[Path] = []
    for idx, slide in enumerate(prs.slides, 1):
        canvas = Image.new("RGBA", (W, H), (250, 249, 246, 255))
        draw = ImageDraw.Draw(canvas)
        # Render Master & Layout fixed shapes (logos, headers, banners) beneath slide content
        try:
            render_shape_list(slide.slide_layout.slide_master.shapes, canvas, draw, skip_placeholders=True)
            render_shape_list(slide.slide_layout.shapes, canvas, draw, skip_placeholders=True)
        except Exception:
            pass
        render_shape_list(slide.shapes, canvas, draw, skip_placeholders=False)

        out_p = out_dir / f"slide_{idx:02d}.png"
        canvas.convert("RGB").save(out_p, optimize=True)
        pngs.append(out_p)
    return pngs


def make_contact_sheet(slide_pngs: list[Path], out_path: Path, cols: int = 3):
    if not slide_pngs:
        return
    thumbs = []
    tw, th = 640, 360
    for p in slide_pngs:
        im = Image.open(p).convert("RGB").resize((tw, th), Image.Resampling.LANCZOS)
        thumbs.append(im)

    rows = math.ceil(len(thumbs) / cols)
    pad = 24
    sheet_w = cols * tw + (cols + 1) * pad
    sheet_h = rows * th + (rows + 1) * pad
    sheet = Image.new("RGB", (sheet_w, sheet_h), (240, 242, 245))
    draw = ImageDraw.Draw(sheet)

    for idx, im in enumerate(thumbs):
        r, c = divmod(idx, cols)
        x = pad + c * (tw + pad)
        y = pad + r * (th + pad)
        sheet.paste(im, (x, y))
        draw.rectangle([x - 1, y - 1, x + tw, y + th], outline=(180, 188, 194), width=1)

    sheet.save(out_path, optimize=True)
    print(f"[OK] Saved contact sheet ({len(thumbs)} slides) -> {out_path}")


def main() -> int:
    parser = argparse.ArgumentParser(description="Render PPTX slides to PNGs and contact sheet.")
    parser.add_argument("--pptx", type=Path, required=True)
    parser.add_argument("--out", type=Path, required=True)
    parser.add_argument("--backend", choices=["auto", "libreoffice", "keynote", "pillow_preview"], default="auto")
    parser.add_argument("--preview-width", type=int, default=0, help="Optional width (e.g. 1600) to resize rendered PNGs.")
    parser.add_argument("--thumb-width", type=int, default=0, help="Optional thumbnail width (e.g. 400) for round-1 contact sheet.")
    args = parser.parse_args()

    if not args.pptx.exists():
        print(f"[ERROR] PPTX not found: {args.pptx}", file=sys.stderr)
        return 1

    args.out.mkdir(parents=True, exist_ok=True)
    backends = ["libreoffice", "keynote", "pillow_preview"] if args.backend == "auto" else [args.backend]

    pngs: list[Path] = []
    used_backend = ""
    last_err = None
    for b in backends:
        try:
            if b == "libreoffice":
                pngs = render_via_libreoffice(args.pptx, args.out)
            elif b == "keynote":
                pngs = render_via_keynote(args.pptx, args.out)
            elif b == "pillow_preview":
                pngs = render_via_pillow_preview(args.pptx, args.out)
            if pngs:
                used_backend = b
                print(f"[OK] Rendered {len(pngs)} slides via `{b}` -> {args.out}")
                break
        except Exception as exc:
            last_err = exc

    if not pngs:
        print(f"[ERROR] Could not render slides ({last_err}).", file=sys.stderr)
        return 2

    if args.preview_width > 0:
        for p in pngs:
            with Image.open(p) as im:
                nw = args.preview_width
                nh = int(round(nw * (im.height / max(1, im.width))))
                im.resize((nw, nh), Image.Resampling.LANCZOS).save(p, optimize=True)

    notice_lines = [f"Render Backend: {used_backend}"]
    if used_backend == "pillow_preview":
        warn = (
            "[LIMITATION] Rendered via simplified `pillow_preview` fallback (LibreOffice/Keynote unavailable). "
            "Do NOT treat simplified preview as equivalent to actual PowerPoint playback verification."
        )
        print(warn)
        notice_lines.append(warn)
    if _FONT_FALLBACK_LOG:
        for fm in _FONT_FALLBACK_LOG:
            print(f"[FONT FALLBACK] {fm}")
            notice_lines.append(f"Font fallback: {fm}")
    (args.out / "render_notice.txt").write_text("\n".join(notice_lines) + "\n", encoding="utf-8")

    make_contact_sheet(pngs, args.out / "contact_sheet.png")
    if args.thumb_width > 0:
        tdir = args.out / f"thumbnails_{args.thumb_width}px"
        tdir.mkdir(parents=True, exist_ok=True)
        t_pngs = []
        for p in pngs:
            with Image.open(p) as im:
                nw = args.thumb_width
                nh = int(round(nw * (im.height / max(1, im.width))))
                tp = tdir / p.name
                im.resize((nw, nh), Image.Resampling.LANCZOS).save(tp, optimize=True)
                t_pngs.append(tp)
        make_contact_sheet(t_pngs, args.out / f"contact_sheet_{args.thumb_width}px.png")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
