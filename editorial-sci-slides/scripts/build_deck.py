#!/usr/bin/env python3
"""
Stage 3 Deterministic PPTX Compiler (`build_deck.py`) — Dual-Mode (`preset` & `custom`).

Mode A (`preset`):
  Starts from a clean 16:9 canvas, stamps 3-tier editorial backgrounds, and compiles
  L01..L13 with native editable textboxes, tables, subscripts/superscripts, and Speaker Notes.

Mode B (`custom`):
  - If `template_pptx` is provided, opens the user's .pptx directly (preserving Slide Masters,
    Layouts, Logos, Themes, and Header/Footer bars), removes template sample slides, instantiates
    each slide on its mapped `template_layout_index`, clears unused empty placeholders, and
    auto-avoids `protected_zones` (such as top-right institutional logos).
  - Resolves `user_assets` via `asset_id` with strict `preserve_full` aspect-ratio fidelity
    (zero stretching, zero axis cropping) or `allow_crop_fill`.
  - Honors `effective_tokens.yaml` custom colors, fonts, canvas size, and chrome switches.
"""

import argparse
import re
from pathlib import Path
from PIL import Image, ImageDraw
import yaml
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Cm, Inches, Pt


def set_run_fonts(run, latin_font: str, ea_font: str | None = None):
    """Set BOTH Latin (<a:latin>) and East Asian (<a:ea>) font typefaces in PPTX XML."""
    run.font.name = latin_font
    rPr = run._r.get_or_add_rPr()
    ea_name = ea_font or latin_font
    existing_ea = rPr.find(qn("a:ea"))
    if existing_ea is not None:
        existing_ea.set("typeface", ea_name)
    else:
        ea_el = OxmlElement("a:ea")
        ea_el.set("typeface", ea_name)
        rPr.append(ea_el)


def rgb(hex_str: str) -> RGBColor:
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def hex_to_tuple(hex_str: str) -> tuple[int, int, int]:
    h = hex_str.lstrip("#")
    return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def set_cell_borders(cell, top=None, bottom=None, left=None, right=None):
    """Apply clean academic 3-line table borders (zero vertical borders)."""
    tcPr = cell._tc.get_or_add_tcPr()
    for tag_name, spec in (("lnT", top), ("lnB", bottom), ("lnL", left), ("lnR", right)):
        existing = tcPr.find(qn(f"a:{tag_name}"))
        if existing is not None:
            tcPr.remove(existing)
        ln = OxmlElement(f"a:{tag_name}")
        if spec is None:
            noFill = OxmlElement("a:noFill")
            ln.append(noFill)
        else:
            width_pt, color_hex = spec
            ln.set("w", str(int(width_pt * 12700)))
            ln.set("cap", "flat")
            solid = OxmlElement("a:solidFill")
            srgb = OxmlElement("a:srgbClr")
            srgb.set("val", color_hex.lstrip("#").upper())
            solid.append(srgb)
            ln.append(solid)
        tcPr.append(ln)


def clear_existing_slides(prs: Presentation):
    """Safely remove sample slides from an imported user template while keeping Masters/Layouts intact."""
    sldIdLst = prs.slides._sldIdLst
    for sldId in list(sldIdLst):
        rId = sldId.rId
        prs.part.drop_rel(rId)
        sldIdLst.remove(sldId)


def strip_empty_placeholders(slide):
    """Remove unused empty placeholder shapes on instantiated template slides so no 'Click to add text' lingers."""
    for shp in list(slide.shapes):
        if shp.is_placeholder:
            has_txt = shp.has_text_frame and shp.text_frame.text.strip() != ""
            if not has_txt:
                sp = shp._element
                sp.getparent().remove(sp)


class DeckBuilder:
    def __init__(
        self,
        bp: dict,
        tokens: dict,
        assets_dir: Path,
        brief: dict | None = None,
        template_profile: dict | None = None,
        brief_dir: Path | None = None,
    ):
        self.bp = bp
        self.tokens = tokens
        self.assets_dir = assets_dir
        self.brief = brief or {}
        self.brief_dir = brief_dir
        self.tpl_profile = template_profile or {}
        self.meta = bp["deck_meta"]
        self.mode = self.meta.get("mode") or self.brief.get("mode") or "preset"
        self.lang = self.meta.get("language", "zh")
        self.pal = tokens["palette"]
        self.c = tokens["canvas"]
        self.fs = tokens["font_sizes_pt"]
        self.typo = tokens["typography"]["en" if self.lang == "en" else "zh"]
        self.chrome = tokens.get("chrome") or {
            "show_header_rule": True,
            "show_footer_rule": True,
            "show_takeaway": True,
            "show_page_num": True,
            "page_num_format": "padded",
        }

        # Index user_assets by asset_id for O(1) lookup
        self.user_assets_by_id: dict[str, dict] = {}
        for ua in self.brief.get("user_assets") or []:
            if isinstance(ua, dict) and ua.get("asset_id"):
                self.user_assets_by_id[ua["asset_id"]] = ua

        # Open user template if specified in custom mode; otherwise create fresh presentation
        tpl_path_str = (
            self.meta.get("template_pptx")
            or (self.brief.get("template_spec") or {}).get("template_pptx")
            or ""
        ).strip()
        tpl_path = Path(tpl_path_str) if tpl_path_str else None
        if tpl_path and not tpl_path.is_absolute() and self.brief_dir:
            tpl_path = self.brief_dir / tpl_path
        self.using_template = False
        if self.mode == "custom" and tpl_path and tpl_path.exists():
            self.prs = Presentation(str(tpl_path))
            clear_existing_slides(self.prs)
            self.using_template = True
            self.blank_layout = self._pick_cleanest_layout()
        else:
            self.prs = Presentation()
            canvas_cm = self.meta.get("canvas_cm")
            if isinstance(canvas_cm, list) and len(canvas_cm) == 2:
                self.prs.slide_width = Cm(float(canvas_cm[0]))
                self.prs.slide_height = Cm(float(canvas_cm[1]))
            else:
                self.prs.slide_width = Inches(self.c["width_in"])
                self.prs.slide_height = Inches(self.c["height_in"])
            self.blank_layout = self.prs.slide_layouts[6]

        self.total_slides = len(bp["slides"])

    def _pick_cleanest_layout(self):
        # Prefer a layout literally named "Blank" or with the fewest placeholders
        for lay in self.prs.slide_layouts:
            if lay.name.strip().lower() in ("blank", "空白"):
                return lay
        return min(self.prs.slide_layouts, key=lambda l: len(l.placeholders))

    def _get_protected_zones(self, layout_idx: int | None) -> list[dict]:
        zones = list(self.tpl_profile.get("master_protected_zones") or [])
        if layout_idx is not None:
            for lay in self.tpl_profile.get("slide_layouts") or []:
                if lay.get("index") == layout_idx:
                    zones.extend(lay.get("protected_zones") or [])
                    break
        return zones

    def _safe_header_width(self, ml: float, default_cw: float, title_y: float, layout_idx: int | None) -> float:
        """Trim title width if a master/layout protected zone (e.g. top-right logo) occupies the header band."""
        right_limit = ml + default_cw
        for pz in self._get_protected_zones(layout_idx):
            # Overlaps header vertical band and sits on right half
            if pz["y1"] < (title_y + 0.90) and pz["y2"] > (title_y - 0.15) and pz["x1"] > self.c["width_in"] * 0.55:
                right_limit = min(right_limit, pz["x1"] - 0.25)
        return max(4.0, right_limit - ml)

    # ------------------------------------------------------------------
    # Low-level primitives
    # ------------------------------------------------------------------
    def add_bg(self, slide, tier: str):
        if tier == "template_inherited":
            return
        bg_path = self.assets_dir / "backgrounds" / f"{tier}.png"
        if not bg_path.exists():
            bg_path = self.assets_dir / f"{tier}.png"
        if bg_path.exists():
            pic = slide.shapes.add_picture(
                str(bg_path), Inches(0), Inches(0), width=self.prs.slide_width, height=self.prs.slide_height
            )
            pic.name = "__background__"

    def add_rect(self, slide, x, y, w, h, fill_hex, line_hex=None, line_pt=0, name="shape"):
        shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
        shp.name = name
        if fill_hex:
            shp.fill.solid()
            shp.fill.fore_color.rgb = rgb(fill_hex)
        else:
            shp.fill.background()
        if line_hex and line_pt > 0:
            shp.line.color.rgb = rgb(line_hex)
            shp.line.width = Pt(line_pt)
        else:
            shp.line.fill.background()
        return shp

    def add_oval(self, slide, x, y, w, h, fill_hex, line_hex=None, line_pt=0, text="", text_hex="#FFFFFF", font_pt=12, name="oval"):
        shp = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(w), Inches(h))
        shp.name = name
        if fill_hex:
            shp.fill.solid()
            shp.fill.fore_color.rgb = rgb(fill_hex)
        else:
            shp.fill.background()
        if line_hex and line_pt > 0:
            shp.line.color.rgb = rgb(line_hex)
            shp.line.width = Pt(line_pt)
        else:
            shp.line.fill.background()
        if text:
            tf = shp.text_frame
            tf.word_wrap = False
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            r = p.add_run()
            r.text = str(text)
            r.font.name = self.typo["kpi_font"]
            r.font.size = Pt(font_pt)
            r.font.bold = True
            r.font.color.rgb = rgb(text_hex)
        return shp

    def _append_rich_runs(self, paragraph, text: str, font_name: str, font_pt: float, color_hex: str, bold: bool):
        """Parse _{sub} and ^{sup} tokens into native PowerPoint subscript/superscript XML runs."""
        pattern = re.compile(r"(_\{[^}]+\}|\^\{[^}]+\})")
        parts = pattern.split(str(text))
        for part in parts:
            if not part:
                continue
            r = paragraph.add_run()
            if part.startswith("_{") and part.endswith("}"):
                r.text = part[2:-1]
                r.font.name = self.typo["kpi_font"]
                r.font.size = Pt(font_pt)
                r.font.bold = bold
                r.font.color.rgb = rgb(color_hex)
                r._r.get_or_add_rPr().set("baseline", "-25000")
            elif part.startswith("^{") and part.endswith("}"):
                r.text = part[2:-1]
                r.font.name = self.typo["kpi_font"]
                r.font.size = Pt(font_pt)
                r.font.bold = bold
                r.font.color.rgb = rgb(color_hex)
                r._r.get_or_add_rPr().set("baseline", "30000")
            else:
                r.text = part
                r.font.name = font_name
                r.font.size = Pt(font_pt)
                r.font.bold = bold
                r.font.color.rgb = rgb(color_hex)

    def add_textbox(
        self,
        slide,
        x,
        y,
        w,
        h,
        text,
        font_pt=16,
        color_hex=None,
        bold=False,
        font_name=None,
        align=PP_ALIGN.LEFT,
        line_spacing=1.22,
        name="textbox",
    ):
        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tb.name = name
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.02)
        tf.margin_right = Inches(0.02)
        tf.margin_top = Inches(0.02)
        tf.margin_bottom = Inches(0.02)
        lines = str(text).split("\n")
        for i, line in enumerate(lines):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = align
            p.line_spacing = line_spacing
            self._append_rich_runs(
                p, line, font_name or self.typo["body_font"], font_pt, color_hex or self.pal["ink"], bold
            )
        return tb

    def add_header(self, slide, sdata: dict, layout_idx: int | None):
        ml = self.c["margin_left_in"]
        cw = self.c["width_in"] - ml - self.c["margin_right_in"]
        kicker = sdata.get("kicker")
        title = sdata.get("title", "")
        accent_line = sdata.get("title_accent_line")

        if kicker:
            title_y = max(0.56, self.c["margin_top_in"] + 0.14)
            hdr_w = self._safe_header_width(ml, cw, title_y, layout_idx)
            self.add_textbox(
                slide, ml, max(0.24, title_y - 0.28), hdr_w, 0.28, kicker,
                font_pt=self.fs["kicker"], color_hex=self.pal["muted"], name="kicker"
            )
        else:
            title_y = self.c["margin_top_in"]
            hdr_w = self._safe_header_width(ml, cw, title_y, layout_idx)

        if accent_line:
            tb = slide.shapes.add_textbox(Inches(ml), Inches(title_y), Inches(hdr_w), Inches(1.05))
            tb.name = "title"
            tf = tb.text_frame
            tf.word_wrap = True
            p1 = tf.paragraphs[0]
            self._append_rich_runs(p1, title, self.typo["title_font"], self.fs["slide_title"], self.pal["navy"], True)
            p2 = tf.add_paragraph()
            self._append_rich_runs(p2, accent_line, self.typo["title_font"], self.fs["slide_title"], self.pal["terracotta"], True)
            rule_y = title_y + 1.12
        else:
            self.add_textbox(
                slide, ml, title_y, hdr_w, 0.68, title,
                font_pt=self.fs["slide_title"], color_hex=self.pal["navy"],
                bold=True, font_name=self.typo["title_font"], name="title"
            )
            rule_y = max(self.c["header_rule_y_in"], title_y + 0.78)

        if self.chrome.get("show_header_rule", True):
            self.add_rect(slide, ml, rule_y, cw, 0.012, self.pal["hairline"], name="header_rule")
        return rule_y + 0.18

    def add_takeaway_and_footer(self, slide, sdata: dict, show_page_num: bool = True):
        ml = self.c["margin_left_in"]
        cw = self.c["width_in"] - ml - self.c["margin_right_in"]

        takeaway = (sdata.get("takeaway") or "").strip()
        if takeaway and self.chrome.get("show_takeaway", True):
            self.add_textbox(
                slide, ml, self.c["takeaway_y_in"], cw, 0.52, takeaway,
                font_pt=self.fs["takeaway"], color_hex=self.pal["terracotta"],
                bold=True, font_name=self.typo["title_font"], name="takeaway"
            )

        footer_left = (sdata.get("footer_left") or "").strip()
        want_pnum = show_page_num and self.chrome.get("show_page_num", True)
        if (footer_left or want_pnum) and self.chrome.get("show_footer_rule", True):
            self.add_rect(slide, ml, self.c["footer_rule_y_in"], cw, 0.010, self.pal["hairline"], name="footer_rule")
        if footer_left:
            self.add_textbox(
                slide, ml, self.c["footer_y_in"], cw - 1.4, 0.36, footer_left,
                font_pt=self.fs["footer"], color_hex=self.pal["muted"],
                font_name=self.typo["footer_font"], name="footer_left"
            )
        if want_pnum:
            snum = sdata["slide_number"]
            if self.chrome.get("page_num_format", "padded") == "simple":
                pstr = str(snum)
            else:
                pstr = f"{snum:02d} / {self.total_slides:02d}"
            self.add_textbox(
                slide, ml + cw - 1.3, self.c["footer_y_in"], 1.3, 0.36, pstr,
                font_pt=self.fs["page_num"], color_hex=self.pal["muted"],
                font_name=self.typo["kpi_font"], align=PP_ALIGN.RIGHT, name="page_num"
            )

    def add_notes(self, slide, sdata: dict):
        notes_text = (sdata.get("speaker_notes") or "").strip()
        if notes_text:
            slide.notes_slide.notes_text_frame.text = notes_text

    # ------------------------------------------------------------------
    # Built-in Visual Renderers + Fidelity-Locked User Asset Placement
    # ------------------------------------------------------------------
    def _place_picture_with_policy(
        self, slide, img_path: Path, x: float, y: float, w: float, h: float, crop_policy: str, shape_name: str, caption: str = ""
    ):
        cap_h = 0.36 if caption else 0.0
        avail_h = max(0.5, h - cap_h)
        with Image.open(img_path) as im:
            iw, ih = im.width, im.height
        ar = iw / max(1, ih)
        box_ar = w / max(0.1, avail_h)

        if crop_policy == "allow_crop_fill":
            # Center-crop temp copy to exact slot aspect ratio so PowerPoint displays zero distortion
            with Image.open(img_path) as im:
                im_rgb = im.convert("RGBA")
                if ar > box_ar:
                    new_w = int(ih * box_ar)
                    left = (iw - new_w) // 2
                    im_rgb = im_rgb.crop((left, 0, left + new_w, ih))
                else:
                    new_h = int(iw / box_ar)
                    top = (ih - new_h) // 2
                    im_rgb = im_rgb.crop((0, top, iw, top + new_h))
                crop_dir = self.assets_dir / "cropped_cache"
                crop_dir.mkdir(parents=True, exist_ok=True)
                out_crop = crop_dir / f"{shape_name.replace(':', '_')}.png"
                im_rgb.save(out_crop)
            pic = slide.shapes.add_picture(str(out_crop), Inches(x), Inches(y), width=Inches(w), height=Inches(avail_h))
            pic.name = shape_name
            cap_y = y + avail_h + 0.04
        else:
            # preserve_full: strict aspect ratio fit centered in slot, ZERO stretching or cropping
            if ar > box_ar:
                pw, ph = w, w / ar
            else:
                ph, pw = avail_h, avail_h * ar
            px = x + (w - pw) / 2
            py = y + (avail_h - ph) / 2
            pic = slide.shapes.add_picture(str(img_path), Inches(px), Inches(py), width=Inches(pw), height=Inches(ph))
            pic.name = shape_name
            cap_y = py + ph + 0.06

        if caption:
            self.add_textbox(
                slide, x, min(cap_y, y + h - 0.32), w, 0.32, caption,
                font_pt=11.5, color_hex=self.pal["muted"], align=PP_ALIGN.CENTER, name=f"{shape_name}_cap"
            )

    def render_visual(self, slide, vis: dict, x: float, y: float, w: float, h: float, slide_num: int):
        if not vis or vis.get("type") in (None, "none"):
            return
        vtype = vis["type"]
        spec = vis.get("spec") or {}

        if vtype == "user_asset" or vis.get("asset_id"):
            aid = vis.get("asset_id", "")
            meta_a = self.user_assets_by_id.get(aid) or {}
            raw_path = vis.get("asset_path") or meta_a.get("path") or ""
            p = Path(raw_path)
            if not p.is_absolute():
                if self.brief_dir and (self.brief_dir / p).exists():
                    p = self.brief_dir / p
                else:
                    p = self.assets_dir / p
            if p.exists():
                crop_policy = vis.get("crop_policy") or meta_a.get("crop_policy") or "preserve_full"
                caption = vis.get("caption") or meta_a.get("caption") or ""
                self._place_picture_with_policy(
                    slide, p, x, y, w, h, crop_policy, shape_name=f"user_asset::{aid}", caption=caption
                )
            return

        if vtype == "image" and vis.get("asset_path"):
            p = Path(vis["asset_path"])
            if not p.is_absolute():
                p = self.assets_dir / p
            if p.exists():
                self._place_picture_with_policy(
                    slide, p, x, y, w, h, vis.get("crop_policy", "preserve_full"),
                    shape_name="visual_image", caption=vis.get("caption", "")
                )
            return

        if vtype == "dot_array":
            self._draw_dot_array(slide, spec, x, y, w, h)
        elif vtype == "stacked_bars":
            self._draw_stacked_bars(slide, spec, x, y, w, h)
        elif vtype == "donut_trio":
            self._draw_donut_trio(slide, spec, x, y, w, h, slide_num)
        elif vtype == "scatter_plot":
            self._draw_scatter_plot(slide, spec, x, y, w, h)

    def _draw_dot_array(self, slide, spec: dict, x: float, y: float, w: float, h: float):
        leg_y = y + 0.25
        self.add_oval(slide, x + w * 0.28, leg_y, 0.20, 0.20, self.pal["terracotta"], name="vis_leg_1")
        self.add_textbox(slide, x + w * 0.28 + 0.26, leg_y - 0.04, 1.1, 0.30, spec.get("legend_orange", "A"), font_pt=13, color_hex=self.pal["muted"], name="vis_leg_1_txt")
        self.add_oval(slide, x + w * 0.52, leg_y, 0.20, 0.20, self.pal["steel"], name="vis_leg_2")
        self.add_textbox(slide, x + w * 0.52 + 0.26, leg_y - 0.04, 1.1, 0.30, spec.get("legend_blue", "B"), font_pt=13, color_hex=self.pal["muted"], name="vis_leg_2_txt")

        dot_d = 0.44
        gap = 0.12
        grid_w = 5 * dot_d + 4 * gap
        gy = y + 1.18

        def draw_group(gx: float, orange_cnt: int, total: int, label: str, tag: str):
            for i in range(total):
                row, col = divmod(i, 5)
                cx = gx + col * (dot_d + gap)
                cy = gy + row * (dot_d + gap + 0.08)
                fill = self.pal["terracotta"] if i < orange_cnt else self.pal["steel"]
                self.add_oval(slide, cx, cy, dot_d, dot_d, fill, name=f"vis_dot_{tag}_{i}")
            self.add_textbox(
                slide, gx, gy + 2 * (dot_d + gap) + 0.30, grid_w, 0.40, label,
                font_pt=15, color_hex=self.pal["navy"], align=PP_ALIGN.CENTER, name=f"vis_dot_lbl_{tag}"
            )

        left_x = x + 0.15
        right_x = x + grid_w + 1.15
        draw_group(left_x, int(spec.get("left_orange", 4)), int(spec.get("left_total", 10)), spec.get("left_label", ""), "L")
        draw_group(right_x, int(spec.get("right_orange", 6)), int(spec.get("right_total", 10)), spec.get("right_label", ""), "R")

        ax = left_x + grid_w + 0.25
        ay = gy + dot_d + 0.08
        self.add_textbox(slide, ax, ay - 0.22, 0.65, 0.45, "→", font_pt=28, color_hex=self.pal["terracotta"], bold=True, align=PP_ALIGN.CENTER, name="vis_arrow")

    def _draw_stacked_bars(self, slide, spec: dict, x: float, y: float, w: float, h: float):
        bars = spec.get("bars") or []
        bar_w = w - 0.40
        bar_h = 0.36
        start_y = y + 0.65
        step_y = 1.65
        for idx, b in enumerate(bars):
            by = start_y + idx * step_y
            pct = float(b.get("left_pct", 50.0)) / 100.0
            self.add_textbox(
                slide, x + 0.10, by - 0.42, bar_w, 0.35, b.get("title", ""),
                font_pt=14, color_hex=self.pal["muted"], align=PP_ALIGN.CENTER, name=f"vis_sb_t_{idx}"
            )
            w1 = bar_w * pct
            w2 = bar_w - w1
            self.add_rect(slide, x + 0.10, by, w1, bar_h, self.pal["terracotta"], name=f"vis_sb_l_{idx}")
            self.add_rect(slide, x + 0.10 + w1, by, w2, bar_h, self.pal["steel"], name=f"vis_sb_r_{idx}")
            self.add_textbox(
                slide, x + 0.10, by + bar_h + 0.10, bar_w * 0.55, 0.32, b.get("left_label", ""),
                font_pt=13, color_hex=self.pal["terracotta"], name=f"vis_sb_ll_{idx}"
            )
            self.add_textbox(
                slide, x + 0.10 + bar_w * 0.55, by + bar_h + 0.10, bar_w * 0.45, 0.32, b.get("right_label", ""),
                font_pt=13, color_hex=self.pal["muted"], align=PP_ALIGN.RIGHT, name=f"vis_sb_rl_{idx}"
            )

    def _draw_donut_trio(self, slide, spec: dict, x: float, y: float, w: float, h: float, slide_num: int):
        pct = float(spec.get("pct", 89.4))
        labels = spec.get("labels") or ["State 1", "State 2", "State 3"]
        scale = 3
        pw, ph = int(w * 150 * scale), int(h * 150 * scale)
        img = Image.new("RGBA", (pw, ph), (0, 0, 0, 0))
        draw = ImageDraw.Draw(img)
        terra = hex_to_tuple(self.pal["terracotta"])
        steel = hex_to_tuple(self.pal["steel"])
        r_outer = int(min(pw / 7.8, ph / 3.4))
        ring_w = int(r_outer * 0.22)
        cy = int(ph * 0.46)
        centers_x = [int(pw * 0.18), int(pw * 0.50), int(pw * 0.82)]

        for cx in centers_x:
            bbox = [cx - r_outer, cy - r_outer, cx + r_outer, cy + r_outer]
            draw.arc(bbox, start=0, end=360, fill=(*steel, 255), width=ring_w)
            draw.arc(bbox, start=-90, end=-90 + 360.0 * (pct / 100.0), fill=(*terra, 255), width=ring_w)

        out_dir = self.assets_dir / "generated_charts"
        out_dir.mkdir(parents=True, exist_ok=True)
        png_path = out_dir / f"slide_{slide_num:02d}_donuts.png"
        img.resize((pw // scale, ph // scale), Image.Resampling.LANCZOS).save(png_path)
        pic = slide.shapes.add_picture(str(png_path), Inches(x), Inches(y), width=Inches(w), height=Inches(h))
        pic.name = "vis_donut_trio"

        slot_centers = [x + w * 0.18, x + w * 0.50, x + w * 0.82]
        cy_in = y + h * 0.46
        for i, cx_in in enumerate(slot_centers):
            self.add_textbox(
                slide, cx_in - 0.65, cy_in - 0.22, 1.30, 0.44, f"{pct:.1f}%",
                font_pt=17, color_hex=self.pal["navy"], bold=True,
                font_name=self.typo["kpi_font"], align=PP_ALIGN.CENTER, name=f"vis_donut_val_{i}"
            )
            if i < len(labels):
                self.add_textbox(
                    slide, cx_in - 0.85, cy_in + 0.92, 1.70, 0.36, labels[i],
                    font_pt=13, color_hex=self.pal["muted"], align=PP_ALIGN.CENTER, name=f"vis_donut_lbl_{i}"
                )
        for ax_in in (x + w * 0.34, x + w * 0.66):
            self.add_textbox(
                slide, ax_in - 0.25, cy_in - 0.22, 0.50, 0.42, "→",
                font_pt=22, color_hex=self.pal["terracotta"], bold=True, align=PP_ALIGN.CENTER, name="vis_donut_arr"
            )

    def _draw_scatter_plot(self, slide, spec: dict, x: float, y: float, w: float, h: float):
        pts = spec.get("points") or []
        if not pts:
            return
        xs = [float(p[0]) for p in pts]
        ys = [float(p[1]) for p in pts]
        x_min, x_max = 0.0, max(xs) * 1.07
        y_min = float(spec.get("y_min", min(ys) - 0.015))
        y_max = float(spec.get("y_max", max(ys) + 0.015))

        px0, py0 = x + 0.72, y + 0.45
        pw, ph = w - 0.95, h - 1.25

        if spec.get("top_label"):
            self.add_textbox(slide, px0 + 0.4, y + 0.02, pw - 0.4, 0.34, spec["top_label"], font_pt=13, color_hex=self.pal["muted"], name="vis_sc_top")

        self.add_rect(slide, px0, py0, 0.02, ph, self.pal["navy"], name="vis_sc_yaxis")
        self.add_rect(slide, px0, py0 + ph, pw, 0.02, self.pal["navy"], name="vis_sc_xaxis")

        n_ticks = 4
        for i in range(n_ticks):
            yv = y_min + (y_max - y_min) * i / (n_ticks - 1)
            gy = py0 + ph - ((yv - y_min) / max(1e-9, y_max - y_min)) * ph
            if i > 0:
                self.add_rect(slide, px0 + 0.02, gy, pw - 0.02, 0.008, self.pal["hairline"], name=f"vis_sc_grid_{i}")
            self.add_textbox(
                slide, x, gy - 0.14, 0.65, 0.28, f"{yv:.2f}",
                font_pt=11, color_hex=self.pal["muted"], font_name=self.typo["kpi_font"],
                align=PP_ALIGN.RIGHT, name=f"vis_sc_yt_{i}"
            )

        dot_d = 0.16
        for idx, (xv, yv) in enumerate(zip(xs, ys)):
            gx = px0 + ((xv - x_min) / max(1e-9, x_max - x_min)) * pw
            gy = py0 + ph - ((yv - y_min) / max(1e-9, y_max - y_min)) * ph
            self.add_oval(slide, gx - dot_d / 2, gy - dot_d / 2, dot_d, dot_d, self.pal["terracotta"], name=f"vis_sc_pt_{idx}")
            self.add_textbox(
                slide, gx - 0.36, gy - 0.34, 0.72, 0.26, f"{yv:.3f}",
                font_pt=11, color_hex=self.pal["terracotta"], font_name=self.typo["kpi_font"],
                align=PP_ALIGN.CENTER, name=f"vis_sc_val_{idx}"
            )
            self.add_textbox(
                slide, gx - 0.34, py0 + ph + 0.08, 0.68, 0.26, f"{xv:.3f}",
                font_pt=11, color_hex=self.pal["muted"], font_name=self.typo["kpi_font"],
                align=PP_ALIGN.CENTER, name=f"vis_sc_xt_{idx}"
            )

        if spec.get("x_label"):
            self.add_textbox(
                slide, px0, py0 + ph + 0.42, pw, 0.32, spec["x_label"],
                font_pt=13, color_hex=self.pal["muted"], align=PP_ALIGN.CENTER, name="vis_sc_xlabel"
            )

    # ------------------------------------------------------------------
    # Layout Compilers (L01 .. L13)
    # ------------------------------------------------------------------
    def _instantiate_slide(self, sdata: dict):
        tli = sdata.get("template_layout_index")
        if self.using_template and isinstance(tli, int) and 0 <= tli < len(self.prs.slide_layouts):
            slide = self.prs.slides.add_slide(self.prs.slide_layouts[tli])
            strip_empty_placeholders(slide)
            return slide, tli
        slide = self.prs.slides.add_slide(self.blank_layout)
        if self.using_template:
            strip_empty_placeholders(slide)
        return slide, None

    # ------------------------------------------------------------------
    # Precision Custom Coordinate Mode (text_rows + OOXML Transitions & Animations)
    # ------------------------------------------------------------------
    def _apply_fade_transition(self, slide, duration_ms: int = 300):
        """Attach native PowerPoint Fade slide transition (manual click advance)."""
        p14_ns = "http://schemas.microsoft.com/office/powerpoint/2010/main"
        trans = parse_xml(
            f'<p:transition {nsdecls("p")} xmlns:p14="{p14_ns}" spd="fast" advClick="1" p14:dur="{int(duration_ms)}">'
            f'<p:fade/>'
            f'</p:transition>'
        )
        sld_el = slide._element
        for existing in sld_el.findall(qn("p:transition")):
            sld_el.remove(existing)
        # Insert transition right after cSld / clrMapOvr and before timing
        timing = sld_el.find(qn("p:timing"))
        if timing is not None:
            sld_el.insert(list(sld_el).index(timing), trans)
        else:
            sld_el.append(trans)

    def _apply_click_fade_animations(self, slide, shape_id_groups: list[list[int]], dur_ms: int = 200):
        """Attach native PowerPoint click-triggered Fade-In animations (each group fades in on one click)."""
        if not shape_id_groups:
            return
        nid = 1

        def next_id() -> int:
            nonlocal nid
            nid += 1
            return nid

        click_pars = []
        for grp in shape_id_groups:
            grp_effects = []
            for idx_in_grp, spid in enumerate(grp):
                node_type = "clickEffect" if idx_in_grp == 0 else "withEffect"
                delay = "0"
                par_id = next_id()
                set_id = next_id()
                anim_id = next_id()
                grp_effects.append(
                    f'<p:par>'
                    f'  <p:cTn id="{par_id}" presetID="10" presetClass="entr" presetSubtype="0" fill="hold" nodeType="{node_type}">'
                    f'    <p:stCondLst><p:cond delay="{delay}"/></p:stCondLst>'
                    f'    <p:childTnLst>'
                    f'      <p:set>'
                    f'        <p:cBhvr>'
                    f'          <p:cTn id="{set_id}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
                    f'          <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'
                    f'          <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>'
                    f'        </p:cBhvr>'
                    f'        <p:to><p:strVal val="visible"/></p:to>'
                    f'      </p:set>'
                    f'      <p:animEffect transition="in" filter="fade">'
                    f'        <p:cBhvr>'
                    f'          <p:cTn id="{anim_id}" dur="{int(dur_ms)}"/>'
                    f'          <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'
                    f'        </p:cBhvr>'
                    f'      </p:animEffect>'
                    f'    </p:childTnLst>'
                    f'  </p:cTn>'
                    f'</p:par>'
                )
            outer_par_id = next_id()
            inner_par_id = next_id()
            click_pars.append(
                f'<p:par>'
                f'  <p:cTn id="{outer_par_id}" fill="hold">'
                f'    <p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>'
                f'    <p:childTnLst>'
                f'      <p:par>'
                f'        <p:cTn id="{inner_par_id}" fill="hold">'
                f'          <p:stCondLst><p:cond delay="0"/></p:stCondLst>'
                f'          <p:childTnLst>{"".join(grp_effects)}</p:childTnLst>'
                f'        </p:cTn>'
                f'      </p:par>'
                f'    </p:childTnLst>'
                f'  </p:cTn>'
                f'</p:par>'
            )

        seq_id = next_id()
        timing_xml = (
            f'<p:timing {nsdecls("p")}>'
            f'  <p:tnLst>'
            f'    <p:par>'
            f'      <p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">'
            f'        <p:childTnLst>'
            f'          <p:seq concurrent="1" nextAc="seek">'
            f'            <p:cTn id="{seq_id}" dur="indefinite" nodeType="mainSeq">'
            f'              <p:childTnLst>{"".join(click_pars)}</p:childTnLst>'
            f'            </p:cTn>'
            f'            <p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
            f'            <p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>'
            f'          </p:seq>'
            f'        </p:childTnLst>'
            f'      </p:cTn>'
            f'    </p:par>'
            f'  </p:tnLst>'
            f'</p:timing>'
        )
        sld_el = slide._element
        for existing in sld_el.findall(qn("p:timing")):
            sld_el.remove(existing)
        sld_el.append(parse_xml(timing_xml))

    def _append_bilingual_math_runs(self, p, text: str, pt: float, color_hex: str, bold: bool):
        """Split Chinese (Songti SC), English/Digits (Times New Roman), and standalone vars x/y/p (Italic TNR)."""
        zh_font = self.typo.get("body_font", "Songti SC")
        en_font = self.typo.get("kpi_font", "Times New Roman")
        # Tokenize into CJK chunks vs Latin/digit/math chunks
        token_re = re.compile(r"([\u4e00-\u9fff\u3000-\u303f\uff00-\uffef《》·—]+|(?<![A-Za-z])[xyp](?![A-Za-z])|[^\u4e00-\u9fff\u3000-\u303f\uff00-\uffef《》·—]+)")
        for seg in token_re.findall(str(text)):
            if not seg:
                continue
            # Further split any standalone x/y/p variable inside ASCII segments
            sub_parts = re.split(r"((?<![A-Za-z])[xyp](?![A-Za-z]))", seg)
            for sp in sub_parts:
                if not sp:
                    continue
                r = p.add_run()
                r.text = sp
                r.font.size = Pt(pt)
                r.font.bold = bold
                r.font.color.rgb = rgb(color_hex)
                if re.match(r"^[xyp]$", sp):
                    r.font.name = en_font
                    r.font.italic = True
                elif re.search(r"[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef《》·—]", sp):
                    r.font.name = zh_font
                else:
                    r.font.name = en_font

    def _build_precision_slide(self, slide, sdata: dict):
        """Compile a slide specified via exact cm `text_rows`, `bg_asset`, fixed rules, and XML animations."""
        bg_asset = sdata.get("bg_asset")
        if bg_asset:
            bp = self.assets_dir / bg_asset
            if bp.exists():
                pic = slide.shapes.add_picture(str(bp), Inches(0), Inches(0), width=self.prs.slide_width, height=self.prs.slide_height)
                pic.name = "__background__"

        # Fixed horizontal hairlines (Slides 02-10: header 0.75pt at y=3.20cm, footer 0.5pt at y=17.30cm)
        if sdata.get("has_rules", False):
            line_hex = self.pal.get("hairline", "#A6B4B5")
            self.add_rect(slide, 1.52 / 2.54, 3.20 / 2.54, (32.30 - 1.52) / 2.54, 0.75 / 72.0, line_hex, name="header_rule")
            self.add_rect(slide, 1.52 / 2.54, 17.30 / 2.54, (32.30 - 1.52) / 2.54, 0.50 / 72.0, line_hex, name="footer_rule")

        # Main visual at exact rect_cm
        pv = sdata.get("primary_visual") or {}
        if pv.get("rect_cm"):
            rx, ry, rw, rh = [float(v) / 2.54 for v in pv["rect_cm"]]
            self.render_visual(slide, pv, rx, ry, rw, rh, sdata["slide_number"])

        style_tbl = self.bp.get("style_table") or {}
        id_to_spid: dict[str, int] = {}

        for row in sdata.get("text_rows") or []:
            st = style_tbl.get(row["style"], {"pt": 19, "bold": False, "color": self.pal["ink"]})
            x_cm, y_cm, w_cm, h_cm = [float(v) for v in row["rect_cm"]]
            tb = slide.shapes.add_textbox(Cm(x_cm), Cm(y_cm), Cm(w_cm), Cm(h_cm))
            tb.name = row.get("id", "row")
            tf = tb.text_frame
            tf.word_wrap = False
            tf.auto_size = MSO_AUTO_SIZE.NONE
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
            p = tf.paragraphs[0]
            p.space_before = Pt(0)
            p.space_after = Pt(0)
            p.line_spacing = 1.0
            p.alignment = PP_ALIGN.RIGHT if row.get("align") == "right" else PP_ALIGN.LEFT
            self._append_bilingual_math_runs(p, row["text"], float(st["pt"]), st["color"], bool(st["bold"]))
            id_to_spid[tb.name] = tb.shape_id

        # Slide transition (0.3s fade)
        trans_cfg = self.meta.get("transition") or {}
        if trans_cfg.get("type") == "fade":
            self._apply_fade_transition(slide, int(trans_cfg.get("duration_ms", 300)))

        # Click-triggered fade animations (0.2s)
        anim_groups = sdata.get("animation_groups") or []
        if anim_groups:
            spid_groups = [[id_to_spid[rid] for rid in grp if rid in id_to_spid] for grp in anim_groups]
            spid_groups = [g for g in spid_groups if g]
            self._apply_click_fade_animations(slide, spid_groups, dur_ms=200)

        self.add_notes(slide, sdata)

    def build_slide(self, sdata: dict):
        slide, layout_idx = self._instantiate_slide(sdata)
        if sdata.get("text_rows"):
            self._build_precision_slide(slide, sdata)
            return
        self.add_bg(slide, sdata["background_tier"])
        lid = sdata["layout_id"]
        content = sdata.get("content") or {}

        if lid == "L01":
            self._layout_cover(slide, sdata, content)
            self.add_notes(slide, sdata)
            return

        if lid == "L13":
            self._layout_closing(slide, sdata, content)
            self.add_takeaway_and_footer(slide, sdata, show_page_num=True)
            self.add_notes(slide, sdata)
            return

        top_y = self.add_header(slide, sdata, layout_idx)
        ml = self.c["margin_left_in"]
        cw = self.c["width_in"] - ml - self.c["margin_right_in"]
        ch = max(2.8, self.c["content_bottom_in"] - top_y)

        if lid == "L02":
            self._layout_split_visual_blocks(slide, sdata, content, ml, top_y, cw, ch, divider=True)
        elif lid == "L03":
            self._layout_visual_steps(slide, sdata, content, ml, top_y, cw, ch)
        elif lid == "L04":
            self._layout_visual_copy(slide, sdata, content, ml, top_y, cw, ch)
        elif lid == "L05":
            self._layout_visual_kpi(slide, sdata, content, ml, top_y, cw, ch)
        elif lid == "L06":
            self._layout_text_left_visual_right(slide, sdata, content, ml, top_y, cw, ch)
        elif lid == "L07":
            self._layout_academic_table(slide, sdata, content, ml, top_y, cw, ch)
        elif lid == "L08":
            self._layout_three_columns(slide, sdata, content, ml, top_y, cw, ch)
        elif lid == "L09":
            self._layout_numbered_and_quote(slide, sdata, content, ml, top_y, cw, ch)
        elif lid == "L10":
            self._layout_roadmap_four(slide, sdata, content, ml, top_y, cw, ch)
        elif lid == "L11":
            self._layout_matrix_2x2(slide, sdata, content, ml, top_y, cw, ch)
        elif lid == "L12":
            self._layout_gantt_milestones(slide, sdata, content, ml, top_y, cw, ch)

        self.add_takeaway_and_footer(slide, sdata, show_page_num=True)
        self.add_notes(slide, sdata)

    def _layout_cover(self, slide, sdata: dict, content: dict):
        ml = self.c["margin_left_in"]
        is_dark_cover = sdata.get("background_tier") == "cover_photo_scrim"
        title_col = self.pal["white"] if is_dark_cover else self.pal["navy"]
        sub_col = self.pal["white"] if is_dark_cover else self.pal["ink"]
        meta_col = "#DCE6EC" if is_dark_cover else self.pal["muted"]

        if sdata.get("kicker"):
            self.add_textbox(
                slide, ml, max(0.92, self.c["margin_top_in"] + 0.25), 8.5, 0.40, sdata["kicker"],
                font_pt=16, color_hex=meta_col, name="cover_kicker"
            )
            ty = max(1.65, self.c["margin_top_in"] + 0.95)
        else:
            ty = max(1.72, self.c["margin_top_in"] + 1.0)

        self.add_textbox(
            slide, ml, ty, min(8.6, self.c["width_in"] - ml * 2), 2.0, sdata.get("title", ""),
            font_pt=self.fs["cover_title"], color_hex=title_col,
            bold=True, font_name=self.typo["title_font"], line_spacing=1.18, name="cover_title"
        )
        bar_y = ty + 2.08
        self.add_rect(slide, ml, bar_y, 0.92, 0.055, self.pal["terracotta"], name="cover_accent_bar")

        cy = bar_y + 0.30
        if content.get("subtitle"):
            self.add_textbox(
                slide, ml, cy, 8.2, 0.48, content["subtitle"],
                font_pt=self.fs["cover_subtitle"], color_hex=sub_col, name="cover_subtitle"
            )
            cy += 0.50
        if content.get("context_label"):
            self.add_textbox(
                slide, ml, cy, 8.2, 0.44, content["context_label"],
                font_pt=17, color_hex=meta_col, name="cover_context"
            )
            cy += 0.56

        meta_lines = content.get("meta_lines") or []
        if meta_lines:
            self.add_textbox(
                slide, ml, cy, 8.2, 1.1, "\n".join(meta_lines),
                font_pt=self.fs["cover_meta"], color_hex=meta_col, line_spacing=1.35, name="cover_meta"
            )

    def _layout_split_visual_blocks(self, slide, sdata, content, x, y, w, h, divider=True):
        left_w = w * 0.50
        self.render_visual(slide, sdata.get("primary_visual"), x, y, left_w - 0.25, h, sdata["slide_number"])
        if divider:
            self.add_rect(slide, x + left_w, y + 0.15, 0.012, h - 0.30, self.pal["hairline"], name="mid_divider")
        rx = x + left_w + 0.42
        rw = w - left_w - 0.42
        cy = y + 0.12
        if content.get("formula"):
            self.add_textbox(slide, rx, cy, rw, 0.72, content["formula"], font_pt=36, color_hex=self.pal["navy"], bold=True, font_name=self.typo["kpi_font"], name="formula")
            cy += 0.74
        if content.get("formula_note"):
            self.add_textbox(slide, rx, cy, rw, 0.38, content["formula_note"], font_pt=13.5, color_hex=self.pal["muted"], name="formula_note")
            cy += 0.48
        for idx, blk in enumerate(content.get("blocks") or []):
            self.add_textbox(slide, rx, cy, rw, 0.38, blk.get("heading", ""), font_pt=self.fs["section_heading"], color_hex=self.pal["navy"], bold=True, name=f"blk_h_{idx}")
            cy += 0.36
            self.add_textbox(slide, rx, cy, rw, 0.48, blk.get("body", ""), font_pt=self.fs["body"], color_hex=self.pal["ink"], name=f"blk_b_{idx}")
            cy += 0.56

    def _layout_visual_steps(self, slide, sdata, content, x, y, w, h):
        left_w = w * 0.58
        self.render_visual(slide, sdata.get("primary_visual"), x, y, left_w - 0.20, h, sdata["slide_number"])
        rx = x + left_w + 0.35
        rw = w - left_w - 0.35
        cy = y + 0.35
        for idx, st in enumerate(content.get("steps") or []):
            num = st.get("num", f"{idx + 1:02d}")
            self.add_oval(slide, rx, cy, 0.40, 0.40, self.pal["navy"], text=num, font_pt=11, name=f"step_badge_{idx}")
            self.add_textbox(slide, rx + 0.55, cy + 0.03, rw - 0.55, 0.46, st.get("text", ""), font_pt=self.fs["body"], color_hex=self.pal["ink"], name=f"step_txt_{idx}")
            cy += 0.78

    def _layout_visual_copy(self, slide, sdata, content, x, y, w, h):
        left_w = w * 0.58
        self.render_visual(slide, sdata.get("primary_visual"), x, y, left_w - 0.20, h, sdata["slide_number"])
        rx = x + left_w + 0.35
        rw = w - left_w - 0.35
        cy = y + 0.35
        if content.get("heading"):
            self.add_textbox(slide, rx, cy, rw, 0.48, content["heading"], font_pt=self.fs["section_heading"], color_hex=self.pal["navy"], bold=True, name="copy_heading")
            cy += 0.68
        for idx, b in enumerate(content.get("bullets") or []):
            self.add_textbox(slide, rx, cy, rw, 0.48, b, font_pt=self.fs["body"], color_hex=self.pal["ink"], name=f"copy_line_{idx}")
            cy += 0.64

    def _layout_visual_kpi(self, slide, sdata, content, x, y, w, h):
        left_w = w * 0.58
        self.render_visual(slide, sdata.get("primary_visual"), x, y, left_w - 0.25, h, sdata["slide_number"])
        rx = x + left_w + 0.35
        rw = w - left_w - 0.35
        cy = y + 0.20
        self.add_textbox(
            slide, rx, cy, rw, 1.05, str(content.get("kpi_value", "")),
            font_pt=self.fs["kpi_hero"], color_hex=self.pal["terracotta"],
            bold=True, font_name=self.typo["kpi_font"], name="kpi_hero"
        )
        cy += 1.04
        if content.get("kpi_label"):
            self.add_textbox(slide, rx, cy, rw, 0.44, content["kpi_label"], font_pt=17, color_hex=self.pal["ink"], name="kpi_label")
            cy += 0.52
        for idx, line in enumerate(content.get("lines") or []):
            self.add_textbox(slide, rx, cy, rw, 0.44, line, font_pt=self.fs["body"], color_hex=self.pal["ink"], name=f"kpi_line_{idx}")
            cy += 0.50

    def _layout_text_left_visual_right(self, slide, sdata, content, x, y, w, h):
        left_w = w * 0.38
        cy = y + 0.42
        if content.get("heading"):
            self.add_textbox(slide, x, cy, left_w, 0.48, content["heading"], font_pt=self.fs["section_heading"], color_hex=self.pal["navy"], bold=True, name="left_heading")
            cy += 0.68
        for idx, line in enumerate(content.get("lines") or []):
            self.add_textbox(slide, x, cy, left_w, 0.48, line, font_pt=self.fs["body"], color_hex=self.pal["ink"], name=f"left_line_{idx}")
            cy += 0.64
        self.render_visual(slide, sdata.get("primary_visual"), x + left_w + 0.25, y + 0.10, w - left_w - 0.25, h - 0.20, sdata["slide_number"])

    def _layout_academic_table(self, slide, sdata, content, x, y, w, h):
        headers = content.get("headers") or []
        rows = content.get("rows") or []
        if not headers:
            return
        has_side = bool(content.get("side_items"))
        tw = w * 0.68 if has_side else w
        n_rows = 1 + len(rows)
        n_cols = len(headers)
        th = min(h - 0.25, 0.55 + len(rows) * 0.78)
        tbl_shape = slide.shapes.add_table(n_rows, n_cols, Inches(x), Inches(y + 0.16), Inches(tw), Inches(th))
        tbl_shape.name = "academic_table"
        tbl = tbl_shape.table
        hl_last = bool(content.get("highlight_last_col", True))

        for c_idx, htext in enumerate(headers):
            cell = tbl.cell(0, c_idx)
            cell.fill.background()
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            set_cell_borders(cell, top=(1.75, self.pal["navy"]), bottom=(1.25, self.pal["navy"]))
            p = cell.text_frame.paragraphs[0]
            self._append_rich_runs(
                p, str(htext), self.typo["title_font"], self.fs["table_header"],
                self.pal["terracotta"] if (hl_last and c_idx == n_cols - 1) else self.pal["navy"], True,
            )

        for r_idx, row in enumerate(rows):
            is_last = r_idx == len(rows) - 1
            for c_idx, val in enumerate(row[:n_cols]):
                cell = tbl.cell(r_idx + 1, c_idx)
                cell.fill.background()
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                set_cell_borders(
                    cell,
                    bottom=(1.25, self.pal["navy"]) if is_last else (0.5, self.pal["hairline"]),
                )
                p = cell.text_frame.paragraphs[0]
                self._append_rich_runs(
                    p, str(val), self.typo["body_font"], self.fs["table_cell"],
                    self.pal["terracotta"] if (hl_last and c_idx == n_cols - 1) else self.pal["ink"],
                    (c_idx == 0) or (hl_last and c_idx == n_cols - 1),
                )

        if has_side:
            sx = x + tw + 0.45
            sw = w - tw - 0.45
            cy = y + 0.20
            if content.get("side_heading"):
                self.add_textbox(slide, sx, cy, sw, 0.44, content["side_heading"], font_pt=self.fs["section_heading"], color_hex=self.pal["navy"], bold=True, name="side_h")
                cy += 0.56
            for idx, it in enumerate(content.get("side_items") or []):
                self.add_textbox(slide, sx, cy, sw, 0.48, f"◆  {it}", font_pt=self.fs["body_compact"], color_hex=self.pal["ink"], name=f"side_i_{idx}")
                cy += 0.58

    def _layout_three_columns(self, slide, sdata, content, x, y, w, h):
        cols = content.get("columns") or []
        if not cols:
            return
        gap = 0.55
        cw = (w - gap * (len(cols) - 1)) / len(cols)
        cy_top = y + 0.52
        for idx, col in enumerate(cols):
            cx = x + idx * (cw + gap)
            accent_hex = self.pal["terracotta"] if col.get("accent") == "terracotta" else self.pal["navy"]
            self.add_rect(slide, cx, cy_top, cw, 0.032, accent_hex, name=f"col_rule_{idx}")
            self.add_textbox(
                slide, cx, cy_top + 0.20, cw, 0.50, col.get("heading", ""),
                font_pt=self.fs["section_heading"],
                color_hex=accent_hex if col.get("accent") == "terracotta" else self.pal["navy"],
                bold=True, name=f"col_h_{idx}"
            )
            iy = cy_top + 0.86
            for j, item in enumerate(col.get("items") or []):
                self.add_textbox(slide, cx, iy, cw, 0.50, item, font_pt=self.fs["body"], color_hex=self.pal["ink"], name=f"col_{idx}_i_{j}")
                iy += 0.58

    def _layout_numbered_and_quote(self, slide, sdata, content, x, y, w, h):
        left_w = w * 0.60
        cy = y + 0.35
        for idx, item in enumerate(content.get("items") or []):
            num = item.get("num", f"{idx + 1:02d}")
            self.add_oval(slide, x, cy, 0.52, 0.52, self.pal["badge_bg"], text=num, text_hex=self.pal["navy"], font_pt=13, name=f"num_b_{idx}")
            self.add_textbox(slide, x + 0.72, cy - 0.02, left_w - 0.90, 0.40, item.get("heading", ""), font_pt=self.fs["section_heading"], color_hex=self.pal["navy"], bold=True, name=f"num_h_{idx}")
            self.add_textbox(slide, x + 0.72, cy + 0.40, left_w - 0.90, 0.46, item.get("body", ""), font_pt=self.fs["body_compact"], color_hex=self.pal["ink"], name=f"num_t_{idx}")
            cy += 1.18

        self.add_rect(slide, x + left_w + 0.15, y + 0.35, 0.012, h - 0.75, self.pal["hairline"], name="quote_divider")
        rx = x + left_w + 0.55
        rw = w - left_w - 0.55
        self.add_textbox(slide, rx, y + 1.0, rw, 1.35, content.get("quote_accent", ""), font_pt=26, color_hex=self.pal["terracotta"], bold=True, font_name=self.typo["title_font"], name="quote_accent")
        if content.get("quote_note"):
            self.add_textbox(slide, rx, y + 2.45, rw, 0.60, content["quote_note"], font_pt=15, color_hex=self.pal["muted"], name="quote_note")

    def _layout_roadmap_four(self, slide, sdata, content, x, y, w, h):
        steps = content.get("steps") or []
        if not steps:
            return
        rail_y = y + 1.15
        self.add_rect(slide, x + 0.25, rail_y, w - 0.50, 0.024, self.pal["steel"], name="roadmap_rail")
        col_w = w / len(steps)
        for idx, st in enumerate(steps):
            cx = x + idx * col_w
            self.add_oval(slide, cx + 0.15, rail_y - 0.22, 0.46, 0.46, self.pal["navy"], text=st.get("num", f"{idx + 1:02d}"), font_pt=12, name=f"rm_node_{idx}")
            self.add_textbox(slide, cx + 0.10, rail_y + 0.46, col_w - 0.25, 0.46, st.get("heading", ""), font_pt=self.fs["section_heading"], color_hex=self.pal["navy"], bold=True, name=f"rm_h_{idx}")
            self.add_textbox(slide, cx + 0.10, rail_y + 1.00, col_w - 0.25, 1.35, "\n".join(st.get("lines") or []), font_pt=self.fs["body_compact"], color_hex=self.pal["ink"], line_spacing=1.35, name=f"rm_b_{idx}")

    def _layout_matrix_2x2(self, slide, sdata, content, x, y, w, h):
        mw = w * 0.62
        mh = h - 0.45
        my = y + 0.20
        self.add_rect(slide, x + mw / 2, my, 0.012, mh, self.pal["hairline"], name="mx_v")
        self.add_rect(slide, x, my + mh / 2, mw, 0.012, self.pal["hairline"], name="mx_h")
        quads = content.get("quadrants") or []
        for idx, q in enumerate(quads[:4]):
            row, col = divmod(idx, 2)
            qx = x + col * (mw / 2 + 0.22)
            qy = my + row * (mh / 2 + 0.20)
            qw = mw / 2 - 0.30
            self.add_textbox(slide, qx, qy + 0.08, qw, 0.44, q.get("heading", ""), font_pt=18, color_hex=self.pal["navy"], bold=True, name=f"mx_h_{idx}")
            self.add_textbox(slide, qx, qy + 0.56, qw, 0.60, q.get("body", ""), font_pt=self.fs["body_compact"], color_hex=self.pal["ink"], name=f"mx_b_{idx}")

        rx = x + mw + 0.55
        rw = w - mw - 0.55
        self.add_textbox(slide, rx, my + 0.60, rw, 0.90, content.get("hero_symbol", ""), font_pt=40, color_hex=self.pal["terracotta"], bold=True, font_name=self.typo["kpi_font"], name="mx_sym")
        if content.get("hero_caption"):
            self.add_textbox(slide, rx, my + 1.55, rw, 1.20, content["hero_caption"], font_pt=20, color_hex=self.pal["terracotta"], bold=True, name="mx_cap")

    def _layout_gantt_milestones(self, slide, sdata, content, x, y, w, h):
        months = content.get("months") or []
        n_m = max(1, len(months))
        mw = w / n_m
        for idx, m in enumerate(months):
            self.add_textbox(slide, x + idx * mw, y + 0.05, mw, 0.34, m, font_pt=13, color_hex=self.pal["muted"], align=PP_ALIGN.CENTER, name=f"gn_m_{idx}")
        self.add_rect(slide, x, y + 0.45, w, 0.012, self.pal["hairline"], name="gn_axis")

        for idx, bar in enumerate(content.get("bars") or []):
            bx = x + (bar["start"] - 1) * mw + 0.06
            bw = bar["span"] * mw - 0.12
            col_hex = self.pal.get(bar.get("color", "navy"), self.pal["navy"])
            shp = self.add_rect(slide, bx, y + 0.66, bw, 0.54, col_hex, name=f"gn_bar_{idx}")
            tf = shp.text_frame
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            r = p.add_run()
            r.text = bar.get("label", "")
            r.font.name = self.typo["title_font"]
            r.font.size = Pt(14)
            r.font.bold = True
            r.font.color.rgb = rgb(self.pal["white"])

        milestones = content.get("milestones") or []
        if milestones:
            gap = 0.45
            col_w = (w - gap * (len(milestones) - 1)) / len(milestones)
            my = y + 1.55
            for idx, ms in enumerate(milestones):
                cx = x + idx * (col_w + gap)
                self.add_rect(slide, cx, my, col_w, 0.012, self.pal["hairline"], name=f"ms_r_{idx}")
                self.add_textbox(slide, cx, my + 0.14, col_w, 0.42, ms.get("heading", ""), font_pt=17, color_hex=self.pal["navy"], bold=True, name=f"ms_h_{idx}")
                self.add_textbox(slide, cx, my + 0.60, col_w, 0.88, "\n".join(ms.get("lines") or []), font_pt=14.5, color_hex=self.pal["ink"], line_spacing=1.30, name=f"ms_b_{idx}")
                if ms.get("gate"):
                    self.add_textbox(slide, cx, my + 1.54, col_w, 0.42, f"◆ {ms['gate']}", font_pt=13.5, color_hex=self.pal["terracotta"], bold=True, name=f"ms_g_{idx}")

    def _layout_closing(self, slide, sdata, content):
        ml = self.c["margin_left_in"]
        cw = self.c["width_in"] - ml - self.c["margin_right_in"]
        refs = content.get("references") or []
        title_y = 1.55 if refs else 2.45
        self.add_textbox(
            slide, ml + 0.35, title_y, 7.5, 1.15, sdata.get("title", "Thank You"),
            font_pt=52, color_hex=self.pal["navy"], bold=True,
            font_name=self.typo["title_font"], name="closing_title"
        )
        self.add_rect(slide, ml + 0.35, title_y + 1.18, 1.05, 0.055, self.pal["terracotta"], name="closing_accent")

        meta_lines = content.get("meta_lines") or []
        if meta_lines:
            self.add_textbox(
                slide, ml + 0.35, title_y + 1.50, 8.5, 1.1, "\n".join(meta_lines),
                font_pt=16, color_hex=self.pal["ink"], line_spacing=1.45, name="closing_meta"
            )

        if refs:
            ry = min(4.75, self.c["footer_rule_y_in"] - 1.85)
            self.add_rect(slide, ml, ry, cw, 0.012, self.pal["hairline"], name="closing_ref_rule")
            self.add_textbox(
                slide, ml, ry + 0.16, cw, 1.55, "\n".join(refs[:5]),
                font_pt=11, color_hex=self.pal["muted"],
                font_name=self.typo["footer_font"], line_spacing=1.35, name="closing_refs"
            )

    def build(self, out_path: Path):
        for sdata in self.bp["slides"]:
            self.build_slide(sdata)
        # Ensure East Asian (<a:ea>) font is explicitly written for BOTH preset and custom modes
        # so PowerPoint/Keynote renders exact Chinese fonts (T04) instead of falling back to system defaults.
        if self.lang != "en":
            for slide in self.prs.slides:
                for shape in slide.shapes:
                    heading = shape.name.endswith(("title", "heading", "side_h", "takeaway", "quote_accent")) or "_h_" in shape.name
                    for run in shape._element.xpath(".//a:r"):
                        txt = run.findtext(qn("a:t")) or ""
                        if not re.search(r"[\u4e00-\u9fff]", txt):
                            continue
                        props = run.get_or_add_rPr()
                        latin = props.find(qn("a:latin"))
                        ea = props.find(qn("a:ea"))
                        if self.mode == "preset":
                            is_header = heading or (
                                shape.has_table and latin is not None and latin.get("typeface") == self.typo["title_font"]
                            )
                            font = self.typo["title_font" if is_header else "body_font"]
                        else:
                            # Custom mode: preserve explicit run font if already set; else use effective_tokens typography
                            cur = (ea.get("typeface") if ea is not None else None) or (latin.get("typeface") if latin is not None else None)
                            font = cur or self.typo["title_font" if heading else "body_font"]
                        if latin is not None and latin.get("typeface") != self.typo["kpi_font"]:
                            latin.set("typeface", font)
                        if ea is None:
                            ea = OxmlElement("a:ea")
                            props.append(ea)
                        ea.set("typeface", font)
        # Scrub personal metadata from docProps/core.xml
        self.prs.core_properties.author = "PPT Masterpiece"
        self.prs.core_properties.last_modified_by = ""
        self.prs.core_properties.title = str(self.meta.get("title", "")).replace("\n", " ")
        out_path.parent.mkdir(parents=True, exist_ok=True)
        self.prs.save(str(out_path))
        tpl_note = " (template-inherited)" if self.using_template else ""
        print(f"[OK] Built editable PPTX [{self.mode}{tpl_note}] ({self.total_slides} slides) -> {out_path}")


def main() -> int:
    parser = argparse.ArgumentParser(description="Compile blueprint YAML into native editable PPTX (preset or custom).")
    parser.add_argument("--blueprint", type=Path, required=True)
    parser.add_argument("--tokens", type=Path, required=True)
    parser.add_argument("--assets", type=Path, required=True)
    parser.add_argument("--out", type=Path, required=True)
    parser.add_argument("--brief", type=Path, default=None, help="Optional brief.yaml (for custom mode user_assets & template)")
    parser.add_argument("--template-profile", type=Path, default=None, help="Optional template_profile.yaml (for protected zone avoidance)")
    args = parser.parse_args()

    bp_raw = yaml.safe_load(args.blueprint.open("r", encoding="utf-8"))
    bp = bp_raw.get("blueprint", bp_raw)
    tokens = yaml.safe_load(args.tokens.open("r", encoding="utf-8"))
    brief = None
    if args.brief and args.brief.exists():
        b_raw = yaml.safe_load(args.brief.open("r", encoding="utf-8"))
        brief = b_raw.get("brief", b_raw)
    tpl_profile = yaml.safe_load(args.template_profile.open("r", encoding="utf-8")) if (args.template_profile and args.template_profile.exists()) else None

    brief_dir = args.brief.parent if args.brief else None
    builder = DeckBuilder(bp, tokens, args.assets, brief=brief, template_profile=tpl_profile, brief_dir=brief_dir)
    builder.build(args.out)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
