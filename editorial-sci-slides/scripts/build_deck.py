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
import math
import os
import re
import sys
import tempfile
from pathlib import Path
from PIL import Image, ImageDraw, ImageOps
import yaml
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Cm, Inches, Pt

sys.path.insert(0, str(Path(__file__).resolve().parent))
from asset_lineage import compare_image_to_file, find_matching_registered_asset, resolve_asset_path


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
        self.c = dict(tokens["canvas"])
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
                w_in_c = float(canvas_cm[0]) / 2.54
                h_in_c = float(canvas_cm[1]) / 2.54
                self.prs.slide_width = Cm(float(canvas_cm[0]))
                self.prs.slide_height = Cm(float(canvas_cm[1]))
                self.c["width_in"] = w_in_c
                self.c["height_in"] = h_in_c
                if w_in_c < 11.5:
                    self.c["margin_left_in"] = min(float(self.c["margin_left_in"]), 0.62)
                    self.c["margin_right_in"] = min(float(self.c["margin_right_in"]), 0.62)
                if abs(h_in_c - 7.5) > 0.1:
                    scale_y = h_in_c / 7.5
                    self.c["content_bottom_in"] = round(float(self.c["content_bottom_in"]) * scale_y, 3)
                    self.c["takeaway_y_in"] = round(float(self.c["takeaway_y_in"]) * scale_y, 3)
                    self.c["footer_rule_y_in"] = round(float(self.c["footer_rule_y_in"]) * scale_y, 3)
                    self.c["footer_y_in"] = round(float(self.c["footer_y_in"]) * scale_y, 3)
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
    def add_bg(self, slide, tier: str, bg_hex: str | None = None):
        if bg_hex:
            shp = self.add_rect(slide, 0.0, 0.0, self.c["width_in"], self.c["height_in"], bg_hex, name="__background__")
            return shp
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

    def _semantic_wrap_zh_title(self, title: str, font_pt: float, box_w_cm: float) -> str:
        """Break overly long single-line Chinese titles at semantic boundaries, keeping number+unit intact."""
        if not title or "\n" in title or not re.search(r"[\u4e00-\u9fff]", title):
            return title
        # Estimate characters per line
        char_w_cm = font_pt * 0.036
        max_chars = max(10, int(box_w_cm / max(0.1, char_w_cm)))
        # Compute visual char units (CJK=1.0, ASCII=0.55)
        units = [1.0 if re.match(r"[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef]", ch) else 0.55 for ch in title]
        total_u = sum(units)
        if total_u <= max_chars * 0.96:
            return title
        # Avoid breaking inside number+unit tokens like "18.6 万单", "25 °C", "7 mm", "1923 年"
        protected_spans = [m.span() for m in re.finditer(r"\d+(?:\.\d+)?\s*(?:%|pp|mm|cm|m|km|°C|mAh/g|Wh/kg|万单|万|年|月|日|周|个百分点|种)", title)]
        def in_protected(idx: int) -> bool:
            return any(s < idx < e for s, e in protected_spans)

        # Pick best split near 45%-65% of total length preferring semantic punctuation or spaces
        target_u = total_u * 0.54
        best_idx = None
        best_score = 1e9
        cum = 0.0
        for i, (ch, u) in enumerate(zip(title, units)):
            cum += u
            if i < 4 or i > len(title) - 4 or in_protected(i + 1):
                continue
            rem = total_u - cum
            if rem < 2.5 or cum > max_chars:
                continue
            dist = abs(cum - target_u)
            bonus = 0.0
            if ch in "：:——｜|，,、；;":
                bonus = -6.0
            elif ch == " ":
                bonus = -3.0
            elif ch in "的与及和在为向从":
                bonus = -1.5
            score = dist + bonus
            if score < best_score:
                best_score = score
                best_idx = i + 1
        if best_idx is not None:
            left = title[:best_idx].rstrip()
            right = title[best_idx:].lstrip()
            if left and right and len(right) >= 2:
                return f"{left}\n{right}"
        return title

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
            title_pt = float(self.fs["slide_title"])
            min_pt = 18.0
            hdr_w_cm = hdr_w * 2.54
            wrapped_title = self._semantic_wrap_zh_title(title, title_pt, hdr_w_cm)
            est_h_in = self._estimate_text_height_cm(wrapped_title, title_pt, hdr_w_cm) / 2.54
            if est_h_in > 0.72:
                orig_pt = title_pt
                while est_h_in > 1.12 and title_pt - 2.0 >= min_pt:
                    title_pt -= 2.0
                    wrapped_title = self._semantic_wrap_zh_title(title, title_pt, hdr_w_cm)
                    est_h_in = self._estimate_text_height_cm(wrapped_title, title_pt, hdr_w_cm) / 2.54
                if title_pt < orig_pt or est_h_in > 0.72:
                    print(
                        f"[LAYOUT ADAPT] Slide {sdata['slide_number']}: long title ({len(title)} chars) -> "
                        f"adjusted header to {title_pt:.0f}pt, height {max(0.68, min(1.55, est_h_in + 0.14)):.2f}in."
                    )
                if est_h_in > 1.55:
                    print(
                        f"[LAYOUT CONFLICT] Slide {sdata['slide_number']}: title height ({est_h_in:.2f}in at {title_pt:.0f}pt) "
                        "exceeds safe header band (1.55in); keeping mandatory text intact — manual split/shortening requested."
                    )
            box_h = max(0.68, min(1.55, est_h_in + 0.12))
            self.add_textbox(
                slide, ml, title_y, hdr_w, box_h, wrapped_title,
                font_pt=title_pt, color_hex=self.pal["navy"],
                bold=True, font_name=self.typo["title_font"], line_spacing=1.16, name="title"
            )
            rule_y = max(self.c["header_rule_y_in"], title_y + box_h + 0.08)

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
        on_dark = sdata.get("background_tier") == "dark_neutral" or bool(sdata.get("title_on_dark"))
        f_rule_col = "#36424B" if on_dark else self.pal["hairline"]
        f_txt_col = "#9AA8B2" if on_dark else self.pal["muted"]
        if (footer_left or want_pnum) and self.chrome.get("show_footer_rule", True) and not sdata.get("hide_footer_rule"):
            self.add_rect(slide, ml, self.c["footer_rule_y_in"], cw, 0.010, f_rule_col, name="footer_rule")
        if footer_left:
            self.add_textbox(
                slide, ml, self.c["footer_y_in"], cw - 1.4, 0.36, footer_left,
                font_pt=self.fs["footer"], color_hex=f_txt_col,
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
                font_pt=self.fs["page_num"], color_hex=f_txt_col,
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
            # Non-destructive PowerPoint native <a:srcRect> center-crop keeping original file bytes 100% intact
            pic = slide.shapes.add_picture(str(img_path), Inches(x), Inches(y), width=Inches(w), height=Inches(avail_h))
            pic.name = shape_name
            l_val = t_val = r_val = b_val = 0
            if abs(ar - box_ar) > 1e-4:
                if ar > box_ar:
                    trim_each = max(0.0, (1.0 - (box_ar / ar)) / 2.0)
                    l_val = r_val = int(round(trim_each * 100000))
                else:
                    trim_each = max(0.0, (1.0 - (ar / box_ar)) / 2.0)
                    t_val = b_val = int(round(trim_each * 100000))
            if any((l_val, t_val, r_val, b_val)):
                blipFill = pic._element.find(qn("p:blipFill"))
                for old_sr in blipFill.findall(qn("a:srcRect")):
                    blipFill.remove(old_sr)
                sr_el = parse_xml(
                    f'<a:srcRect xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                    f'l="{l_val}" t="{t_val}" r="{r_val}" b="{b_val}"/>'
                )
                blip_el = blipFill.find(qn("a:blip"))
                if blip_el is not None:
                    blipFill.insert(list(blipFill).index(blip_el) + 1, sr_el)
                else:
                    blipFill.insert(0, sr_el)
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

    def render_visual(self, slide, vis: dict, x: float, y: float, w: float, h: float, slide_num: int, sdata: dict | None = None):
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
                slide_task = (sdata or {}).get("slide_task") or ""
                reading_order = [str(r) for r in ((sdata or {}).get("reading_order") or [])]
                focus_regions = meta_a.get("focus_regions") or []
                forbid_details = bool((self.brief.get("template_spec") or {}).get("forbid_detail_views", False))
                # P1 Task-Driven Composition: same asset under `inspect_object` vs `contextualize_scene`
                # genuinely generates a whole-to-detail view with native <a:srcRect> magnification + callout!
                if (
                    slide_task == "inspect_object"
                    and focus_regions
                    and meta_a.get("allow_detail_crop", True) is not False
                    and not forbid_details
                ):
                    fr0 = focus_regions[0]
                    f_label = re.sub(r"[^A-Za-z0-9_]+", "_", str(fr0.get("label", "focus"))).strip("_") or "focus"
                    f_rect = [float(v) for v in fr0.get("rect", [0.2, 0.2, 0.5, 0.5])]
                    detail_first = bool(reading_order) and any(
                        kw in reading_order[0].lower() for kw in ("局部", "控制", "接口", "特写", "detail", "control", "port")
                    )
                    gap = 0.22
                    whole_w = w * 0.42
                    det_w = w - whole_w - gap
                    if detail_first:
                        dx, wx = x, x + det_w + gap
                    else:
                        wx, dx = x, x + whole_w + gap

                    # Whole orientation anchor (`user_asset::<aid>`) + subtle focus callout box
                    cap_h = 0.34
                    avail_h = max(0.8, h - cap_h)
                    with Image.open(p) as im_w:
                        norm_w = ImageOps.exif_transpose(im_w)
                        ar_w = norm_w.width / max(1, norm_w.height)
                    box_ar = whole_w / max(0.1, avail_h)
                    if ar_w > box_ar:
                        pw, ph = whole_w, whole_w / ar_w
                    else:
                        ph, pw = avail_h, avail_h * ar_w
                    px = wx + (whole_w - pw) / 2.0
                    py = y + (avail_h - ph) / 2.0
                    pic_w = slide.shapes.add_picture(str(p), Inches(px), Inches(py), width=Inches(pw), height=Inches(ph))
                    pic_w.name = f"user_asset::{aid}"
                    # Highlight focus region right on the whole-object anchor
                    self.add_rect(
                        slide,
                        px + f_rect[0] * pw,
                        py + f_rect[1] * ph,
                        max(0.18, f_rect[2] * pw),
                        max(0.18, f_rect[3] * ph),
                        fill_hex=None,
                        line_hex=self.pal["terracotta"],
                        line_pt=1.75,
                        name=f"vis_focus_box_{aid}",
                    )
                    self.add_textbox(
                        slide, wx, min(py + ph + 0.05, y + h - 0.32), whole_w, 0.32,
                        "整机定位（红框标示局部位置）",
                        font_pt=11.0, color_hex=self.pal["muted"], align=PP_ALIGN.CENTER, name=f"user_asset::{aid}_cap"
                    )
                    # Magnified native <a:srcRect> detail panel (`detail::<aid>::<f_label>`)
                    det_cap = str(fr0.get("caption") or caption or f"局部放大：{fr0.get('label', '关键区域')}")
                    self._place_native_cropped_detail(
                        slide, p, dx, y, det_w, h - 0.06, f_rect,
                        shape_name=f"detail::{aid}::{f_label}",
                        slide_num=slide_num,
                        object_id=f_label,
                        caption=det_cap,
                        min_detail_px=int(fr0.get("min_detail_px", 160)),
                    )
                    print(
                        f"[TASK LAYOUT] Slide {slide_num}: slide_task=inspect_object "
                        f"(detail_first={detail_first}) -> whole+native-detail view for {aid}.{f_label}"
                    )
                    return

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
        elif vtype == "bar_chart":
            self._draw_bar_chart(slide, spec, x, y, w, h)
        elif vtype == "multi_series_overlay":
            self._draw_multi_series_chart(slide, spec, x, y, w, h, slide_num, mode="overlay")
        elif vtype == "small_multiples":
            self._draw_multi_series_chart(slide, spec, x, y, w, h, slide_num, mode="small_multiples")

    def _primary_visual_aspect_ratio(self, vis: dict | None) -> float | None:
        if not isinstance(vis, dict):
            return None
        vtype = vis.get("type")
        if vtype not in ("user_asset", "image") and not vis.get("asset_id"):
            return None
        aid = vis.get("asset_id", "")
        meta_a = self.user_assets_by_id.get(aid) or {}
        raw_path = vis.get("asset_path") or meta_a.get("path") or ""
        if not raw_path:
            return None
        p = Path(raw_path)
        if not p.is_absolute():
            if self.brief_dir and (self.brief_dir / p).exists():
                p = self.brief_dir / p
            else:
                p = self.assets_dir / p
        if not p.exists():
            return None
        try:
            with Image.open(p) as im:
                norm = ImageOps.exif_transpose(im)
                return norm.width / max(1, norm.height)
        except Exception:
            return None

    def _draw_bar_chart(self, slide, spec: dict, x: float, y: float, w: float, h: float):
        """Native editable vertical bar chart with locked axis range and clean typography."""
        cats = spec.get("categories") or []
        vals = [float(v) for v in (spec.get("values") or [])]
        if not cats or len(cats) != len(vals):
            return
        y_min = float(spec.get("y_min", 0.0))
        y_max = float(spec.get("y_max", max(vals) * 1.15 if vals else 100.0))
        if y_max <= y_min:
            y_max = y_min + 1.0
        unit = str(spec.get("unit") or "").strip()
        vfmt = str(spec.get("value_fmt") or "{:.1f}")
        y_fmt = str(spec.get("y_fmt") or "{:.0f}")
        hl_idx = spec.get("highlight_index")
        base_col = self.pal.get(spec.get("bar_color", "steel"), spec.get("bar_color", self.pal["steel"]))
        hl_col = self.pal.get(spec.get("highlight_color", "terracotta"), spec.get("highlight_color", self.pal["terracotta"]))

        px0, py0 = x + 0.78, y + 0.50
        pw, ph = max(2.0, w - 1.00), max(1.8, h - 1.25)

        if spec.get("top_label"):
            self.add_textbox(
                slide, px0, y + 0.04, pw, 0.34, spec["top_label"],
                font_pt=13, color_hex=self.pal["muted"], bold=True, name="vis_bc_top"
            )
        elif unit:
            self.add_textbox(
                slide, x, y + 0.06, 1.4, 0.32, unit,
                font_pt=12, color_hex=self.pal["muted"], font_name=self.typo["kpi_font"], name="vis_bc_unit"
            )

        self.add_rect(slide, px0, py0, 0.018, ph, self.pal["navy"], name="vis_bc_yaxis")
        self.add_rect(slide, px0, py0 + ph, pw, 0.018, self.pal["navy"], name="vis_bc_xaxis")

        n_ticks = 5
        for i in range(n_ticks):
            yv = y_min + (y_max - y_min) * i / (n_ticks - 1)
            gy = py0 + ph - ((yv - y_min) / (y_max - y_min)) * ph
            if i > 0:
                self.add_rect(slide, px0 + 0.02, gy, pw - 0.02, 0.008, self.pal["hairline"], name=f"vis_bc_grid_{i}")
            self.add_textbox(
                slide, x, gy - 0.14, 0.70, 0.28, y_fmt.format(yv),
                font_pt=11, color_hex=self.pal["muted"], font_name=self.typo["kpi_font"],
                align=PP_ALIGN.RIGHT, name=f"vis_bc_yt_{i}"
            )

        n = len(vals)
        slot_w = pw / max(1, n)
        bar_w = min(0.88, slot_w * 0.56)
        for idx, (cat, val) in enumerate(zip(cats, vals)):
            ratio = max(0.0, min(1.0, (val - y_min) / (y_max - y_min)))
            bh = max(0.04, ratio * ph)
            bx = px0 + idx * slot_w + (slot_w - bar_w) / 2.0
            by = py0 + ph - bh
            is_hl = (hl_idx is not None and int(hl_idx) == idx) or (hl_idx is None and idx == n - 1)
            col = hl_col if is_hl else base_col
            self.add_rect(slide, bx, by, bar_w, bh, col, name=f"vis_bc_bar_{idx}")
            self.add_textbox(
                slide, bx - 0.22, max(y + 0.26, by - 0.34), bar_w + 0.44, 0.30, vfmt.format(val),
                font_pt=12.5, color_hex=col if is_hl else self.pal["navy"], bold=True,
                font_name=self.typo["kpi_font"], align=PP_ALIGN.CENTER, name=f"vis_bc_val_{idx}"
            )
            self.add_textbox(
                slide, px0 + idx * slot_w, py0 + ph + 0.08, slot_w, 0.34, str(cat),
                font_pt=12, color_hex=self.pal["ink"], align=PP_ALIGN.CENTER, name=f"vis_bc_cat_{idx}"
            )

        if spec.get("x_label"):
            self.add_textbox(
                slide, px0, py0 + ph + 0.42, pw, 0.30, spec["x_label"],
                font_pt=12, color_hex=self.pal["muted"], align=PP_ALIGN.CENTER, name="vis_bc_xlabel"
            )

    def _draw_multi_series_chart(self, slide, spec: dict, x: float, y: float, w: float, h: float, slide_num: int, mode: str = "overlay"):
        """
        Render the same raw multi-series dataset in two distinct reading-task modes (研测 3 / S13):
          - `overlay`: all series plotted on one shared locked Y-axis with direct end labels (co-movement)
          - `small_multiples`: stacked strips locking the exact same Y-axis, highlighting one series per strip
            over faint background peers (single-series tracking without dropping outliers or raw values).
        """
        series_list = spec.get("series") or []
        x_labels = spec.get("x_labels") or []
        if not series_list:
            return
        all_vals = [float(v) for s in series_list for v in (s.get("values") or [])]
        if not all_vals:
            return
        y_min = float(spec.get("y_min", min(all_vals)))
        y_max = float(spec.get("y_max", max(all_vals)))
        if y_max <= y_min:
            y_max = y_min + 1.0
        y_fmt = str(spec.get("y_fmt") or "{:.0f}")
        v_fmt = str(spec.get("value_fmt") or "{:.1f}")
        palette_hex = [
            self.pal["navy"], self.pal["terracotta"], self.pal["steel"],
            self.pal["ink"], self.pal["muted"], self.pal["navy"],
        ]

        if spec.get("top_label"):
            self.add_textbox(
                slide, x + 0.72, y + 0.02, w - 0.80, 0.34, spec["top_label"],
                font_pt=12.5, color_hex=self.pal["muted"], bold=True, name="vis_ms_top"
            )

        out_dir = self.assets_dir / "generated_charts"
        out_dir.mkdir(parents=True, exist_ok=True)

        if mode == "overlay":
            px0, py0 = x + 0.76, y + 0.48
            pw, ph = max(2.0, w - 2.05), max(1.8, h - 1.15)
            self.add_rect(slide, px0, py0, 0.018, ph, self.pal["navy"], name="vis_ms_yaxis")
            self.add_rect(slide, px0, py0 + ph, pw, 0.018, self.pal["navy"], name="vis_ms_xaxis")
            for i in range(4):
                yv = y_min + (y_max - y_min) * i / 3.0
                gy = py0 + ph - ((yv - y_min) / (y_max - y_min)) * ph
                if i > 0:
                    self.add_rect(slide, px0 + 0.02, gy, pw - 0.02, 0.008, self.pal["hairline"], name=f"vis_ms_grid_{i}")
                self.add_textbox(
                    slide, x, gy - 0.13, 0.68, 0.26, y_fmt.format(yv),
                    font_pt=11, color_hex=self.pal["muted"], font_name=self.typo["kpi_font"],
                    align=PP_ALIGN.RIGHT, name=f"vis_ms_yt_{i}"
                )

            # Anti-aliased line overlay image placed strictly inside plot box
            dpi = 220
            img_w, img_h = max(64, int(round(pw * dpi))), max(64, int(round(ph * dpi)))
            im = Image.new("RGBA", (img_w, img_h), (0, 0, 0, 0))
            draw = ImageDraw.Draw(im)
            pad_x = int(img_w * 0.04)
            usable_w = max(10, img_w - 2 * pad_x)
            n_pts = max(2, max(len(s.get("values") or []) for s in series_list))

            def to_px(idx_p: int, val_p: float) -> tuple[float, float]:
                rx = pad_x + (idx_p / max(1, n_pts - 1)) * usable_w
                ry = img_h - 6 - max(0.0, min(1.0, (val_p - y_min) / (y_max - y_min))) * (img_h - 12)
                return rx, ry

            end_ys: list[tuple[int, float, str, str]] = []
            for s_i, s in enumerate(series_list):
                vals = [float(v) for v in (s.get("values") or [])]
                col_hex = palette_hex[s_i % len(palette_hex)]
                is_hl = bool(s.get("highlight"))
                pts_px = [to_px(k, v) for k, v in enumerate(vals)]
                draw.line(pts_px, fill=(*hex_to_tuple(col_hex), 240 if is_hl else 175), width=6 if is_hl else 3)
                if pts_px:
                    end_y_in = py0 + (pts_px[-1][1] / img_h) * ph
                    end_ys.append((s_i, end_y_in, str(s.get("name", f"S{s_i+1}")), col_hex))

            png_path = out_dir / f"slide_{slide_num:02d}_ms_overlay.png"
            im.save(png_path)
            pic = slide.shapes.add_picture(str(png_path), Inches(px0), Inches(py0), width=Inches(pw), height=Inches(ph))
            pic.name = "vis_ms_overlay_canvas"

            # Direct end labels with anti-collision spacing + native outlier annotations
            end_ys.sort(key=lambda t: t[1])
            last_y = py0 - 0.15
            for s_i, ey, sname, col_hex in end_ys:
                ty = max(last_y + 0.28, ey - 0.14)
                ty = min(ty, py0 + ph - 0.26)
                last_y = ty
                self.add_textbox(
                    slide, px0 + pw + 0.08, ty, 1.18, 0.28, sname,
                    font_pt=11, color_hex=col_hex, bold=True, name=f"vis_ms_series_{s_i}"
                )
            for s_i, s in enumerate(series_list):
                oi = s.get("outlier_index")
                vals = [float(v) for v in (s.get("values") or [])]
                if isinstance(oi, int) and 0 <= oi < len(vals):
                    ox_in = px0 + (0.04 + 0.92 * (oi / max(1, n_pts - 1))) * pw
                    oy_in = py0 + ph - max(0.0, min(1.0, (vals[oi] - y_min) / (y_max - y_min))) * ph
                    self.add_oval(slide, ox_in - 0.07, oy_in - 0.07, 0.14, 0.14, self.pal["terracotta"], name=f"vis_ms_dot_{s_i}_{oi}")
                    self.add_textbox(
                        slide, ox_in - 0.35, max(py0 - 0.08, oy_in - 0.32), 0.85, 0.26, v_fmt.format(vals[oi]),
                        font_pt=11, color_hex=self.pal["terracotta"], bold=True,
                        font_name=self.typo["kpi_font"], align=PP_ALIGN.CENTER, name=f"vis_ms_pt_{s_i}_{oi}"
                    )
            xt_w = min(0.80, (pw * 0.90) / max(1, len(x_labels) - 1) - 0.06) if len(x_labels) > 1 else 0.80
            for k, xlbl in enumerate(x_labels):
                xx = px0 + (0.04 + 0.92 * (k / max(1, len(x_labels) - 1))) * pw
                self.add_textbox(
                    slide, xx - xt_w / 2.0, py0 + ph + 0.06, xt_w, 0.26, str(xlbl),
                    font_pt=10.5, color_hex=self.pal["muted"], align=PP_ALIGN.CENTER, name=f"vis_ms_xt_{k}"
                )
        else:
            # Small multiples: one strip per series, identical locked Y-axis, faint background peers!
            n_s = len(series_list)
            strip_top = y + 0.46
            strip_avail_h = max(2.0, h - 0.95)
            gap_y = 0.10
            sh_in = (strip_avail_h - gap_y * (n_s - 1)) / max(1, n_s)
            lbl_w = 1.25
            px0 = x + lbl_w + 0.42
            pw = max(2.0, w - lbl_w - 0.60)
            n_pts = max(2, max(len(s.get("values") or []) for s in series_list))

            dpi = 200
            img_w, img_h = max(64, int(round(pw * dpi))), max(40, int(round(sh_in * dpi)))
            pad_x = int(img_w * 0.04)
            usable_w = max(10, img_w - 2 * pad_x)

            def to_px_s(idx_p: int, val_p: float) -> tuple[float, float]:
                rx = pad_x + (idx_p / max(1, n_pts - 1)) * usable_w
                ry = img_h - 4 - max(0.0, min(1.0, (val_p - y_min) / (y_max - y_min))) * (img_h - 8)
                return rx, ry

            for s_i, s in enumerate(series_list):
                sy = strip_top + s_i * (sh_in + gap_y)
                is_hl = bool(s.get("highlight"))
                fg_hex = self.pal["terracotta"] if is_hl else self.pal["navy"]
                self.add_rect(slide, px0, sy, pw, sh_in, "#F4F6F7", line_hex=self.pal["hairline"], line_pt=0.5, name=f"vis_ms_strip_{s_i}")
                self.add_textbox(
                    slide, x, sy + sh_in * 0.20, lbl_w, 0.34, str(s.get("name", f"S{s_i+1}")),
                    font_pt=11.5, color_hex=fg_hex, bold=True, align=PP_ALIGN.RIGHT, name=f"vis_ms_series_{s_i}"
                )
                if s_i == 0:
                    self.add_textbox(
                        slide, x + lbl_w + 0.04, sy - 0.04, 0.36, 0.22, y_fmt.format(y_max),
                        font_pt=9.5, color_hex=self.pal["muted"], font_name=self.typo["kpi_font"], align=PP_ALIGN.RIGHT, name="vis_ms_yt_max"
                    )
                    self.add_textbox(
                        slide, x + lbl_w + 0.04, sy + sh_in - 0.20, 0.36, 0.22, y_fmt.format(y_min),
                        font_pt=9.5, color_hex=self.pal["muted"], font_name=self.typo["kpi_font"], align=PP_ALIGN.RIGHT, name="vis_ms_yt_min"
                    )
                im = Image.new("RGBA", (img_w, img_h), (0, 0, 0, 0))
                draw = ImageDraw.Draw(im)
                # Draw all peer series faintly first for relative context
                for p_i, ps in enumerate(series_list):
                    if p_i == s_i:
                        continue
                    pvals = [float(v) for v in (ps.get("values") or [])]
                    draw.line([to_px_s(k, v) for k, v in enumerate(pvals)], fill=(195, 203, 210, 170), width=2)
                # Draw foreground target series crisply on top
                vals = [float(v) for v in (s.get("values") or [])]
                draw.line([to_px_s(k, v) for k, v in enumerate(vals)], fill=(*hex_to_tuple(fg_hex), 255), width=5)
                png_p = out_dir / f"slide_{slide_num:02d}_ms_strip_{s_i}.png"
                im.save(png_p)
                pic = slide.shapes.add_picture(str(png_p), Inches(px0), Inches(sy), width=Inches(pw), height=Inches(sh_in))
                pic.name = f"vis_ms_strip_img_{s_i}"

                oi = s.get("outlier_index")
                if isinstance(oi, int) and 0 <= oi < len(vals):
                    ox_in = px0 + (0.04 + 0.92 * (oi / max(1, n_pts - 1))) * pw
                    oy_in = sy + sh_in - max(0.0, min(1.0, (vals[oi] - y_min) / (y_max - y_min))) * sh_in
                    self.add_oval(slide, ox_in - 0.055, oy_in - 0.055, 0.11, 0.11, self.pal["terracotta"], name=f"vis_ms_dot_{s_i}_{oi}")
                    self.add_textbox(
                        slide, ox_in + 0.08, max(sy, oy_in - 0.14), 0.72, 0.24, v_fmt.format(vals[oi]),
                        font_pt=10.5, color_hex=self.pal["terracotta"], bold=True,
                        font_name=self.typo["kpi_font"], name=f"vis_ms_pt_{s_i}_{oi}"
                    )
            xt_w = min(0.76, (pw * 0.90) / max(1, len(x_labels) - 1) - 0.06) if len(x_labels) > 1 else 0.76
            for k, xlbl in enumerate(x_labels):
                xx = px0 + (0.04 + 0.92 * (k / max(1, len(x_labels) - 1))) * pw
                self.add_textbox(
                    slide, xx - xt_w / 2.0, strip_top + strip_avail_h + 0.06, xt_w, 0.26, str(xlbl),
                    font_pt=10.5, color_hex=self.pal["muted"], align=PP_ALIGN.CENTER, name=f"vis_ms_xt_{k}"
                )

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

    # ------------------------------------------------------------------
    # Visual Upgrade (F01–F04): Multi-Image, Native <a:srcRect> Detail & Adaptive Layout Engine
    # ------------------------------------------------------------------
    def _resolve_asset_path(self, raw_path: str) -> Path:
        return resolve_asset_path(raw_path, brief_dir=self.brief_dir, assets_dir=self.assets_dir)

    def _resolve_and_verify_visual_source(self, aid: str, oid: str, vo: dict, slide_num: int) -> Path:
        """Resolve source strictly from brief.user_assets[aid]; reject conflicting asset_path overrides."""
        meta_a = self.user_assets_by_id.get(aid) or {}
        reg_rel = str(meta_a.get("path") or "").strip()
        ov_rel = str(vo.get("asset_path") or "").strip()

        if meta_a and reg_rel:
            reg_path = self._resolve_asset_path(reg_rel)
            if not reg_path.exists():
                raise FileNotFoundError(
                    f"Slide {slide_num} object `{oid}`: missing registered asset `{aid}` at `{reg_rel}`."
                )
            if ov_rel:
                ov_path = self._resolve_asset_path(ov_rel)
                if not ov_path.exists():
                    raise FileNotFoundError(
                        f"Slide {slide_num} object `{oid}`: overridden asset_path `{ov_rel}` not found."
                    )
                if ov_path.resolve() != reg_path.resolve():
                    verdict, detail = compare_image_to_file(ov_path, reg_path)
                    if verdict not in ("EXACT_BYTES", "EXACT_PIXELS"):
                        other_aid, _, other_rel = find_matching_registered_asset(
                            ov_path, self.user_assets_by_id, self.brief_dir, exclude_aid=aid, assets_dir=self.assets_dir
                        )
                        extra = f" (matches registered `{other_aid}`: {other_rel})" if other_aid else ""
                        raise ValueError(
                            f"Slide {slide_num} object `{oid}`: asset_path `{ov_rel}` conflicts with registered `{aid}` (`{reg_rel}`){extra}; {detail}."
                        )
            return reg_path

        img_path = self._resolve_asset_path(ov_rel)
        if not img_path.exists():
            raise FileNotFoundError(f"Slide {slide_num} object `{oid}`: missing asset `{aid}` at `{ov_rel}`.")
        return img_path

    def _get_exif_oriented_copy(self, img_path: Path, cache_key: str) -> tuple[Path, int, int]:
        """Return EXIF-oriented image path without EVER modifying the read-only original file."""
        with Image.open(img_path) as im:
            exif = im.getexif()
            orient = exif.get(274, 1) if exif else 1
            if orient == 1:
                return img_path, im.width, im.height
            fixed = ImageOps.exif_transpose(im)
            cache_dir = self.assets_dir / "oriented_cache"
            cache_dir.mkdir(parents=True, exist_ok=True)
            out_p = cache_dir / f"{cache_key}_{img_path.stem}.png"
            fixed.save(out_p)
            return out_p, fixed.width, fixed.height

    def _place_native_cropped_detail(
        self,
        slide,
        img_path: Path,
        x_in: float,
        y_in: float,
        w_in: float,
        h_in: float,
        source_rect: list[float],
        shape_name: str,
        slide_num: int,
        object_id: str,
        caption: str = "",
        caption_rect_cm: list[float] | None = None,
        min_detail_px: int = 220,
        on_dark: bool = False,
    ):
        sx, sy, sw, sh = [float(v) for v in source_rect]
        if not (sw > 0 and sh > 0 and sx >= 0 and sy >= 0 and sx + sw <= 1.0001 and sy + sh <= 1.0001):
            raise ValueError(
                f"Slide {slide_num} object `{object_id}`: source_rect {source_rect} out of normalized [0, 1] bounds."
            )

        use_path, iw, ih = self._get_exif_oriented_copy(img_path, shape_name.replace(":", "_"))
        crop_w_px = iw * sw
        crop_h_px = ih * sh
        if min(crop_w_px, crop_h_px) < min_detail_px:
            print(
                f"[DETAIL RESOLUTION WARN] Slide {slide_num} `{shape_name}` detail crop is only "
                f"{crop_w_px:.0f}x{crop_h_px:.0f} px (< {min_detail_px} px); request a close-up photo instead of fabricating detail."
            )

        cap_h = 0.0 if (not caption or caption_rect_cm) else 0.34
        avail_h = max(0.3, h_in - cap_h)
        crop_ar = crop_w_px / max(1.0, crop_h_px)
        box_ar = w_in / max(0.1, avail_h)
        if crop_ar > box_ar:
            pw, ph = w_in, w_in / crop_ar
        else:
            ph, pw = avail_h, avail_h * crop_ar
        px = x_in + (w_in - pw) / 2.0
        py = y_in + (avail_h - ph) / 2.0

        pic = slide.shapes.add_picture(str(use_path), Inches(px), Inches(py), width=Inches(pw), height=Inches(ph))
        pic.name = shape_name

        blipFill = pic._element.find(qn("p:blipFill"))
        for old_sr in blipFill.findall(qn("a:srcRect")):
            blipFill.remove(old_sr)
        l_val = int(round(max(0.0, sx) * 100000))
        t_val = int(round(max(0.0, sy) * 100000))
        r_val = int(round(max(0.0, 1.0 - sx - sw) * 100000))
        b_val = int(round(max(0.0, 1.0 - sy - sh) * 100000))
        sr_el = parse_xml(
            f'<a:srcRect xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            f'l="{l_val}" t="{t_val}" r="{r_val}" b="{b_val}"/>'
        )
        blip_el = blipFill.find(qn("a:blip"))
        if blip_el is not None:
            blipFill.insert(list(blipFill).index(blip_el) + 1, sr_el)
        else:
            blipFill.insert(0, sr_el)

        if caption:
            if caption_rect_cm and len(caption_rect_cm) == 4:
                cx, cy, cw, ch = [float(v) / 2.54 for v in caption_rect_cm]
            else:
                cx, cy, cw, ch = x_in, py + ph + 0.05, w_in, 0.30
            cap_col = "#9AA8B2" if on_dark else self.pal["muted"]
            self.add_textbox(
                slide, cx, cy, cw, ch, caption,
                font_pt=11.5, color_hex=cap_col, align=PP_ALIGN.CENTER, name=f"caption::{object_id}"
            )

    def _render_visuals_list(self, slide, sdata: dict, visuals_list: list[dict]):
        slide_num = sdata["slide_number"]
        pv = sdata.get("primary_visual") or {}
        if pv and pv.get("type") not in (None, "none"):
            raise ValueError(f"Slide {slide_num}: cannot specify both `visuals` and `primary_visual`.")

        forbid_details = bool((self.brief.get("template_spec") or {}).get("forbid_detail_views", False))
        on_dark = sdata.get("background_tier") == "dark_neutral" or bool(sdata.get("title_on_dark"))
        seen_oids: set[str] = set()
        whole_counts: dict[str, int] = {}

        for vo in visuals_list:
            aid = vo.get("asset_id")
            oid = vo.get("object_id")
            if not aid or not oid:
                raise ValueError(f"Slide {slide_num}: every visuals item requires `asset_id` and `object_id`.")
            if oid in seen_oids:
                raise ValueError(f"Slide {slide_num}: duplicate visuals object_id `{oid}`.")
            seen_oids.add(oid)

            derived = vo.get("derived_from_asset_id")
            if derived and derived != aid:
                raise ValueError(f"Slide {slide_num} object `{oid}`: derived_from_asset_id `{derived}` != asset_id `{aid}`.")

            meta_a = self.user_assets_by_id.get(aid) or {}
            img_path = self._resolve_and_verify_visual_source(aid, oid, vo, slide_num)

            rcm = vo.get("rect_cm")
            if not (isinstance(rcm, list) and len(rcm) == 4):
                raise ValueError(f"Slide {slide_num} object `{oid}`: missing valid rect_cm [l, t, w, h].")
            x_in, y_in, w_in, h_in = [float(v) / 2.54 for v in rcm]

            caption = vo.get("caption") if vo.get("caption") is not None else meta_a.get("caption", "")
            cap_rcm = vo.get("caption_rect_cm")
            srect = vo.get("source_rect")

            if srect is not None:
                if forbid_details:
                    print(f"[INFO] Slide {slide_num}: template forbids detail views; skipping detail `{aid}::{oid}`.")
                    continue
                if meta_a.get("allow_detail_crop") is False:
                    raise ValueError(f"Slide {slide_num} object `{oid}`: asset `{aid}` forbids detail crop.")
                self._place_native_cropped_detail(
                    slide, img_path, x_in, y_in, w_in, h_in, srect,
                    shape_name=f"detail::{aid}::{oid}",
                    slide_num=slide_num,
                    object_id=oid,
                    caption=caption,
                    caption_rect_cm=cap_rcm,
                    min_detail_px=int(vo.get("min_detail_px", 220)),
                    on_dark=on_dark,
                )
            else:
                whole_counts[aid] = whole_counts.get(aid, 0) + 1
                sname = f"user_asset::{aid}" if whole_counts[aid] == 1 else f"user_asset::{aid}::{oid}"
                crop_pol = vo.get("crop_policy") or meta_a.get("crop_policy") or "preserve_full"
                use_path, _, _ = self._get_exif_oriented_copy(img_path, sname.replace(":", "_"))
                if cap_rcm and len(cap_rcm) == 4:
                    self._place_picture_with_policy(slide, use_path, x_in, y_in, w_in, h_in, crop_pol, shape_name=sname, caption="")
                    cx, cy, cw, ch = [float(v) / 2.54 for v in cap_rcm]
                    if caption:
                        cap_col = "#9AA8B2" if on_dark else self.pal["muted"]
                        self.add_textbox(slide, cx, cy, cw, ch, caption, font_pt=11.5, color_hex=cap_col, align=PP_ALIGN.CENTER, name=f"caption::{oid}")
                else:
                    self._place_picture_with_policy(slide, use_path, x_in, y_in, w_in, h_in, crop_pol, shape_name=sname, caption=caption)

    def _estimate_text_height_cm(self, text: str, font_pt: float, box_w_cm: float) -> float:
        lines = 0
        for para in str(text).split("\n"):
            if not para.strip():
                lines += 1
                continue
            w_cm = 0.0
            for ch in para:
                w_cm += (font_pt * 0.036) if re.match(r"[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef]", ch) else (font_pt * 0.020)
            lines += max(1, math.ceil(w_cm / max(1.0, box_w_cm)))
        return lines * (font_pt * 0.0353 * 1.28)

    def _build_visual_first_slide(self, slide, sdata: dict, layout_idx: int | None):
        """
        Compile a visual-first slide (`visuals:` + optional `title_zone_cm` + `text_rows`) with
        content-aware adaptation for portrait-vs-landscape swaps and doubled title length (F02/F03/A02).
        """
        self.add_bg(slide, sdata.get("background_tier", "paper_neutral"), bg_hex=sdata.get("background_hex"))
        visuals_in = [dict(v) for v in (sdata.get("visuals") or [])]

        tzone = sdata.get("title_zone_cm")
        title_txt = str(sdata.get("title") or "").strip()
        used_external_fallback = False
        min_pt = float((self.tokens.get("qa_limits") or {}).get("min_title_pt", 24))
        if sdata.get("title_pt"):
            chosen_pt = float(sdata["title_pt"])
            min_pt = min(min_pt, chosen_pt)
        else:
            chosen_pt = float(self.fs.get("cover_title" if sdata["layout_id"] == "L01" else "slide_title", 32))

        slide_area_cm2 = (self.c["width_in"] * 2.54) * (self.c["height_in"] * 2.54)
        def is_full_bleed_visual(vo: dict) -> bool:
            rc = vo.get("rect_cm")
            if not (isinstance(rc, list) and len(rc) == 4):
                return False
            return (float(rc[2]) * float(rc[3])) >= 0.85 * slide_area_cm2

        def boxes_collide(b1, b2) -> bool:
            return not (b1[0] + b1[2] <= b2[0] + 0.1 or b2[0] + b2[2] <= b1[0] + 0.1 or b1[1] + b1[3] <= b2[1] + 0.1 or b2[1] + b2[3] <= b1[1] + 0.1)

        # F02/F03/A02: Detect portrait photo placed into a landscape visual slot (real pixel orientation check!)
        portrait_mismatch = False
        if len(visuals_in) == 1 and visuals_in[0].get("source_rect") is None and visuals_in[0].get("rect_cm"):
            vo0 = visuals_in[0]
            rc0 = [float(x) for x in vo0["rect_cm"]]
            slot_ar = rc0[2] / max(0.1, rc0[3])
            try:
                p0 = self._resolve_and_verify_visual_source(vo0["asset_id"], vo0["object_id"], vo0, sdata["slide_number"])
                with Image.open(p0) as im0:
                    norm0 = ImageOps.exif_transpose(im0)
                    img_ar = norm0.width / max(1, norm0.height)
                if slot_ar > 1.25 and img_ar < 0.85:
                    portrait_mismatch = True
            except Exception:
                pass

        if tzone and len(tzone) == 4 and title_txt:
            tx, ty, tw, th = [float(v) for v in tzone]
            collides_visual = any(
                boxes_collide((tx, ty, tw, th), tuple(float(v) for v in vo["rect_cm"]))
                for vo in visuals_in
                if vo.get("rect_cm") and vo.get("crop_policy") != "allow_crop_fill" and not is_full_bleed_visual(vo)
            )
            # 艺测 1: Also check whether title_zone_cm would occlude ANY user-annotated protected_regions (e.g. A14 distant mountain)!
            collides_protected = False
            occluded_label = ""
            for vo in visuals_in:
                rc = vo.get("rect_cm")
                ua_v = self.user_assets_by_id.get(str(vo.get("asset_id") or "")) or {}
                if not rc or not (ua_v.get("protected_regions") or []):
                    continue
                vx, vy, vw, vh = [float(x) for x in rc]
                for pr in ua_v.get("protected_regions") or []:
                    prx, pry, prw, prh = [float(x) for x in pr.get("rect", [0, 0, 0, 0])]
                    pr_cm = (vx + prx * vw, vy + pry * vh, prw * vw, prh * vh)
                    if boxes_collide((tx, ty, tw, th), pr_cm):
                        collides_protected = True
                        occluded_label = f"{vo.get('asset_id')}.{pr.get('label', 'protected')}"
                        break
                if collides_protected:
                    break

            est_h = self._estimate_text_height_cm(title_txt, chosen_pt, tw)
            while est_h > th and chosen_pt - 2 >= min_pt:
                chosen_pt -= 2
                est_h = self._estimate_text_height_cm(title_txt, chosen_pt, tw)

            if est_h > th or collides_visual or collides_protected or portrait_mismatch:
                used_external_fallback = True
                if collides_protected:
                    reason = f"title_zone_cm would occlude protected region `{occluded_label}`"
                elif portrait_mismatch:
                    reason = "portrait image in landscape slot"
                else:
                    reason = "title overflow/collision in title_zone_cm"
                print(f"[LAYOUT ADAPT] Slide {sdata['slide_number']}: {reason} -> switching to external split column.")
                # Check if even the expanded left split column overflows at min_title_pt -> explicit conflict notice (never silently truncate!)
                fb_pt = max(min_pt, min(chosen_pt, 28.0))
                fb_h = self._estimate_text_height_cm(title_txt, fb_pt, 11.0)
                if fb_h > 10.8:
                    print(
                        f"[LAYOUT CONFLICT] Slide {sdata['slide_number']}: title height ({fb_h:.1f} cm at {fb_pt:.0f}pt) "
                        "exceeds available left column (10.8 cm); keeping mandatory text intact — manual split/shortening requested."
                    )
                if visuals_in:
                    min_x = min(float(v["rect_cm"][0]) for v in visuals_in)
                    max_x = max(float(v["rect_cm"][0]) + float(v["rect_cm"][2]) for v in visuals_in)
                    min_y = min(float(v["rect_cm"][1]) for v in visuals_in)
                    max_y = max(float(v["rect_cm"][1]) + float(v["rect_cm"][3]) for v in visuals_in)
                    span_x = max(1.0, max_x - min_x)
                    span_y = max(1.0, max_y - min_y)
                    if portrait_mismatch and len(visuals_in) == 1:
                        visuals_in[0]["rect_cm"] = [14.2, 1.5, 18.0, 14.9]
                        visuals_in[0]["crop_policy"] = "preserve_full"
                        visuals_in[0].pop("caption_rect_cm", None)
                    else:
                        scale = min(19.0 / span_x, 14.8 / span_y, 1.0)
                        for vo in visuals_in:
                            vx, vy, vw, vh = [float(x) for x in vo["rect_cm"]]
                            vo["rect_cm"] = [
                                round(13.2 + (vx - min_x) * scale, 3),
                                round(1.8 + (vy - min_y) * scale, 3),
                                round(vw * scale, 3),
                                round(vh * scale, 3),
                            ]
                            vo.pop("caption_rect_cm", None)

        # Render visuals BEFORE foreground titles/text so negative-space titles always sit cleanly on top
        self._render_visuals_list(slide, sdata, visuals_in)

        has_explicit_title_row = any(r.get("id") in ("title", "cover_title") for r in (sdata.get("text_rows") or []))
        if tzone and len(tzone) == 4 and title_txt:
            tx, ty, tw, th = [float(v) for v in tzone]
            on_dark = sdata.get("background_tier") in ("cover_photo_scrim", "dark_neutral") or bool(sdata.get("title_on_dark"))
            if used_external_fallback:
                fb_title_col = self.pal["white"] if on_dark else self.pal["navy"]
                fb_sub_col = "#DCE4EA" if on_dark else self.pal["muted"]
                self.add_textbox(
                    slide, 1.35 / 2.54, 2.00 / 2.54, 11.20 / 2.54, 10.60 / 2.54, title_txt,
                    font_pt=max(min_pt, min(chosen_pt, 28.0)), color_hex=fb_title_col,
                    bold=True, font_name=self.typo["title_font"], name="title"
                )
                sub = (sdata.get("content") or {}).get("subtitle")
                if sub:
                    self.add_textbox(
                        slide, 1.35 / 2.54, 12.90 / 2.54, 11.20 / 2.54, 2.60 / 2.54, sub,
                        font_pt=16, color_hex=fb_sub_col, name="cover_subtitle"
                    )
            else:
                t_col = self.pal["white"] if on_dark else self.pal["navy"]
                self.add_textbox(
                    slide, tx / 2.54, ty / 2.54, tw / 2.54, th / 2.54, title_txt,
                    font_pt=chosen_pt, color_hex=t_col, bold=True, font_name=self.typo["title_font"], name="title"
                )
                sub = (sdata.get("content") or {}).get("subtitle")
                if sub:
                    sub_col = "#DCE4EA" if on_dark else self.pal["muted"]
                    self.add_textbox(
                        slide, tx / 2.54, (ty + th + 0.35) / 2.54, tw / 2.54, 2.40 / 2.54, sub,
                        font_pt=16, color_hex=sub_col, name="cover_subtitle"
                    )
        elif not has_explicit_title_row and title_txt and sdata["layout_id"] != "L01":
            self.add_header(slide, sdata, layout_idx)

        if sdata.get("text_rows"):
            style_tbl = self.bp.get("style_table") or {}
            for row in sdata["text_rows"]:
                if used_external_fallback and row.get("id") in ("title", "cover_title"):
                    continue
                st = style_tbl.get(row.get("style", "文"), {"pt": 16, "bold": False, "color": self.pal["ink"]})
                x_cm, y_cm, w_cm, h_cm = [float(v) for v in row["rect_cm"]]
                self.add_textbox(
                    slide, x_cm / 2.54, y_cm / 2.54, w_cm / 2.54, h_cm / 2.54, row["text"],
                    font_pt=float(st["pt"]), color_hex=st["color"], bold=bool(st["bold"]),
                    font_name=self.typo["title_font"] if st.get("bold") else self.typo["body_font"],
                    align=PP_ALIGN.RIGHT if row.get("align") == "right" else PP_ALIGN.LEFT,
                    name=row.get("id", "row"),
                )

        if sdata["layout_id"] != "L01" and not sdata.get("text_rows"):
            self.add_takeaway_and_footer(slide, sdata, show_page_num=(sdata["slide_number"] != 1))
        elif sdata.get("footer_left") and not any(r.get("id") == "footer_left" for r in (sdata.get("text_rows") or [])):
            self.add_takeaway_and_footer(slide, sdata, show_page_num=(sdata["slide_number"] != 1 and sdata["layout_id"] != "L01"))
        self.add_notes(slide, sdata)

    def build_slide(self, sdata: dict):
        slide, layout_idx = self._instantiate_slide(sdata)
        if sdata.get("visuals"):
            self._build_visual_first_slide(slide, sdata, layout_idx)
            return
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

        self.add_takeaway_and_footer(slide, sdata, show_page_num=(sdata["slide_number"] != 1))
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
        self.render_visual(slide, sdata.get("primary_visual"), x, y, left_w - 0.25, h, sdata["slide_number"], sdata=sdata)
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
        ar = self._primary_visual_aspect_ratio(sdata.get("primary_visual"))
        stask = sdata.get("slide_task") or ""
        if ar is not None and ar < 0.85 and stask != "inspect_object":
            left_w = w * 0.40
            print(f"[LAYOUT ADAPT] Slide {sdata['slide_number']}: portrait image (AR={ar:.2f}) in L04 -> rebalanced left visual column to 40%.")
        elif stask == "inspect_object":
            left_w = w * 0.62
        else:
            left_w = w * 0.58
        self.render_visual(slide, sdata.get("primary_visual"), x, y, left_w - 0.20, h, sdata["slide_number"], sdata=sdata)
        rx = x + left_w + 0.35
        rw = w - left_w - 0.35
        cy = y + 0.35
        if content.get("heading"):
            self.add_textbox(slide, rx, cy, rw, 0.48, content["heading"], font_pt=self.fs["section_heading"], color_hex=self.pal["navy"], bold=True, name="copy_heading")
            cy += 0.68
        for idx, b in enumerate(content.get("bullets") or []):
            self.add_textbox(slide, rx, cy, rw, 0.56, b, font_pt=self.fs["body"], color_hex=self.pal["ink"], name=f"copy_line_{idx}")
            cy += 0.68

    def _layout_visual_kpi(self, slide, sdata, content, x, y, w, h):
        ar = self._primary_visual_aspect_ratio(sdata.get("primary_visual"))
        stask = sdata.get("slide_task") or ""
        if ar is not None and ar < 0.85 and stask != "inspect_object":
            left_w = w * 0.40
            print(f"[LAYOUT ADAPT] Slide {sdata['slide_number']}: portrait image (AR={ar:.2f}) in L05 -> rebalanced left visual column to 40%.")
        else:
            left_w = w * 0.58
        self.render_visual(slide, sdata.get("primary_visual"), x, y, left_w - 0.25, h, sdata["slide_number"], sdata=sdata)
        rx = x + left_w + 0.35
        rw = w - left_w - 0.35
        cy = y + 0.20
        kpi_val_str = str(content.get("kpi_value", ""))
        kpi_font_use = self.typo["title_font"] if re.search(r"[\u4e00-\u9fff]", kpi_val_str) else self.typo["kpi_font"]
        self.add_textbox(
            slide, rx, cy, rw, 1.05, kpi_val_str,
            font_pt=self.fs["kpi_hero"], color_hex=self.pal["terracotta"],
            bold=True, font_name=kpi_font_use, name="kpi_hero"
        )
        cy += 1.04
        if content.get("kpi_label"):
            self.add_textbox(slide, rx, cy, rw, 0.44, content["kpi_label"], font_pt=17, color_hex=self.pal["ink"], name="kpi_label")
            cy += 0.52
        for idx, line in enumerate(content.get("lines") or []):
            self.add_textbox(slide, rx, cy, rw, 0.52, line, font_pt=self.fs["body"], color_hex=self.pal["ink"], name=f"kpi_line_{idx}")
            cy += 0.56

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
        # Atomic save via temporary file so an aborted/conflicting build NEVER overwrites a prior valid PPTX
        fd, tmp_name = tempfile.mkstemp(prefix=f".{out_path.stem}_", suffix=".pptx.tmp", dir=str(out_path.parent))
        os.close(fd)
        tmp_path = Path(tmp_name)
        try:
            self.prs.save(str(tmp_path))
            os.replace(tmp_path, out_path)
        except Exception:
            if tmp_path.exists():
                tmp_path.unlink(missing_ok=True)
            raise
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
