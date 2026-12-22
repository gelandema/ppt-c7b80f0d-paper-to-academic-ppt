#!/usr/bin/env python3
"""Native editable page layouts for the paper-to-deck Skill.

The designer never paints a fake template: it uses the real slide layout, title
placeholder, theme colours/fonts, page size and inherited chrome. Added panels,
claim bands, markers, arrows and tables are ordinary editable PowerPoint objects.
"""
from __future__ import annotations

import math
from pathlib import Path

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR, MSO_SHAPE_TYPE, PP_PLACEHOLDER
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN, MSO_AUTO_SIZE
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from p2d_common import (
    fit_pt, layout_ph_map, read_theme, shape_bbox, slide_shape_bounds,
    text_height_pt, text_width_pt, tint, shade, relative_luminance,
)


class BuildError(ValueError):
    pass


def _rgb(color):
    return RGBColor(int(color[0]), int(color[1]), int(color[2]))


def _emu_to_in(value):
    return float(value) / 914400.0


def _in_emu(value):
    return int(Inches(float(value)))


def _is_title(ph):
    return "TITLE" in str(ph.placeholder_format.type).upper() and "SUB" not in str(ph.placeholder_format.type).upper()


def _is_body(ph):
    t = str(ph.placeholder_format.type).upper()
    return any(x in t for x in ("BODY", "OBJECT", "CONTENT")) and "TITLE" not in t


def _is_chrome(ph):
    """Footer/date/slide-number/header placeholders belong to the template and must survive."""
    try:
        ptype = ph.placeholder_format.type
    except Exception:
        return False
    return ptype in {PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.SLIDE_NUMBER, PP_PLACEHOLDER.DATE, PP_PLACEHOLDER.HEADER}


def _effective_geom(shape, slide):
    if getattr(shape, "width", 0) and getattr(shape, "height", 0) and shape.width > 0 and shape.height > 0 and shape.left >= 0 and shape.top >= 0:
        return (shape.left, shape.top, shape.width, shape.height)
    try:
        idx = shape.placeholder_format.idx
        for ph in slide.slide_layout.placeholders:
            if ph.placeholder_format.idx == idx and ph.width > 0 and ph.height > 0:
                return (ph.left, ph.top, ph.width, ph.height)
    except Exception:
        pass
    return None


class DeckDesigner:
    def __init__(self, prs, policy, language="en", source=None):
        self.prs = prs
        self.policy = policy or {}
        self.language = language
        self.source = source or {}
        self.theme = read_theme(prs)
        self.accent = tuple(self.theme.get("accent", (31, 78, 121)))
        self.accent2 = tuple(self.theme.get("colors", {}).get("accent2", (192, 80, 77)))
        self.ink = tuple(self.theme.get("ink", (31, 41, 55)))
        self.paper = tuple(self.theme.get("paper", (255, 255, 255)))
        self.muted = tuple(self.theme.get("muted", (90, 100, 114)))
        self.title_pt = float(self.policy.get("title_pt", 30))
        self.body_pt = float(self.policy.get("body_pt", 20))
        self.caption_pt = float(self.policy.get("caption_pt", 11))
        self.table_pt = float(self.policy.get("table_pt", 14))
        self.title_min = float(self.policy.get("title_min_pt", 26))
        self.body_min = float(self.policy.get("body_min_pt", 18))
        self.caption_min = float(self.policy.get("caption_min_pt", 9))
        self.major_latin = str(self.policy.get("title_font") or self.theme.get("major_font") or "Arial")
        self.major_ea = str(self.policy.get("title_font_ea") or self.theme.get("major_ea") or self.major_latin)
        self.minor_latin = str(self.policy.get("font_family") or self.theme.get("minor_font") or "Arial")
        self.minor_ea = str(self.policy.get("font_family_ea") or self.theme.get("minor_ea") or self.minor_latin)
        self.page_number = 0
        self.design_report = []

    # ------------------------------------------------------------------
    # primitives
    # ------------------------------------------------------------------
    def _set_run(self, run, text, pt, bold=False, color=None, italic=False, family="minor"):
        run.text = str(text or "")
        font = run.font
        font.size = Pt(float(pt))
        font.bold = bool(bold)
        font.italic = bool(italic)
        latin = self.major_latin if family == "major" else self.minor_latin
        ea = self.major_ea if family == "major" else self.minor_ea
        if latin:
            font.name = latin
        # Explicit East Asian typeface keeps CJK text in the template's family.
        rpr = run._r.get_or_add_rPr()
        for tag, face in (("a:latin", latin), ("a:ea", ea), ("a:cs", latin)):
            if not face:
                continue
            el = rpr.find(qn(tag))
            if el is None:
                el = rpr.makeelement(qn(tag), {})
                rpr.append(el)
            el.set("typeface", face)
        if color is not None:
            font.color.rgb = _rgb(color)

    def _prepare_tf(self, tf, margins=(0.04, 0.04, 0.03, 0.02), anchor=MSO_ANCHOR.TOP):
        tf.word_wrap = True
        try:
            tf.auto_size = MSO_AUTO_SIZE.NONE
        except Exception:
            pass
        tf.margin_left = Inches(margins[0])
        tf.margin_right = Inches(margins[1])
        tf.margin_top = Inches(margins[2])
        tf.margin_bottom = Inches(margins[3])
        tf.vertical_anchor = anchor

    def add_text(self, slide, text, x, y, w, h, pt, *, bold=False, color=None,
                 family="minor", align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
                 margins=(0.04, 0.04, 0.02, 0.02), name="Editable text", italic=False,
                 line_spacing=1.06, fit=True, min_pt=None):
        text = str(text or "")
        if not text.strip():
            return None
        if fit:
            min_allowed = float(min_pt if min_pt is not None else (self.title_min if family == "major" else self.body_min))
            chosen, ok = fit_pt(text, w, h, pt, min_allowed, spacing=line_spacing)
            if not ok:
                raise BuildError("text does not fit %.2fx%.2f in at >= %.1f pt: %r" % (w, h, min_allowed, text[:80]))
            pt = chosen
        tb = slide.shapes.add_textbox(_in_emu(x), _in_emu(y), _in_emu(w), _in_emu(h))
        tb.name = name
        tf = tb.text_frame
        tf.clear()
        self._prepare_tf(tf, margins=margins, anchor=anchor)
        p = tf.paragraphs[0]
        p.alignment = align
        p.space_before = Pt(0)
        p.space_after = Pt(0)
        try:
            p.line_spacing = line_spacing
        except Exception:
            pass
        run = p.add_run()
        self._set_run(run, text, pt, bold=bold, color=color, italic=italic, family=family)
        return tb

    def add_rect(self, slide, x, y, w, h, *, fill=None, line=None, line_pt=0.75,
                 rounded=False, radius=0.08, name="Editable panel", transparency=None):
        shape = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE,
            _in_emu(x), _in_emu(y), _in_emu(w), _in_emu(h))
        shape.name = name
        if rounded:
            try:
                shape.adjustments[0] = radius
            except Exception:
                pass
        if fill is None:
            shape.fill.background()
        else:
            shape.fill.solid()
            shape.fill.fore_color.rgb = _rgb(fill)
        if line is None:
            shape.line.fill.background()
        else:
            shape.line.color.rgb = _rgb(line)
            shape.line.width = Pt(line_pt)
        # No text inside geometry cards.
        if shape.has_text_frame:
            shape.text_frame.text = ""
        return shape

    def add_line(self, slide, x1, y1, x2, y2, color=None, width_pt=1.25, name="Editable rule"):
        line = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, _in_emu(x1), _in_emu(y1), _in_emu(x2), _in_emu(y2))
        line.name = name
        line.line.color.rgb = _rgb(color or self.accent)
        line.line.width = Pt(width_pt)
        return line

    def add_arrow(self, slide, x, y, w, h, color=None, name="Editable arrow"):
        shape = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, _in_emu(x), _in_emu(y), _in_emu(w), _in_emu(h))
        shape.name = name
        shape.fill.solid()
        shape.fill.fore_color.rgb = _rgb(color or self.accent)
        shape.line.fill.background()
        return shape

    def add_chip(self, slide, text, x, y, w=None, h=0.26, fill=None, color=(255, 255, 255), pt=9.0):
        text = str(text or "").strip()
        if not text:
            return None
        if w is None:
            w = max(0.55, text_width_pt(text.upper(), pt) / 72.0 + 0.20)
        self.add_rect(slide, x, y, w, h, fill=fill or self.accent, rounded=True, radius=0.28, name="Meta role chip")
        self.add_text(slide, text.upper(), x, y + 0.005, w, h - 0.01, pt, bold=True, color=color,
                      align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margins=(0.02, 0.02, 0.0, 0.0),
                      name="Meta role chip text", fit=False)
        return w

    # ------------------------------------------------------------------
    # slide chrome
    # ------------------------------------------------------------------
    def title_shape(self, slide):
        try:
            return slide.shapes.title
        except Exception:
            pass
        for shape in slide.shapes:
            if getattr(shape, "is_placeholder", False) and _is_title(shape):
                return shape
        return None

    def fill_title(self, slide, text):
        text = str(text or "").strip()
        if not text:
            raise BuildError("slide title is empty")
        shape = self.title_shape(slide)
        if shape is None:
            slide_w = _emu_to_in(self.prs.slide_width)
            shape = slide.shapes.add_textbox(Inches(0.55), Inches(0.32), Inches(slide_w - 1.1), Inches(0.92))
            shape.name = "Fallback editable title"
        geom = _effective_geom(shape, slide)
        if geom is None:
            slide_w = _emu_to_in(self.prs.slide_width)
            geom = (_in_emu(0.55), _in_emu(0.32), _in_emu(slide_w - 1.1), _in_emu(0.92))
            shape.left, shape.top, shape.width, shape.height = geom
        x, y, w, h = [_emu_to_in(v) for v in geom]
        if w < 1.0 or h < 0.30:
            w = max(w, _emu_to_in(self.prs.slide_width) - 1.1)
            h = max(h, 0.72)
            shape.left, shape.top, shape.width, shape.height = _in_emu(max(0.4, x)), _in_emu(max(0.2, y)), _in_emu(w), _in_emu(h)
        # Fit in the real placeholder box; grow within reason rather than shrink below min.
        pt, ok = fit_pt(text, w - 0.06, h - 0.04, self.title_pt, self.title_min, spacing=1.10)
        if not ok:
            needed = text_height_pt(text, max(12, (w - 0.06) * 72), self.title_min, 1.10) / 72.0 + 0.08
            max_h = 1.45
            if needed <= max_h and y + needed < _emu_to_in(self.prs.slide_height) * 0.40:
                h = max(h, needed)
                shape.height = _in_emu(h)
                pt, ok = fit_pt(text, w - 0.06, h - 0.04, self.title_pt, self.title_min, spacing=1.10)
        if not ok:
            raise BuildError("title does not fit in its real placeholder at >= %.1f pt: %r" % (self.title_min, text[:90]))
        tf = shape.text_frame
        tf.clear()
        self._prepare_tf(tf, margins=(0.03, 0.03, 0.01, 0.01), anchor=MSO_ANCHOR.MIDDLE)
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        try:
            p.line_spacing = 1.04
        except Exception:
            pass
        run = p.add_run()
        self._set_run(run, text, pt, bold=True, color=None, family="major")
        shape.name = shape.name if shape.name else "Editable title"
        return {"x": x, "y": y, "w": w, "h": h, "bottom": y + h, "pt": pt}

    def subtitle_shape(self, slide):
        for shape in slide.shapes:
            if not getattr(shape, "is_placeholder", False):
                continue
            t = str(shape.placeholder_format.type).upper()
            if "SUBTITLE" in t or ("BODY" in t and not _is_title(shape)):
                return shape
        return None

    def fill_subtitle(self, slide, text, *, title_bottom=None, pt=19.0, color=None, min_pt=None):
        text = str(text or "").strip()
        if not text:
            return None
        shape = self.subtitle_shape(slide)
        if shape is not None and shape.placeholder_format.type is not None:
            geom = _effective_geom(shape, slide)
            if geom is None:
                geom = None
        else:
            shape, geom = None, None
        if shape is not None and geom is not None:
            x, y, w, h = [_emu_to_in(v) for v in geom]
            if h < 0.32:
                h = 0.52
        else:
            x = 0.62
            y = (title_bottom + 0.18) if title_bottom is not None else 1.55
            w = _emu_to_in(self.prs.slide_width) - 1.24
            h = 0.62
            shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
            shape.name = "Editable subtitle"
        chosen, ok = fit_pt(text, w - 0.06, h - 0.02, pt, min(float(min_pt or self.body_min), pt), spacing=1.12)
        if not ok:
            # Subtitle can use two lines if the real box is tall enough; otherwise fail visibly.
            raise BuildError("subtitle does not fit in its box: %r" % text[:90])
        tf = shape.text_frame
        tf.clear()
        self._prepare_tf(tf, margins=(0.03, 0.03, 0.01, 0.01), anchor=MSO_ANCHOR.MIDDLE)
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        run = p.add_run()
        self._set_run(run, text, chosen, bold=False, color=color, family="minor")
        return {"x": x, "y": y, "w": w, "h": h, "pt": chosen}

    def _remove_body_placeholder(self, slide):
        geom = None
        for shape in list(slide.shapes):
            if getattr(shape, "is_placeholder", False) and not _is_title(shape) and not _is_chrome(shape):
                shape_geom = _effective_geom(shape, slide)
                if _is_body(shape) and geom is None and shape_geom:
                    geom = shape_geom
                el = shape.element
                el.getparent().remove(el)
        return [_emu_to_in(v) for v in geom] if geom else None

    def _clear_unused_placeholders(self, slide):
        for shape in list(slide.shapes):
            if not getattr(shape, "is_placeholder", False):
                continue
            if _is_title(shape) or _is_chrome(shape):
                continue
            if getattr(shape, "has_text_frame", False):
                shape.text_frame.clear()
            el = shape.element
            el.getparent().remove(el)

    def _content_box(self, slide, title_bottom):
        slide_w, slide_h = _emu_to_in(self.prs.slide_width), _emu_to_in(self.prs.slide_height)
        body_geom = self._remove_body_placeholder(slide)
        if body_geom:
            left, top, width, height = body_geom
        else:
            left, top, width, height = slide_shape_bounds(slide, self.prs)
            left, top, width, height = _emu_to_in(left), _emu_to_in(top), _emu_to_in(width), _emu_to_in(height)
        margin = min(slide_w, slide_h) * 0.045
        left = max(margin, left)
        top = max(top, title_bottom + slide_h * 0.025)
        right = min(slide_w - margin, left + width)
        bottom = min(slide_h - max(0.46, slide_h * 0.055), top + height)
        if right - left < slide_w * 0.5:
            left, right = margin, slide_w - margin
        if bottom - top < slide_h * 0.25:
            top = title_bottom + slide_h * 0.035
            bottom = slide_h - max(0.46, slide_h * 0.055)
        return (left, top, right - left, bottom - top)

    def _source_label(self, slide, x, y, w, text):
        text = str(text or "").strip()
        if not text:
            return None
        # One line; reduce only to caption minimum, then ellipsize with a clickable note in speaker notes.
        pt = self.caption_pt
        while pt >= self.caption_min and text_width_pt(text, pt) > (w - 0.12) * 72:
            pt -= 0.5
        if text_width_pt(text, pt) > (w - 0.12) * 72:
            while len(text) > 12 and text_width_pt(text + "…", pt) > (w - 0.12) * 72:
                text = text[:-1].rstrip(" ·;,")
            text += "…"
        self.add_text(slide, text, x, y, w, 0.23, pt, color=self.muted, family="minor",
                      anchor=MSO_ANCHOR.MIDDLE, margins=(0.02, 0.02, 0.0, 0.0),
                      name="Meta source locator", fit=False)

    def _role_chip_and_claim(self, slide, spec, box):
        x, y, w, h = box
        role = str(spec.get("role") or "").lower()
        title = str(spec.get("title") or "")
        claim = str(spec.get("claim") or "").strip()
        duplicate = not claim or claim.rstrip(" .。") == title.rstrip(" .。") or (
            len(claim) > 20 and claim.rstrip(" .。") in title)
        if duplicate and not role:
            return y, h
        # Role chip always gives the page a visual entry point.
        chip_w = None
        if role:
            chip_text = {
                "problem": "PROBLEM", "method": "METHOD", "results": "RESULT",
                "discussion": "DISCUSSION", "limitations": "LIMITATION",
                "conclusion": "CONCLUSION", "overview": "OVERVIEW",
                "section": "SECTION", "title": "TITLE",
            }.get(role, role.upper()[:16].replace("_", " "))
            chip_w = max(0.62, text_width_pt(chip_text, 9.0) / 72.0 + 0.22)
        if duplicate:
            if chip_w:
                self.add_chip(slide, chip_text, x, y, w=chip_w, h=0.24)
                y += 0.34
                h -= 0.34
            return y, h
        # Claim band: accent bar + light panel + bold claim. Visible, editable, not a title repeat.
        chip_w = chip_w or 0.0
        pad = 0.20
        text_x = x + pad + (chip_w + 0.14 if chip_w else 0.0)
        text_w = w - (text_x - x) - 0.18
        chosen, ok = fit_pt(claim, text_w - 0.05, 0.78, min(19.0, self.body_pt), self.body_min, spacing=1.12)
        if not ok:
            raise BuildError("page claim does not fit in a two-line band at >= %.1f pt: %r" % (self.body_min, claim[:90]))
        lines = max(1, int(math.ceil(text_height_pt(claim, max(12, (text_w - 0.05) * 72), chosen, 1.12) / (chosen * 1.12))))
        band_h = min(1.12, max(0.54, lines * chosen * 1.12 / 72.0 + 0.24))
        self.add_rect(slide, x, y, w, band_h, fill=tint(self.accent, 0.90), rounded=True, radius=0.06,
                      name="Editable claim band")
        self.add_rect(slide, x, y + 0.05, 0.065, band_h - 0.10, fill=self.accent, rounded=True, radius=0.2,
                      name="Editable claim accent")
        if chip_w:
            self.add_chip(slide, chip_text, x + pad, y + (band_h - 0.25) / 2.0, w=chip_w, h=0.25)
        self.add_text(slide, claim, text_x, y + 0.04, text_w, band_h - 0.08, chosen,
                      bold=True, color=self.ink, family="minor", anchor=MSO_ANCHOR.MIDDLE,
                      margins=(0.02, 0.02, 0.0, 0.0), name="Editable page claim", fit=False)
        return y + band_h + 0.20, h - band_h - 0.20

    # ------------------------------------------------------------------
    # content renderers
    # ------------------------------------------------------------------
    def _bullets(self, slide, bullets, x, y, w, h, *, marker="dot", max_pt=None, min_pt=None):
        bullets = [str(b).strip() for b in (bullets or []) if str(b).strip()]
        if not bullets:
            return []
        max_pt = float(max_pt or self.body_pt)
        min_pt = float(min_pt or self.body_min)
        n = len(bullets)
        gap = min(0.20, max(0.08, h * 0.03))
        # Find one common size for visual consistency.
        chosen = max_pt
        while chosen >= min_pt - 1e-6:
            row_h = (h - gap * (n - 1)) / n
            ok_all = True
            for text in bullets:
                box_w = w - 0.42
                if text_height_pt(text, max(12, (box_w - 0.04) * 72), chosen, 1.15) > max(12, (row_h - 0.04) * 72):
                    ok_all = False
                    break
            if ok_all:
                break
            chosen -= 0.5
        if chosen < min_pt - 1e-6:
            raise BuildError("bullet block does not fit at >= %.1f pt: %r" % (min_pt, bullets[0][:90]))
        row_h = (h - gap * (n - 1)) / n
        positions = []
        for i, text in enumerate(bullets):
            top = y + i * (row_h + gap)
            if marker == "number":
                self.add_text(slide, "%02d" % (i + 1), x, top + 0.02, 0.42, 0.34, 14.0, bold=True,
                              color=self.accent, align=PP_ALIGN.LEFT, margins=(0.0, 0.0, 0.0, 0.0),
                              name="Meta bullet number", fit=False)
                tx = x + 0.48
            else:
                # Accent marker, not a font-dependent bullet glyph.
                dot = 0.075 if n > 1 else 0.09
                self.add_rect(slide, x + 0.03, top + 0.22, dot, dot, fill=self.accent, rounded=True,
                              radius=0.5, name="Editable bullet marker")
                tx = x + 0.24
            self.add_text(slide, text, tx, top, w - (tx - x), row_h, chosen, color=self.ink,
                          family="minor", anchor=MSO_ANCHOR.MIDDLE, margins=(0.01, 0.01, 0.0, 0.0),
                          name="Editable bullet text", fit=False)
            positions.append({"y": top, "h": row_h, "pt": chosen})
        return positions

    def render_bullets(self, slide, spec, box):
        x, y, w, h = box
        bullets = spec.get("bullets") or []
        if not bullets:
            raise BuildError("bullets layout needs at least one bullet")
        # Optional metrics strip on a bullet page.
        metrics = spec.get("metrics") or []
        if metrics:
            used_h, h = self._metrics_strip(slide, metrics, x, y, w, h)
            y += used_h
        if len(bullets) >= 4:
            # Two-column card deck prevents an undifferentiated long list.
            self.add_rect(slide, x, y, w, h, fill=self.paper, line=tint(self.accent, 0.72), rounded=True,
                          radius=0.05, name="Editable bullet deck panel")
            pad = 0.22
            cols, rows = 2, int(math.ceil(len(bullets) / 2.0))
            gap = 0.18
            cell_w = (w - 2 * pad - gap) / cols
            cell_h = (h - 2 * pad - gap * (rows - 1)) / rows
            for i, text in enumerate(bullets):
                c, r = i // rows, i % rows
                cx = x + pad + c * (cell_w + gap)
                cy = y + pad + r * (cell_h + gap)
                self.add_rect(slide, cx, cy, cell_w, cell_h, fill=tint(self.accent, 0.94),
                              line=tint(self.accent, 0.78), rounded=True, radius=0.08, name="Editable bullet card")
                self.add_text(slide, "%02d" % (i + 1), cx + 0.14, cy + 0.10, 0.45, 0.28, 12.0, bold=True,
                              color=self.accent, margins=(0, 0, 0, 0), name="Meta bullet number", fit=False)
                self.add_text(slide, text, cx + 0.14, cy + 0.43, cell_w - 0.28, cell_h - 0.53,
                              min(self.body_pt, 19.0), color=self.ink, family="minor",
                              anchor=MSO_ANCHOR.MIDDLE, margins=(0.01, 0.01, 0.0, 0.0),
                              name="Editable bullet text", fit=True, min_pt=self.body_min)
            return
        self.add_rect(slide, x, y, w, h, fill=self.paper, line=tint(self.accent, 0.74), rounded=True,
                      radius=0.05, name="Editable bullet panel")
        self.add_rect(slide, x + 0.0, y + 0.14, 0.055, h - 0.28, fill=self.accent, rounded=True,
                      radius=0.2, name="Editable panel accent")
        pad_x = 0.34
        self._bullets(slide, bullets, x + pad_x, y + 0.20, w - 2 * pad_x, h - 0.40,
                      marker="dot", max_pt=min(24.0, self.body_pt + 2.0), min_pt=self.body_min)

    def _metrics_strip(self, slide, metrics, x, y, w, h, *, compact=False):
        items = []
        for item in metrics:
            if isinstance(item, dict):
                items.append((str(item.get("value", "")).strip(), str(item.get("label", "")).strip()))
            elif isinstance(item, (list, tuple)) and len(item) >= 2:
                items.append((str(item[0]).strip(), str(item[1]).strip()))
            else:
                items.append((str(item).strip(), ""))
        items = [it for it in items if it[0]]
        if not items:
            return 0.0, h
        n = min(4, len(items))
        items = items[:n]
        strip_h = min(1.55 if compact else 1.90, max(1.12, h * (0.32 if compact else 0.38)))
        gap = 0.16
        card_w = (w - gap * (n - 1)) / n
        for i, (value, label) in enumerate(items):
            cx = x + i * (card_w + gap)
            self.add_rect(slide, cx, y, card_w, strip_h, fill=self.paper, line=tint(self.accent, 0.66),
                          rounded=True, radius=0.07, name="Editable metric card")
            self.add_rect(slide, cx + 0.14, y + 0.15, 0.36, 0.055, fill=self.accent, rounded=True,
                          radius=0.3, name="Editable metric accent")
            # Value: largest size that fits; it carries the page's quantitative evidence.
            v_pt = 34.0 if len(value) <= 8 else (28.0 if len(value) <= 16 else 22.0)
            chosen, ok = fit_pt(value, card_w - 0.28, min(0.66, strip_h * 0.44), v_pt, 20.0, spacing=1.0)
            if not ok:
                raise BuildError("metric value does not fit: %r" % value)
            self.add_text(slide, value, cx + 0.13, y + 0.27, card_w - 0.26, min(0.66, strip_h * 0.44),
                          chosen, bold=True, color=self.accent, family="major",
                          anchor=MSO_ANCHOR.MIDDLE, margins=(0.0, 0.0, 0.0, 0.0),
                          name="Editable metric value", fit=False)
            if label:
                label_pt, ok = fit_pt(label, card_w - 0.28, strip_h - 1.02, 14.0, 10.5, spacing=1.12)
                if not ok:
                    raise BuildError("metric label does not fit: %r" % label)
                self.add_text(slide, label, cx + 0.13, y + 0.98, card_w - 0.26, strip_h - 1.08, label_pt,
                              color=self.muted, family="minor", anchor=MSO_ANCHOR.TOP,
                              margins=(0.0, 0.0, 0.0, 0.0), name="Meta metric label", fit=False)
        return strip_h + 0.20, h - strip_h - 0.20

    def render_metrics(self, slide, spec, box):
        x, y, w, h = box
        metrics = spec.get("metrics") or []
        used_h, remaining = self._metrics_strip(slide, metrics, x, y, w, h, compact=False)
        y += used_h
        bullets = spec.get("bullets") or []
        if bullets and remaining > 0.6:
            self.add_rect(slide, x, y, w, remaining, fill=self.paper, line=tint(self.accent, 0.74),
                          rounded=True, radius=0.05, name="Editable interpretation panel")
            self._bullets(slide, bullets[:3], x + 0.30, y + 0.18, w - 0.60, remaining - 0.36,
                          marker="dot", max_pt=min(22.0, self.body_pt + 1.0), min_pt=self.body_min)

    def render_pipeline(self, slide, spec, box):
        x, y, w, h = box
        steps = spec.get("steps") or []
        norm_steps = []
        for item in steps:
            if isinstance(item, dict):
                norm_steps.append((str(item.get("title", item.get("label", ""))).strip(),
                                   str(item.get("detail", item.get("text", ""))).strip()))
            else:
                norm_steps.append((str(item).strip(), ""))
        norm_steps = [s for s in norm_steps if s[0]]
        if len(norm_steps) < 2 or len(norm_steps) > 5:
            raise BuildError("pipeline needs 2-5 steps")
        n = len(norm_steps)
        has_bullets = bool(spec.get("bullets"))
        flow_h = min(2.55, max(1.55, h * (0.62 if has_bullets else 0.85)))
        gap = 0.28
        step_w = (w - gap * (n - 1)) / n
        colors = [self.accent, shade(self.accent, 0.14), shade(self.accent, 0.25), shade(self.accent, 0.36), shade(self.accent, 0.45)]
        for i, (title, detail) in enumerate(norm_steps):
            sx = x + i * (step_w + gap)
            self.add_rect(slide, sx, y, step_w, flow_h, fill=self.paper, line=tint(self.accent, 0.70),
                          rounded=True, radius=0.07, name="Editable pipeline step")
            # number disc
            disc = 0.42
            self.add_rect(slide, sx + 0.16, y + 0.16, disc, disc, fill=colors[i % len(colors)], rounded=True,
                          radius=0.5, name="Editable pipeline number disc")
            self.add_text(slide, str(i + 1), sx + 0.16, y + 0.17, disc, disc - 0.02, 16.0, bold=True,
                          color=(255, 255, 255), align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
                          margins=(0, 0, 0, 0), name="Meta pipeline number", fit=False)
            title_h = min(flow_h - 0.72, 0.82)
            self.add_text(slide, title, sx + 0.14, y + 0.68, step_w - 0.28, title_h, 18.0, bold=True,
                          color=self.ink, family="minor", anchor=MSO_ANCHOR.TOP,
                          margins=(0.01, 0.01, 0.0, 0.0), name="Editable pipeline title",
                          fit=True, min_pt=self.body_min)
            if detail:
                d_top = y + 0.68 + title_h + 0.02
                d_h = flow_h - (d_top - y) - 0.12
                if d_h < 0.24:
                    raise BuildError("pipeline detail has no room on step %d" % (i + 1))
                self.add_text(slide, detail, sx + 0.14, d_top, step_w - 0.28, d_h, 14.0,
                              color=self.muted, family="minor", anchor=MSO_ANCHOR.TOP,
                              margins=(0.01, 0.01, 0.0, 0.0), name="Meta pipeline detail",
                              fit=True, min_pt=self.caption_min)
            if i < n - 1:
                self.add_arrow(slide, sx + step_w + 0.03, y + flow_h / 2.0 - 0.11, gap - 0.06, 0.22,
                               color=tint(self.accent, 0.15), name="Editable pipeline arrow")
        if has_bullets:
            by = y + flow_h + 0.20
            bh = h - flow_h - 0.20
            if bh < 0.55:
                raise BuildError("pipeline bullets have no room")
            self._bullets(slide, spec.get("bullets")[:3], x + 0.12, by, w - 0.24, bh,
                          marker="dot", max_pt=20.0, min_pt=self.body_min)

    def render_compare(self, slide, spec, box):
        x, y, w, h = box
        compare = spec.get("compare")
        if not isinstance(compare, dict):
            raise BuildError("compare layout needs a compare object with left/right")
        left, right = compare.get("left"), compare.get("right")
        if not isinstance(left, dict) or not isinstance(right, dict):
            raise BuildError("compare.left and compare.right must be objects")
        bullets = spec.get("bullets") or []
        used_bottom = 0.0
        if bullets:
            used_bottom = min(1.35, max(0.65, h * 0.25))
        gap = 0.22
        col_w = (w - gap) / 2.0
        col_h = h - used_bottom - (0.16 if used_bottom else 0.0)
        tones = [(tint(self.accent, 0.85), self.accent), (tint(self.accent2, 0.85), self.accent2)]
        for i, (col, (fill, accent)) in enumerate(zip((left, right), tones)):
            cx = x + i * (col_w + gap)
            self.add_rect(slide, cx, y, col_w, col_h, fill=self.paper, line=tint(accent, 0.66),
                          rounded=True, radius=0.06, name="Editable comparison panel")
            self.add_rect(slide, cx, y, col_w, 0.56, fill=tint(accent, 0.80), rounded=True, radius=0.12,
                          name="Editable comparison header")
            head = str(col.get("heading", col.get("title", "Option %d" % (i + 1)))).strip()
            self.add_text(slide, head, cx + 0.18, y + 0.05, col_w - 0.36, 0.46, 18.0, bold=True,
                          color=accent, family="minor", anchor=MSO_ANCHOR.MIDDLE,
                          margins=(0.02, 0.02, 0.0, 0.0), name="Editable comparison heading",
                          fit=True, min_pt=self.body_min)
            items = col.get("items") or col.get("bullets") or []
            items = [str(x).strip() for x in items if str(x).strip()]
            if not items:
                raise BuildError("comparison column needs items")
            self._bullets(slide, items[:4], cx + 0.18, y + 0.72, col_w - 0.36, col_h - 0.88,
                          marker="dot", max_pt=19.0, min_pt=self.body_min)
        if bullets:
            by = y + col_h + 0.16
            self.add_rect(slide, x, by, w, used_bottom, fill=tint(self.accent, 0.94),
                          line=tint(self.accent, 0.76), rounded=True, radius=0.06,
                          name="Editable comparison takeaway")
            self._bullets(slide, bullets[:2], x + 0.24, by + 0.10, w - 0.48, used_bottom - 0.20,
                          marker="dot", max_pt=19.0, min_pt=self.body_min)

    def render_table(self, slide, spec, box):
        x, y, w, h = box
        table_spec = spec.get("table")
        if not isinstance(table_spec, dict):
            raise BuildError("table layout needs table.headers and table.rows")
        headers = [str(x).strip() for x in (table_spec.get("headers") or [])]
        rows = [[str(c).strip() for c in row] for row in (table_spec.get("rows") or []) if isinstance(row, list)]
        if not headers or not rows:
            raise BuildError("native table needs non-empty headers and rows")
        ncols = len(headers)
        if any(len(r) != ncols for r in rows):
            raise BuildError("table rows have inconsistent column counts")
        nrows = len(rows) + 1
        if ncols > 6 or nrows > 8:
            raise BuildError("native table is too large (%dx%d); use a source clip or split the page" % (ncols, nrows))
        # Reserve a caption/locator line and optional takeaway bullets.
        bullets = spec.get("bullets") or []
        bottom_h = 0.0
        if bullets:
            bottom_h = min(1.15, max(0.55, h * 0.22))
        top = y
        table_h = h - bottom_h - (0.16 if bottom_h else 0.0)
        shape = slide.shapes.add_table(nrows, ncols, _in_emu(x), _in_emu(top), _in_emu(w), _in_emu(table_h))
        shape.name = "Editable source table"
        table = shape.table
        # Equal widths unless explicit relative widths are supplied.
        widths = table_spec.get("col_widths") or [1.0] * ncols
        if len(widths) == ncols:
            total = sum(float(v) for v in widths) or 1.0
            for ci, value in enumerate(widths):
                table.columns[ci].width = int(w * float(value) / total * 914400)
        # Set a generic base row height; python-pptx table layout can expand, so we estimate explicitly.
        base_row_pt = max(24.0, (table_h * 72.0) / nrows)
        needed_rows = []
        for ri in range(nrows):
            vals = headers if ri == 0 else rows[ri - 1]
            max_need = base_row_pt
            for ci, val in enumerate(vals):
                cell_w_in = _emu_to_in(table.columns[ci].width) - 0.12
                # table_pt is allowed to reach table_pt; test header bold wrap.
                pt = self.table_pt if ri else min(18.0, self.table_pt + 1.0)
                lines = max(1, int(math.ceil(text_height_pt(val, max(12, cell_w_in * 72), pt, 1.10) / (pt * 1.10))))
                max_need = max(max_need, lines * pt * 1.10 + 8.0)
            needed_rows.append(max_need)
        if sum(needed_rows) > table_h * 72.0 + 1.0:
            raise BuildError("native table content needs %.1f pt row height but only %.1f pt is available; reduce rows or use a source clip" % (sum(needed_rows), table_h * 72.0))
        for ri in range(nrows):
            table.rows[ri].height = int(sum(needed_rows[:ri + 1]) - sum(needed_rows[:ri]))
        # Actually distribute available height proportionally to row needs.
        if sum(needed_rows) > 0:
            scale = (table_h * 914400) / (sum(needed_rows) / 72.0 * 914400) if sum(needed_rows) else 1.0
            if scale > 1.0:
                for ri in range(nrows):
                    table.rows[ri].height = int(table_h * 914400 * needed_rows[ri] / sum(needed_rows))
        for ri in range(nrows):
            for ci in range(ncols):
                cell = table.cell(ri, ci)
                cell.text = headers[ci] if ri == 0 else rows[ri - 1][ci]
                cell.margin_left = Inches(0.06)
                cell.margin_right = Inches(0.06)
                cell.margin_top = Inches(0.035)
                cell.margin_bottom = Inches(0.035)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                cell.fill.solid()
                if ri == 0:
                    cell.fill.fore_color.rgb = _rgb(self.accent)
                elif ri % 2 == 0:
                    cell.fill.fore_color.rgb = _rgb(tint(self.accent, 0.94))
                else:
                    cell.fill.fore_color.rgb = _rgb((255, 255, 255))
                tf = cell.text_frame
                tf.word_wrap = True
                for p in tf.paragraphs:
                    p.alignment = PP_ALIGN.LEFT if ci else PP_ALIGN.LEFT
                    for run in p.runs:
                        self._set_run(run, run.text, self.table_pt + (0.5 if ri == 0 else 0.0),
                                      bold=(ri == 0), color=(255, 255, 255) if ri == 0 else self.ink,
                                      family="minor")
        if bullets:
            by = top + table_h + 0.16
            self._bullets(slide, bullets[:2], x, by, w, bottom_h, marker="dot",
                          max_pt=19.0, min_pt=self.body_min)

    def render_figure(self, slide, spec, box, assets):
        x, y, w, h = box
        bullets = spec.get("bullets") or []
        # Aspect ratios determine side-vs-top composition.
        aspects = []
        for asset in assets:
            try:
                aspects.append(float(asset.get("pixel_width", 1)) / max(1.0, float(asset.get("pixel_height", 1))))
            except Exception:
                aspects.append(1.0)
        wide = bool(aspects) and max(aspects) >= 1.62
        top_layout = wide or str(spec.get("figure_position", "")).lower() in {"top", "above", "full"}
        if not bullets:
            top_layout = False
        gap = 0.20
        if top_layout:
            vis_h = max(1.55, (h - gap) * (0.62 if bullets else 1.0))
            text_h = h - vis_h - gap
            if text_h < 0.55:
                vis_h = h - gap - 0.72
                text_h = 0.72
            vis_box = (x, y, w, vis_h)
            text_box = (x, y + vis_h + gap, w, text_h)
            self._figure_panel(slide, vis_box, assets, columns=True)
        else:
            text_w = min(w * 0.40, 4.6) if bullets else 0.0
            vis_w = w - text_w - (gap if bullets else 0.0)
            if vis_w < 2.2 and bullets:
                # Too narrow: put figure on top instead.
                vis_h = max(1.45, h * 0.58)
                text_h = h - vis_h - gap
                self._figure_panel(slide, (x, y, w, vis_h), assets, columns=True)
                self.add_rect(slide, x, y + vis_h + gap, w, text_h, fill=self.paper,
                              line=tint(self.accent, 0.74), rounded=True, radius=0.05,
                              name="Editable interpretation panel")
                self._bullets(slide, bullets[:3], x + 0.26, y + vis_h + gap + 0.14, w - 0.52,
                              text_h - 0.28, marker="dot", max_pt=19.0, min_pt=self.body_min)
                return
            image_side = str(spec.get("image_side", "right")).lower()
            if image_side == "left":
                vis_box = (x, y, vis_w, h)
                text_box = (x + vis_w + gap, y, text_w, h)
            else:
                text_box = (x, y, text_w, h)
                vis_box = (x + text_w + gap, y, vis_w, h)
            self._figure_panel(slide, vis_box, assets, columns=False)
        if bullets:
            tx, ty, tw, th = text_box
            self.add_rect(slide, tx, ty, tw, th, fill=self.paper, line=tint(self.accent, 0.74),
                          rounded=True, radius=0.05, name="Editable interpretation panel")
            self._bullets(slide, bullets[:3], tx + 0.22, ty + 0.14, tw - 0.44, th - 0.28,
                          marker="dot", max_pt=min(21.0, self.body_pt + 1.0), min_pt=self.body_min)

    def _figure_panel(self, slide, box, assets, columns=False):
        x, y, w, h = box
        self.add_rect(slide, x, y, w, h, fill=self.paper, line=tint(self.accent, 0.76),
                      rounded=True, radius=0.05, name="Editable figure panel")
        n = len(assets)
        if n < 1:
            raise BuildError("figure layout needs at least one validated asset")
        gap = 0.14
        label_h = 0.25
        if columns and n > 1:
            slot_w = (w - 0.24 - gap * (n - 1)) / n
            for i, asset in enumerate(assets):
                ax = x + 0.12 + i * (slot_w + gap)
                ay = y + 0.12
                ah = h - 0.24 - label_h
                self._place_picture(slide, asset, ax, ay, slot_w, ah, label_y=ay + ah + 0.02, label_w=slot_w)
        else:
            slot_h = (h - 0.24 - gap * (n - 1)) / n
            for i, asset in enumerate(assets):
                ay = y + 0.12 + i * (slot_h + gap)
                ah = slot_h - label_h
                if ah < 0.75:
                    raise BuildError("figure slots are too short for %d assets" % n)
                self._place_picture(slide, asset, x + 0.12, ay, w - 0.24, ah,
                                    label_y=ay + ah + 0.02, label_w=w - 0.24)

    def _place_picture(self, slide, asset, x, y, w, h, label_y, label_w):
        path = asset.get("image_path")
        if not path or not Path(path).is_file():
            raise BuildError("source figure image is missing for slide asset")
        pw, ph = asset.get("pixel_width"), asset.get("pixel_height")
        if not pw or not ph:
            from PIL import Image
            with Image.open(path) as im:
                pw, ph = im.size
        ratio = float(pw) / float(ph) if ph else 1.0
        iw, ih = w, w / ratio
        if ih > h:
            ih, iw = h, h * ratio
        px = x + (w - iw) / 2.0
        py = y + (h - ih) / 2.0
        pic = slide.shapes.add_picture(str(path), _in_emu(px), _in_emu(py), width=_in_emu(iw), height=_in_emu(ih))
        pic.name = "Source clip: " + str(asset.get("label") or "paper visual")
        # subtle frame
        try:
            pic.line.color.rgb = _rgb(tint(self.accent, 0.65))
            pic.line.width = Pt(0.75)
        except Exception:
            pass
        label = asset.get("label") or "Source visual"
        page = asset.get("page")
        kind = asset.get("kind") or "source visual"
        text = "%s%s · PDF p. %s" % (label, " · " + kind.replace("_", " ") if kind else "", page)
        self.add_text(slide, text, x, label_y, label_w, 0.23, self.caption_pt, color=self.muted,
                      family="minor", align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
                      margins=(0.02, 0.02, 0.0, 0.0), name="Meta source figure label", fit=False)

    # ------------------------------------------------------------------
    # page entry points
    # ------------------------------------------------------------------
    def render_cover(self, slide, spec):
        title_info = self.fill_title(slide, spec.get("title"))
        subtitle = spec.get("subtitle") or spec.get("claim") or ""
        if subtitle and subtitle.rstrip(" .。") == str(spec.get("title", "")).rstrip(" .。"):
            subtitle = ""
        subtitle_info = self.fill_subtitle(slide, subtitle, title_bottom=title_info["bottom"], pt=20.0) if subtitle else None
        if not subtitle:
            self._clear_unused_placeholders(slide)
        # A clean accent rule anchors the cover to the same visual system as content pages.
        slide_w, slide_h = _emu_to_in(self.prs.slide_width), _emu_to_in(self.prs.slide_height)
        line_y = (subtitle_info["y"] + subtitle_info["h"] + 0.22) if subtitle_info else (title_info["bottom"] + 0.22)
        if line_y < slide_h - 0.8:
            self.add_rect(slide, max(0.62, title_info["x"]), line_y, min(2.4, slide_w * 0.22), 0.075,
                          fill=self.accent, rounded=True, radius=0.2, name="Editable cover accent")
        # Source provenance as a quiet footnote, never a placeholder answer.
        self._source_label(slide, max(0.62, title_info["x"]), slide_h - 0.50, min(7.5, slide_w - 1.2),
                           "Source: original paper · evidence trace in speaker notes")
        self._set_notes(slide, spec)

    def render_section(self, slide, spec):
        slide_w, slide_h = _emu_to_in(self.prs.slide_width), _emu_to_in(self.prs.slide_height)
        number = str(spec.get("section_number") or self.page_number).strip()
        # Large, quiet section number as an editable design element.
        self.add_text(slide, number.zfill(2), 0.55, slide_h * 0.22, 1.8, 1.5, 72.0, bold=True,
                      color=tint(self.accent, 0.55), family="major", anchor=MSO_ANCHOR.MIDDLE,
                      margins=(0, 0, 0, 0), name="Editable section number", fit=False)
        title_info = self.fill_title(slide, spec.get("title"))
        subtitle = spec.get("claim") or spec.get("subtitle") or ""
        if subtitle and subtitle.rstrip(" .。") != str(spec.get("title", "")).rstrip(" .。"):
            self.fill_subtitle(slide, subtitle, title_bottom=title_info["bottom"], pt=19.0)
        else:
            self._clear_unused_placeholders(slide)
        self.add_rect(slide, 2.6, slide_h * 0.35, 0.08, slide_h * 0.30, fill=self.accent, rounded=True,
                      radius=0.2, name="Editable section accent")
        self._set_notes(slide, spec)

    def render_content(self, slide, spec, assets=None):
        assets = assets or []
        title_info = self.fill_title(slide, spec.get("title"))
        box = self._content_box(slide, title_info["bottom"])
        x, y, w, h = box
        # Build source locator string from evidence before laying out.
        evidence = spec.get("evidence") or []
        refs = []
        for ev in evidence:
            if not isinstance(ev, dict):
                continue
            page = ev.get("page")
            label = ev.get("figure") or ev.get("table") or ev.get("section") or ev.get("kind")
            refs.append("p. %s%s" % (page, " · " + str(label) if label else ""))
        refs = list(dict.fromkeys(refs))
        source_text = "Source: " + (" · ".join(refs[:3]) + (" +%d" % (len(refs) - 3) if len(refs) > 3 else "")) if refs else "Source: see evidence map"
        # Source locator is attached at the bottom of the content area, outside the body panel.
        footer_y = min(_emu_to_in(self.prs.slide_height) - 0.46, y + h + 0.06)
        label_w = min(w * 0.88, 8.5)
        self._source_label(slide, x, footer_y, label_w, source_text)
        # Leave breathing room above the source locator.
        h = max(0.4, h - 0.18)
        y, h = self._role_chip_and_claim(slide, spec, (x, y, w, h))
        if h < 0.6:
            raise BuildError("content area became too small after title/claim band on slide %d" % self.page_number)
        layout = str(spec.get("layout") or "").lower()
        bullets = spec.get("bullets") or []
        if layout in {"cover", "section"}:
            return
        if assets:
            self.render_figure(slide, spec, (x, y, w, h), assets)
        elif layout in {"metrics", "stats", "numbers"} or spec.get("metrics"):
            self.render_metrics(slide, spec, (x, y, w, h))
        elif layout in {"pipeline", "process", "workflow", "steps"} or spec.get("steps"):
            self.render_pipeline(slide, spec, (x, y, w, h))
        elif layout in {"compare", "comparison", "two-column"} or spec.get("compare"):
            self.render_compare(slide, spec, (x, y, w, h))
        elif layout in {"table", "native-table"} or spec.get("table"):
            self.render_table(slide, spec, (x, y, w, h))
        elif bullets:
            self.render_bullets(slide, spec, (x, y, w, h))
        else:
            # An empty content page is a defect, not a design choice.
            raise BuildError("content slide %d has no bullets, visual, table, metrics, steps or compare block" % self.page_number)
        self._set_notes(slide, spec)

    def _set_notes(self, slide, spec):
        from p2d_common import notes_to_text
        text = notes_to_text(spec.get("notes"))
        if not text.strip():
            raise BuildError("slide %d has no presenter notes" % self.page_number)
        notes_tf = slide.notes_slide.notes_text_frame
        notes_tf.text = text
