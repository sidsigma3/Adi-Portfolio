#!/usr/bin/env python3
"""Export aditya-portfolio-index.html as an editable 16:9 PPTX deck.

Footer-rail + cursor-flow discipline per skills/pptx-html-fidelity-audit:
  CONTENT_MAX_Y = 6.70"  FOOTER_TOP = 6.85"
Hero slide uses budget centering. Italic on Latin runs only. Explicit
<a:latin> + <a:ea> typeface slots so the deck doesn't fall back to
Microsoft JhengHei on Chinese-locale Windows.
"""
from __future__ import annotations

from pathlib import Path
from copy import deepcopy
from lxml import etree

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

# ---------------------------------------------------------------- canvas
CANVAS_W = Inches(13.333)
CANVAS_H = Inches(7.5)
MARGIN_X = Inches(0.6)
MARGIN_TOP = Inches(0.55)
CONTENT_LEFT = MARGIN_X
CONTENT_RIGHT = CANVAS_W - MARGIN_X
CONTENT_W = CONTENT_RIGHT - CONTENT_LEFT

CHROME_TOP = Inches(0.34)
CHROME_H = Inches(0.20)
CONTENT_TOP = MARGIN_TOP
CONTENT_MAX_Y = Inches(6.70)
FOOTER_TOP = Inches(6.85)
FOOTER_H = Inches(0.22)

# ---------------------------------------------------------------- palette (modern minimal, light)
INK = RGBColor(0x1B, 0x1F, 0x26)        # ~oklch(18% .012 250)
MUTED = RGBColor(0x79, 0x7F, 0x88)      # ~oklch(54% .012 250)
PAPER = RGBColor(0xFA, 0xFA, 0xFB)      # ~oklch(99% .002 240)
SURFACE = RGBColor(0xFF, 0xFF, 0xFF)
HAIRLINE = RGBColor(0xE6, 0xE8, 0xEB)   # ~oklch(92% .005 250)
ACCENT = RGBColor(0x2C, 0x6E, 0xE5)     # ~oklch(58% .18 255)
DARK_BG = RGBColor(0x10, 0x12, 0x16)
DARK_INK = RGBColor(0xF1, 0xF2, 0xF4)
DARK_MUTED = RGBColor(0x8C, 0x92, 0x9C)

# ---------------------------------------------------------------- typography
FONT_DISP = "SF Pro Display"
FONT_BODY = "SF Pro Text"
FONT_MONO = "SF Mono"

# ---------------------------------------------------------------- helpers
def emu(inches_val):
    return Emu(int(inches_val))


def _set_run_typeface(run, name):
    """Force <a:latin> AND <a:ea> typeface slots so CJK locales don't swap to JhengHei."""
    rPr = run._r.get_or_add_rPr()
    for tag in ("latin", "ea", "cs"):
        existing = rPr.find(qn(f"a:{tag}"))
        if existing is not None:
            rPr.remove(existing)
    for tag in ("latin", "ea"):
        el = etree.SubElement(rPr, qn(f"a:{tag}"))
        el.set("typeface", name)


def add_run(p, text, *, font=FONT_BODY, size_pt=14, italic=False, bold=False,
            color=INK, tracking=None):
    r = p.add_run()
    r.text = text
    r.font.name = font
    r.font.size = Pt(size_pt)
    r.font.italic = bool(italic)
    r.font.bold = bool(bold)
    r.font.color.rgb = color
    _set_run_typeface(r, font)
    if tracking is not None:
        # spc is in hundredths of a point
        r._r.get_or_add_rPr().set("spc", str(int(tracking * 100)))
    return r


def add_textbox(slide, *, left, top, width, height, anchor="t", name=None):
    box = slide.shapes.add_textbox(left, top, width, height)
    if name:
        box.name = name
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Emu(0)
    tf.margin_top = tf.margin_bottom = Emu(0)
    tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}[anchor]
    return box, tf


def _line_segments(p, segments):
    """segments: list of dicts {text, font, size_pt, italic, bold, color, tracking}."""
    for i, seg in enumerate(segments):
        add_run(p, seg["text"],
                font=seg.get("font", FONT_BODY),
                size_pt=seg.get("size_pt", 14),
                italic=seg.get("italic", False),
                bold=seg.get("bold", False),
                color=seg.get("color", INK),
                tracking=seg.get("tracking"))


def paint_bg(slide, color):
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, CANVAS_W, CANVAS_H)
    bg.line.fill.background()
    bg.fill.solid()
    bg.fill.fore_color.rgb = color
    bg.name = "bg-chrome"
    spTree = bg._element.getparent()
    spTree.remove(bg._element)
    spTree.insert(2, bg._element)  # send behind
    return bg


def add_rule(slide, *, left, top, width, height=Emu(9525), color=HAIRLINE, name="rule"):
    """A thin horizontal rule (1px hairline)."""
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    line.line.fill.background()
    line.fill.solid()
    line.fill.fore_color.rgb = color
    line.name = name
    return line


def add_filled_rect(slide, *, left, top, width, height, fill=SURFACE, border=None,
                    border_w_pt=0.75, name="rect"):
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    s.fill.solid()
    s.fill.fore_color.rgb = fill
    if border is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = border
        s.line.width = Pt(border_w_pt)
    s.name = name
    return s


def add_dot(slide, *, cx, cy, d, color):
    s = slide.shapes.add_shape(MSO_SHAPE.OVAL, cx - d // 2, cy - d // 2, d, d)
    s.fill.solid()
    s.fill.fore_color.rgb = color
    s.line.fill.background()
    s.name = "dot"
    return s


# ---------------------------------------------------------------- chrome / footer
def add_chrome(slide, left_text, right_text, *, theme="light"):
    color = MUTED if theme == "light" else DARK_MUTED
    box, tf = add_textbox(slide, left=CONTENT_LEFT, top=CHROME_TOP,
                          width=CONTENT_W / 2, height=CHROME_H, name="chrome-l")
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.LEFT
    add_run(p, left_text, font=FONT_MONO, size_pt=9, color=color, tracking=2.4)

    box2, tf2 = add_textbox(slide, left=CANVAS_W / 2, top=CHROME_TOP,
                            width=CONTENT_W / 2, height=CHROME_H, name="chrome-r")
    p2 = tf2.paragraphs[0]; p2.alignment = PP_ALIGN.RIGHT
    add_run(p2, right_text, font=FONT_MONO, size_pt=9, color=color, tracking=2.4)

    # hairline below chrome
    add_rule(slide, left=CONTENT_LEFT, top=Inches(0.62),
             width=CONTENT_W,
             color=HAIRLINE if theme == "light" else RGBColor(0x2A, 0x2D, 0x33),
             name="chrome-rule")


def add_footer(slide, left_text, right_text, *, theme="light"):
    color = MUTED if theme == "light" else DARK_MUTED
    rule_color = HAIRLINE if theme == "light" else RGBColor(0x2A, 0x2D, 0x33)
    add_rule(slide, left=CONTENT_LEFT, top=Inches(6.78),
             width=CONTENT_W, color=rule_color, name="footer-rule")
    box, tf = add_textbox(slide, left=CONTENT_LEFT, top=FOOTER_TOP,
                          width=CONTENT_W / 2, height=FOOTER_H, name="footer-l")
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.LEFT
    add_run(p, left_text, font=FONT_MONO, size_pt=8.5, color=color, tracking=2.0)

    box2, tf2 = add_textbox(slide, left=CANVAS_W / 2, top=FOOTER_TOP,
                            width=CONTENT_W / 2, height=FOOTER_H, name="footer-r")
    p2 = tf2.paragraphs[0]; p2.alignment = PP_ALIGN.RIGHT
    add_run(p2, right_text, font=FONT_MONO, size_pt=8.5, color=color, tracking=2.0)


# ---------------------------------------------------------------- cursor
class Cursor:
    def __init__(self, y_start=CONTENT_TOP, cap=CONTENT_MAX_Y):
        self.y = y_start
        self.cap = cap
        self.history = []

    def take(self, h, gap=Inches(0.14), label=""):
        top = self.y
        self.y = top + h + gap
        self.history.append((top, h, label))
        if self.y > self.cap:
            raise OverflowError(
                f"Cursor overflow at '{label}': y={self.y/914400:.3f}\" "
                f"cap={self.cap/914400:.3f}\"\nhistory={[(t/914400,h/914400,l) for t,h,l in self.history]}"
            )
        return top


def hero_layout(blocks):
    total = sum(h + g for h, g in blocks)
    y_start = (CANVAS_H - total) / 2
    return Cursor(y_start=y_start, cap=CANVAS_H - FOOTER_H - Inches(0.25))


# ---------------------------------------------------------------- shared parts
def add_kicker(slide, *, top, text, color=ACCENT, name="kicker"):
    box, tf = add_textbox(slide, left=CONTENT_LEFT, top=top,
                          width=CONTENT_W, height=Inches(0.22), name=name)
    p = tf.paragraphs[0]
    add_run(p, text, font=FONT_MONO, size_pt=10, color=color, tracking=2.4, bold=True)
    return box


def add_h_hero(slide, *, top, height, segments, name="h-hero"):
    box, tf = add_textbox(slide, left=CONTENT_LEFT, top=top,
                          width=CONTENT_W, height=height, name=name)
    p = tf.paragraphs[0]
    p.line_spacing = 0.92
    _line_segments(p, segments)
    return box


def add_h_xl(slide, *, top, height, text, color=INK, name="h-xl"):
    box, tf = add_textbox(slide, left=CONTENT_LEFT, top=top,
                          width=CONTENT_W, height=height, name=name)
    p = tf.paragraphs[0]
    p.line_spacing = 1.02
    add_run(p, text, font=FONT_DISP, size_pt=40, color=color)
    return box


def add_lead(slide, *, top, height, text, color=MUTED, width=None, left=None, name="lead"):
    box, tf = add_textbox(slide, left=(left or CONTENT_LEFT), top=top,
                          width=(width or CONTENT_W), height=height, name=name)
    p = tf.paragraphs[0]
    p.line_spacing = 1.42
    add_run(p, text, font=FONT_BODY, size_pt=15.5, color=color)
    return box


def add_label(slide, *, left, top, width, text, color=MUTED, size_pt=9.5,
              tracking=2.0, name="label"):
    box, tf = add_textbox(slide, left=left, top=top,
                          width=width, height=Inches(0.22), name=name)
    p = tf.paragraphs[0]
    add_run(p, text, font=FONT_MONO, size_pt=size_pt, color=color, tracking=tracking, bold=True)
    return box


def add_value(slide, *, left, top, width, text, size_pt=22, color=INK, name="value"):
    box, tf = add_textbox(slide, left=left, top=top,
                          width=width, height=Inches(0.5), name=name)
    p = tf.paragraphs[0]
    add_run(p, text, font=FONT_DISP, size_pt=size_pt, color=color)
    return box


# ---------------------------------------------------------------- presentation
prs = Presentation()
prs.slide_width = CANVAS_W
prs.slide_height = CANVAS_H
blank = prs.slide_layouts[6]


# =================================================================
# Slide 1 — Cover (hero, budget-centered)
# =================================================================
def slide_cover():
    slide = prs.slides.add_slide(blank)
    paint_bg(slide, PAPER)
    add_chrome(slide, "PROJECT  №  042  ·  K ADITYA DORA",
               "MODERN MINIMAL · LIGHT & DARK · 11 FILES", theme="light")

    blocks = [
        (Inches(0.22), Inches(0.36)),   # kicker
        (Inches(2.55), Inches(0.32)),   # h-hero (3 lines @ ~74pt)
        (Inches(0.95), Inches(0.00)),   # lead
    ]
    c = hero_layout(blocks)

    add_kicker(slide, top=c.take(*blocks[0]),
               text="A PHOTOGRAPHER'S  PORTFOLIO  ·  THREE  SURFACES", color=ACCENT)

    add_h_hero(slide,
        top=c.take(*blocks[1]),
        height=blocks[1][0],
        segments=[
            {"text": "A photographer's\nportfolio, across ",
             "font": FONT_DISP, "size_pt": 70, "color": INK},
            {"text": "three",
             "font": FONT_DISP, "size_pt": 70, "italic": True, "color": MUTED},
            {"text": " surfaces.",
             "font": FONT_DISP, "size_pt": 70, "color": INK},
        ])

    add_lead(slide, top=c.take(*blocks[2]), height=Inches(0.95),
        text="A full portfolio system for K Aditya Dora — portrait & studio photographer in Bombay. "
             "Eight responsive web pages, an iOS companion app, and an Android counterpart, sharing "
             "a single visual system and content model.",
        width=Inches(8.4))

    add_footer(slide, "01 / 12  ·  COVER", "ADITYA  ·  DESIGN  INDEX", theme="light")


# =================================================================
# Slide 2 — Project meta (4 cols)
# =================================================================
def slide_meta():
    slide = prs.slides.add_slide(blank)
    paint_bg(slide, PAPER)
    add_chrome(slide, "PROJECT METADATA", "02 / 12", theme="light")

    c = Cursor()
    add_kicker(slide, top=c.take(Inches(0.22), label="kicker"),
               text="THE  SYSTEM  AT  A  GLANCE")
    add_h_xl(slide, top=c.take(Inches(1.6), gap=Inches(0.20), label="h-xl"),
             height=Inches(1.6),
             text="One direction.\nThree surfaces. Eleven files.")
    add_lead(slide, top=c.take(Inches(0.95), gap=Inches(0.32), label="lead"),
             height=Inches(0.95),
             text="Practice, surfaces, direction and theme — the four anchors that hold the whole "
                  "system together. Every page that follows refers back to them.",
             width=Inches(10.5))

    # 4-col meta strip
    strip_top = c.take(Inches(1.55), gap=Inches(0), label="meta-strip")
    add_rule(slide, left=CONTENT_LEFT, top=strip_top, width=CONTENT_W, name="strip-top")
    add_rule(slide, left=CONTENT_LEFT, top=strip_top + Inches(1.55) - Emu(9525),
             width=CONTENT_W, name="strip-bot")

    col_w = CONTENT_W / 4
    cols = [
        ("PRACTICE",  "Portrait · Studio"),
        ("SURFACES",  "Web · iOS · Android"),
        ("DIRECTION", "Modern minimal"),
        ("THEME",     "Light & dark"),
    ]
    for i, (k, v) in enumerate(cols):
        x = CONTENT_LEFT + i * col_w
        if i > 0:
            # vertical hairline divider
            div = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, strip_top + Inches(0.18),
                                         Emu(9525), Inches(1.19))
            div.line.fill.background()
            div.fill.solid(); div.fill.fore_color.rgb = HAIRLINE
            div.name = f"div-{i}"
        add_label(slide, left=x + Inches(0.22), top=strip_top + Inches(0.30),
                  width=col_w - Inches(0.4), text=k, name=f"meta-k-{i}")
        add_value(slide, left=x + Inches(0.22), top=strip_top + Inches(0.65),
                  width=col_w - Inches(0.4), text=v, size_pt=22, name=f"meta-v-{i}")

    add_footer(slide, "02 / 12  ·  PROJECT METADATA",
               "PORTFOLIO  ·  K ADITYA DORA", theme="light")


# =================================================================
# Slide 3 — Surfaces section divider
# =================================================================
def slide_surfaces_divider():
    slide = prs.slides.add_slide(blank)
    paint_bg(slide, PAPER)
    add_chrome(slide, "SECTION · SURFACES", "03 / 12", theme="light")

    blocks = [
        (Inches(0.22), Inches(0.32)),
        (Inches(1.95), Inches(0.30)),
        (Inches(0.95), Inches(0.30)),
        (Inches(0.65), Inches(0.00)),
    ]
    c = hero_layout(blocks)
    add_kicker(slide, top=c.take(*blocks[0]),
               text="SURFACES  ·  9  +  1  +  1  =  11  FILES")
    add_h_hero(slide, top=c.take(*blocks[1]), height=blocks[1][0],
        segments=[
            {"text": "Surfaces — ", "font": FONT_DISP, "size_pt": 58, "color": INK},
            {"text": "open each one.", "font": FONT_DISP, "size_pt": 58, "italic": True, "color": MUTED},
        ])
    add_lead(slide, top=c.take(*blocks[2]), height=Inches(0.95),
             text="Nine pages for web. One screen set for iOS. One for Android. Each card opens its file.",
             width=Inches(10.5))

    # quick row of three platform pills
    pill_top = c.take(*blocks[3])
    labels = ["WEB · 9 PAGES", "iOS · 3 SCREENS", "ANDROID · 3 SCREENS"]
    pw = Inches(2.5); gap = Inches(0.2)
    total = pw * len(labels) + gap * (len(labels) - 1)
    start = (CANVAS_W - total) / 2
    for i, t in enumerate(labels):
        x = start + i * (pw + gap)
        pill = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, pill_top, pw, Inches(0.4))
        pill.adjustments[0] = 0.5
        pill.fill.solid(); pill.fill.fore_color.rgb = SURFACE
        pill.line.color.rgb = HAIRLINE; pill.line.width = Pt(0.75)
        pill.name = f"pill-{i}"
        tf = pill.text_frame; tf.margin_top = tf.margin_bottom = Emu(0)
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
        add_run(p, t, font=FONT_MONO, size_pt=9.5, color=INK, tracking=2.0, bold=True)

    add_footer(slide, "03 / 12  ·  SURFACES",
               "CLICK  ANY  CARD  TO  ENTER", theme="light")


# =================================================================
# Generic surface-card slide
# =================================================================
def slide_surface_card(*, idx, total, kind_label, headline, body, filename,
                       chrome_l, chrome_r, accent_left=None, accent_right_text=None,
                       preview_kind="block"):
    slide = prs.slides.add_slide(blank)
    paint_bg(slide, PAPER)
    add_chrome(slide, chrome_l, chrome_r, theme="light")

    c = Cursor()
    add_kicker(slide, top=c.take(Inches(0.22), gap=Inches(0.28), label="kicker"),
               text=kind_label)
    # two-column: text left, preview right
    c.take(Inches(0.0), gap=Inches(0.0), label="--start-row")  # no-op
    row_top = c.y
    text_w = Inches(6.4)
    preview_w = CONTENT_W - text_w - Inches(0.5)

    # ---- text column ----
    h_box, h_tf = add_textbox(slide, left=CONTENT_LEFT, top=row_top,
                              width=text_w, height=Inches(2.0), name="surf-h")
    p = h_tf.paragraphs[0]; p.line_spacing = 1.02
    add_run(p, headline, font=FONT_DISP, size_pt=44, color=INK)

    body_box, body_tf = add_textbox(slide, left=CONTENT_LEFT, top=row_top + Inches(2.2),
                                    width=text_w, height=Inches(1.8), name="surf-body")
    bp = body_tf.paragraphs[0]; bp.line_spacing = 1.45
    add_run(bp, body, font=FONT_BODY, size_pt=15.5, color=MUTED)

    # file name + arrow
    fn_box, fn_tf = add_textbox(slide, left=CONTENT_LEFT, top=row_top + Inches(4.15),
                                width=text_w, height=Inches(0.3), name="surf-file")
    fp = fn_tf.paragraphs[0]
    add_run(fp, filename, font=FONT_MONO, size_pt=11, color=INK, tracking=1.0, bold=True)
    add_run(fp, "   →", font=FONT_MONO, size_pt=11, color=ACCENT, bold=True)

    # ---- preview column (box + label) ----
    pv_left = CONTENT_LEFT + text_w + Inches(0.5)
    pv_top = row_top
    pv_h = Inches(4.45)
    add_filled_rect(slide, left=pv_left, top=pv_top, width=preview_w, height=pv_h,
                    fill=SURFACE, border=HAIRLINE, name="preview-frame")

    if preview_kind == "browser":
        # window bar
        add_filled_rect(slide, left=pv_left, top=pv_top, width=preview_w, height=Inches(0.30),
                        fill=RGBColor(0xF3, 0xF4, 0xF6), border=None, name="browser-bar")
        # three dots
        dot_y = pv_top + Inches(0.15)
        for i, c_dot in enumerate([RGBColor(0xE0, 0xE2, 0xE6)] * 3):
            add_dot(slide, cx=pv_left + Inches(0.18 + i * 0.18), cy=dot_y,
                    d=Inches(0.10), color=c_dot)
        # url pill
        url_box, url_tf = add_textbox(slide, left=pv_left + Inches(0.9), top=pv_top + Inches(0.04),
                                      width=preview_w - Inches(1.1), height=Inches(0.22),
                                      anchor="m", name="browser-url")
        up = url_tf.paragraphs[0]; up.alignment = PP_ALIGN.CENTER
        add_run(up, accent_right_text or "kaditya.studio",
                font=FONT_MONO, size_pt=8.5, color=MUTED, tracking=1.2)
        # shot area — leave subtle
        add_filled_rect(slide, left=pv_left + Inches(0.1), top=pv_top + Inches(0.42),
                        width=preview_w - Inches(0.2), height=pv_h - Inches(0.52),
                        fill=RGBColor(0xF7, 0xF7, 0xF8), border=None, name="shot")
        # a single decorative dark stripe to suggest hero crop
        add_filled_rect(slide, left=pv_left + Inches(0.4), top=pv_top + Inches(1.0),
                        width=preview_w - Inches(0.8), height=Inches(2.1),
                        fill=INK, border=None, name="shot-stripe")
        # caption inside shot
        cap_box, cap_tf = add_textbox(slide, left=pv_left + Inches(0.5), top=pv_top + Inches(3.4),
                                      width=preview_w - Inches(1.0), height=Inches(0.5),
                                      name="shot-cap")
        cp = cap_tf.paragraphs[0]
        add_run(cp, "ADITYA  ·  STUDIO  ·  MMXXVI",
                font=FONT_MONO, size_pt=10, color=MUTED, tracking=2.4, bold=True)

    elif preview_kind == "series":
        # solid dark plate with a tonal divider — suggests photography
        add_filled_rect(slide, left=pv_left + Inches(0.15), top=pv_top + Inches(0.15),
                        width=preview_w - Inches(0.3), height=pv_h - Inches(0.3),
                        fill=INK, border=None, name="series-plate")
        add_filled_rect(slide, left=pv_left + Inches(0.15), top=pv_top + pv_h / 2,
                        width=preview_w - Inches(0.3), height=Emu(9525),
                        fill=RGBColor(0x2A, 0x2D, 0x33), border=None, name="series-rule")
        cap_box, cap_tf = add_textbox(slide, left=pv_left + Inches(0.5),
                                      top=pv_top + pv_h - Inches(0.7),
                                      width=preview_w - Inches(1.0), height=Inches(0.5),
                                      name="series-cap")
        cp = cap_tf.paragraphs[0]
        add_run(cp, accent_right_text or "STUDIO DIARIES · VOL I",
                font=FONT_MONO, size_pt=10, color=PAPER, tracking=2.4, bold=True)

    elif preview_kind == "phones":
        # three thin rounded rects = phones
        gap = Inches(0.18)
        phone_w = (preview_w - Inches(0.6) - gap * 2) / 3
        phone_h = pv_h - Inches(0.8)
        base_y = pv_top + Inches(0.4)
        for i in range(3):
            x = pv_left + Inches(0.3) + i * (phone_w + gap)
            shadow = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                            x, base_y, phone_w, phone_h)
            shadow.adjustments[0] = 0.10
            shadow.fill.solid(); shadow.fill.fore_color.rgb = INK
            shadow.line.fill.background(); shadow.name = f"phone-{i}"
            inner = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                           x + Emu(38100), base_y + Emu(38100),
                                           phone_w - Emu(76200), phone_h - Emu(76200))
            inner.adjustments[0] = 0.09
            inner.fill.solid(); inner.fill.fore_color.rgb = SURFACE
            inner.line.fill.background(); inner.name = f"phone-scr-{i}"
        # platform caption
        cap_box, cap_tf = add_textbox(slide, left=pv_left + Inches(0.3),
                                      top=pv_top + pv_h - Inches(0.4),
                                      width=preview_w - Inches(0.6), height=Inches(0.3),
                                      name="phone-cap")
        cp = cap_tf.paragraphs[0]; cp.alignment = PP_ALIGN.CENTER
        add_run(cp, accent_right_text or "THREE SCREENS",
                font=FONT_MONO, size_pt=10, color=MUTED, tracking=2.4, bold=True)

    elif preview_kind == "stat":
        # big numeric tile (services)
        stat_box, stat_tf = add_textbox(slide, left=pv_left + Inches(0.3),
                                        top=pv_top + Inches(1.0),
                                        width=preview_w - Inches(0.6), height=Inches(1.2),
                                        name="stat-num")
        sp = stat_tf.paragraphs[0]; sp.alignment = PP_ALIGN.CENTER
        add_run(sp, "₹ 38,000", font=FONT_DISP, size_pt=58, color=INK)
        cap_box, cap_tf = add_textbox(slide, left=pv_left + Inches(0.3),
                                      top=pv_top + Inches(2.45),
                                      width=preview_w - Inches(0.6), height=Inches(0.3),
                                      name="stat-cap")
        cp = cap_tf.paragraphs[0]; cp.alignment = PP_ALIGN.CENTER
        add_run(cp, "FROM  /  SITTING",
                font=FONT_MONO, size_pt=10, color=MUTED, tracking=2.4, bold=True)
        # pill row
        pill_y = pv_top + Inches(3.1)
        labels = ["Sitting", "The Day", "Comm."]
        pw = Inches(1.0); gap_x = Inches(0.15)
        total = pw * 3 + gap_x * 2
        sx = pv_left + (preview_w - total) / 2
        for i, t in enumerate(labels):
            x = sx + i * (pw + gap_x)
            pill = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, pill_y, pw, Inches(0.32))
            pill.adjustments[0] = 0.5
            if i == 1:
                pill.fill.solid(); pill.fill.fore_color.rgb = INK
                pill.line.fill.background()
                txt_color = PAPER
            else:
                pill.fill.solid(); pill.fill.fore_color.rgb = SURFACE
                pill.line.color.rgb = HAIRLINE; pill.line.width = Pt(0.75)
                txt_color = MUTED
            pill.name = f"stat-pill-{i}"
            tf = pill.text_frame; tf.margin_top = tf.margin_bottom = Emu(0)
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            pp = tf.paragraphs[0]; pp.alignment = PP_ALIGN.CENTER
            add_run(pp, t, font=FONT_MONO, size_pt=8.5, color=txt_color, tracking=1.4, bold=True)

    elif preview_kind == "quote":
        q_box, q_tf = add_textbox(slide, left=pv_left + Inches(0.5),
                                  top=pv_top + Inches(0.9),
                                  width=preview_w - Inches(1.0), height=Inches(2.6),
                                  name="quote")
        qp = q_tf.paragraphs[0]; qp.line_spacing = 1.18
        add_run(qp, "On photographing strangers in the first five minutes.",
                font=FONT_DISP, size_pt=28, color=INK)
        cap_box, cap_tf = add_textbox(slide, left=pv_left + Inches(0.5),
                                      top=pv_top + pv_h - Inches(0.6),
                                      width=preview_w - Inches(1.0), height=Inches(0.3),
                                      name="quote-cap")
        cp = cap_tf.paragraphs[0]
        add_run(cp, "JOURNAL  ·  ENTRY  №  47",
                font=FONT_MONO, size_pt=9.5, color=MUTED, tracking=2.4, bold=True)

    elif preview_kind == "logos":
        names = [("Vogue", True), ("Forbes", False), ("AD", False),
                 ("Mint", True), ("Condé Nast", False), ("The Hindu", True)]
        col_w = (preview_w - Inches(0.6)) / 2
        row_h = (pv_h - Inches(0.6)) / 3
        for i, (n, ital) in enumerate(names):
            col = i % 2; row = i // 2
            x = pv_left + Inches(0.3) + col * col_w
            y = pv_top + Inches(0.3) + row * row_h
            lb, lt = add_textbox(slide, left=x, top=y, width=col_w, height=row_h,
                                 anchor="m", name=f"logo-{i}")
            lp = lt.paragraphs[0]; lp.alignment = PP_ALIGN.CENTER
            add_run(lp, n, font=FONT_DISP, size_pt=22, italic=ital,
                    color=INK if not ital else MUTED)

    elif preview_kind == "contact":
        c_box, c_tf = add_textbox(slide, left=pv_left + Inches(0.5),
                                  top=pv_top + Inches(1.1),
                                  width=preview_w - Inches(1.0), height=Inches(1.0),
                                  name="contact-h")
        cp = c_tf.paragraphs[0]; cp.alignment = PP_ALIGN.CENTER
        add_run(cp, "Start a booking", font=FONT_DISP, size_pt=36, color=INK)
        # CTA pill
        cta_w = Inches(2.6); cta_h = Inches(0.5)
        cta_x = pv_left + (preview_w - cta_w) / 2
        cta_y = pv_top + Inches(2.55)
        cta = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, cta_x, cta_y, cta_w, cta_h)
        cta.adjustments[0] = 0.5
        cta.fill.solid(); cta.fill.fore_color.rgb = INK
        cta.line.fill.background(); cta.name = "cta-pill"
        tf = cta.text_frame; tf.margin_top = tf.margin_bottom = Emu(0)
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        pp = tf.paragraphs[0]; pp.alignment = PP_ALIGN.CENTER
        add_run(pp, "kaditya@studio.in   →",
                font=FONT_MONO, size_pt=11.5, color=PAPER, bold=True)

    add_footer(slide,
               f"{idx:02d} / {total:02d}  ·  {kind_label.split('·')[0].strip()}",
               filename.upper(), theme="light")


# =================================================================
# Slide 11 — Design system (light + dark + type, 3 cols)
# =================================================================
def slide_design_system(*, idx, total):
    slide = prs.slides.add_slide(blank)
    paint_bg(slide, PAPER)
    add_chrome(slide, "DESIGN SYSTEM", f"{idx:02d} / {total:02d}", theme="light")

    c = Cursor()
    add_kicker(slide, top=c.take(Inches(0.22), label="kicker"),
               text="MODERN MINIMAL  ·  OKLCH TOKENS")
    h_top = c.take(Inches(1.55), gap=Inches(0.20), label="h-xl")
    h_box, h_tf = add_textbox(slide, left=CONTENT_LEFT, top=h_top,
                              width=CONTENT_W, height=Inches(1.55), name="ds-h")
    p = h_tf.paragraphs[0]; p.line_spacing = 1.02
    add_run(p, "One direction.\n",
            font=FONT_DISP, size_pt=44, color=INK)
    add_run(p, "Three surfaces.",
            font=FONT_DISP, size_pt=44, italic=True, color=MUTED)

    add_lead(slide, top=c.take(Inches(0.55), gap=Inches(0.34), label="lead"),
             height=Inches(0.55),
             text="Near-white canvas, near-black ink, a single deep accent used at most twice per screen.",
             width=Inches(10.5))

    # 3-col strip
    strip_top = c.take(Inches(2.40), gap=Inches(0), label="ds-strip")
    add_rule(slide, left=CONTENT_LEFT, top=strip_top, width=CONTENT_W, name="ds-top")
    add_rule(slide, left=CONTENT_LEFT, top=strip_top + Inches(2.4) - Emu(9525),
             width=CONTENT_W, name="ds-bot")

    col_w = CONTENT_W / 3

    # Column 1 — Palette Light
    add_label(slide, left=CONTENT_LEFT + Inches(0.25), top=strip_top + Inches(0.25),
              width=col_w - Inches(0.5), text="PALETTE — LIGHT", name="ds-c1-k")
    sw_y = strip_top + Inches(0.65)
    light_swatches = [
        RGBColor(0xFA, 0xFA, 0xFB),  # bg
        RGBColor(0xFF, 0xFF, 0xFF),  # surface
        INK,
        MUTED,
        HAIRLINE,
        ACCENT,
    ]
    for i, col in enumerate(light_swatches):
        cx = CONTENT_LEFT + Inches(0.25 + i * 0.34)
        sw = slide.shapes.add_shape(MSO_SHAPE.OVAL, cx, sw_y, Inches(0.28), Inches(0.28))
        sw.fill.solid(); sw.fill.fore_color.rgb = col
        sw.line.color.rgb = HAIRLINE; sw.line.width = Pt(0.5)
        sw.name = f"sw-l-{i}"
    desc_box, desc_tf = add_textbox(slide, left=CONTENT_LEFT + Inches(0.25),
                                    top=strip_top + Inches(1.10),
                                    width=col_w - Inches(0.5), height=Inches(1.0),
                                    name="ds-c1-d")
    dp = desc_tf.paragraphs[0]; dp.line_spacing = 1.45
    add_run(dp, "Near-white canvas, near-black ink, deep accent blue used at most twice per screen.",
            font=FONT_BODY, size_pt=12, color=MUTED)

    # Column 2 — Palette Dark
    c2_x = CONTENT_LEFT + col_w
    div2 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, c2_x, strip_top + Inches(0.25),
                                  Emu(9525), Inches(1.9))
    div2.line.fill.background(); div2.fill.solid(); div2.fill.fore_color.rgb = HAIRLINE
    div2.name = "ds-div2"
    add_label(slide, left=c2_x + Inches(0.25), top=strip_top + Inches(0.25),
              width=col_w - Inches(0.5), text="PALETTE — DARK", name="ds-c2-k")
    dark_swatches = [
        RGBColor(0x10, 0x12, 0x16),
        RGBColor(0x18, 0x1B, 0x21),
        RGBColor(0xF1, 0xF2, 0xF4),
        DARK_MUTED,
        RGBColor(0x2A, 0x2D, 0x33),
        RGBColor(0x6F, 0xA2, 0xF0),
    ]
    for i, col in enumerate(dark_swatches):
        cx = c2_x + Inches(0.25 + i * 0.34)
        sw = slide.shapes.add_shape(MSO_SHAPE.OVAL, cx, sw_y, Inches(0.28), Inches(0.28))
        sw.fill.solid(); sw.fill.fore_color.rgb = col
        sw.line.color.rgb = HAIRLINE; sw.line.width = Pt(0.5)
        sw.name = f"sw-d-{i}"
    desc2_box, desc2_tf = add_textbox(slide, left=c2_x + Inches(0.25),
                                      top=strip_top + Inches(1.10),
                                      width=col_w - Inches(0.5), height=Inches(1.0),
                                      name="ds-c2-d")
    dp2 = desc2_tf.paragraphs[0]; dp2.line_spacing = 1.45
    add_run(dp2, "Inverted, with a lifted accent so chrome reads on dark surfaces without competing with photographs.",
            font=FONT_BODY, size_pt=12, color=MUTED)

    # Column 3 — Type
    c3_x = CONTENT_LEFT + col_w * 2
    div3 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, c3_x, strip_top + Inches(0.25),
                                  Emu(9525), Inches(1.9))
    div3.line.fill.background(); div3.fill.solid(); div3.fill.fore_color.rgb = HAIRLINE
    div3.name = "ds-div3"
    add_label(slide, left=c3_x + Inches(0.25), top=strip_top + Inches(0.25),
              width=col_w - Inches(0.5), text="TYPE", name="ds-c3-k")
    big_box, big_tf = add_textbox(slide, left=c3_x + Inches(0.25),
                                  top=strip_top + Inches(0.55),
                                  width=col_w - Inches(0.5), height=Inches(0.5),
                                  name="ds-c3-big")
    bp = big_tf.paragraphs[0]
    add_run(bp, "Aa — SF Pro Display", font=FONT_DISP, size_pt=22, color=INK)
    desc3_box, desc3_tf = add_textbox(slide, left=c3_x + Inches(0.25),
                                      top=strip_top + Inches(1.10),
                                      width=col_w - Inches(0.5), height=Inches(1.0),
                                      name="ds-c3-d")
    dp3 = desc3_tf.paragraphs[0]; dp3.line_spacing = 1.45
    add_run(dp3, "Display: SF Pro Display, -0.022em letter-spacing, balanced text-wrap. ",
            font=FONT_BODY, size_pt=12, color=MUTED)
    add_run(dp3, "Body: SF Pro Text · 16px / 1.55. Numerics & metadata: SF Mono with tabular-nums.",
            font=FONT_BODY, size_pt=12, color=MUTED)

    add_footer(slide, f"{idx:02d} / {total:02d}  ·  DESIGN SYSTEM",
               "OKLCH  ·  LIGHT  &  DARK", theme="light")


# =================================================================
# Slide 12 — Closing (dark)
# =================================================================
def slide_closing(*, idx, total):
    slide = prs.slides.add_slide(blank)
    paint_bg(slide, DARK_BG)
    add_chrome(slide, "CLOSING", f"{idx:02d} / {total:02d}", theme="dark")

    blocks = [
        (Inches(0.22), Inches(0.30)),
        (Inches(2.2), Inches(0.30)),
        (Inches(0.7), Inches(0.00)),
    ]
    c = hero_layout(blocks)
    add_kicker(slide, top=c.take(*blocks[0]),
               text="K ADITYA DORA  ·  MAKING  QUIET  PORTRAITS  SINCE  2015",
               color=RGBColor(0x6F, 0xA2, 0xF0))
    add_h_hero(slide, top=c.take(*blocks[1]), height=blocks[1][0],
        segments=[
            {"text": "Eleven files.\n",
             "font": FONT_DISP, "size_pt": 64, "color": DARK_INK},
            {"text": "One quiet portfolio.",
             "font": FONT_DISP, "size_pt": 64, "italic": True, "color": DARK_MUTED},
        ])
    box, tf = add_textbox(slide, left=CONTENT_LEFT, top=c.take(*blocks[2]),
                         width=CONTENT_W, height=Inches(0.7), name="closing-meta")
    p = tf.paragraphs[0]
    add_run(p, "STUDIO  IN  BANDRA,  BOMBAY   ·   KADITYA@STUDIO.IN   ·   © 2026",
            font=FONT_MONO, size_pt=11, color=DARK_MUTED, tracking=2.4, bold=True)

    add_footer(slide, "12 / 12  ·  END",
               "ADITYA  ·  STUDIO  ·  MMXXVI", theme="dark")


# =================================================================
# Build deck
# =================================================================
TOTAL = 12

slide_cover()                                   # 01
slide_meta()                                    # 02
slide_surfaces_divider()                        # 03

slide_surface_card(idx=4, total=TOTAL,
    kind_label="WEB  ·  HOME",
    headline="The full responsive site.",
    body="Editorial-leaning home with hero, featured series, recent journal, and a Spring '26 "
         "booking strip. Resizes cleanly from 360px up to 1920px.",
    filename="web / home.html",
    chrome_l="SURFACE 01 · WEB · HOME",
    chrome_r=f"04 / {TOTAL:02d}",
    accent_right_text="kaditya.studio",
    preview_kind="browser")                     # 04

slide_surface_card(idx=5, total=TOTAL,
    kind_label="WEB  ·  ARCHIVE",
    headline="Forty-two series, filtered.",
    body="Working archive with filter chips and a responsive masonry grid. Each tile opens its "
         "series detail page with its own gallery and credits.",
    filename="web / work.html",
    chrome_l="SURFACE 02 · WEB · ARCHIVE",
    chrome_r=f"05 / {TOTAL:02d}",
    accent_right_text="42 SERIES · ARCHIVE",
    preview_kind="series")                      # 05

slide_surface_card(idx=6, total=TOTAL,
    kind_label="WEB  ·  SERIES",
    headline="Studio Diaries — Vol. I",
    body="A single series, opened. Asymmetric gallery, frame metadata, a pull quote, and "
         "credits — every photograph carries the lens, light and roll it was made on.",
    filename="web / series.html",
    chrome_l="SURFACE 03 · WEB · SERIES",
    chrome_r=f"06 / {TOTAL:02d}",
    accent_right_text="STUDIO DIARIES · VOL I",
    preview_kind="series")                      # 06

slide_surface_card(idx=7, total=TOTAL,
    kind_label="WEB  ·  ABOUT",
    headline="Bio, timeline, kit.",
    body="The studio note — twenty years of practice, the chronology behind it, and the "
         "cameras, lenses, and lights I actually use day to day.",
    filename="web / about.html",
    chrome_l="SURFACE 04 · WEB · ABOUT",
    chrome_r=f"07 / {TOTAL:02d}",
    accent_right_text="kaditya.studio/about",
    preview_kind="browser")                     # 07

slide_surface_card(idx=8, total=TOTAL,
    kind_label="WEB  ·  SERVICES",
    headline="Pricing & packages.",
    body="Three tiers — the Sitting, the Day, and Commissions. Each lists what is "
         "included, the day's pace, and the deliverable. From ₹ 38,000 a sitting.",
    filename="web / services.html",
    chrome_l="SURFACE 05 · WEB · SERVICES",
    chrome_r=f"08 / {TOTAL:02d}",
    accent_right_text=None,
    preview_kind="stat")                        # 08

slide_surface_card(idx=9, total=TOTAL,
    kind_label="WEB  ·  JOURNAL",
    headline="Sixty-one notes.",
    body="A working journal — short reflective notes on photographing strangers, the "
         "calm of the studio, and the technical small print no client ever asks about.",
    filename="web / journal.html",
    chrome_l="SURFACE 06 · WEB · JOURNAL",
    chrome_r=f"09 / {TOTAL:02d}",
    accent_right_text=None,
    preview_kind="quote")                       # 09

# Press + Contact on one slide via a small custom pass to keep at 12 slides
def slide_press_contact(idx, total):
    slide = prs.slides.add_slide(blank)
    paint_bg(slide, PAPER)
    add_chrome(slide, "SURFACES 07 & 08 · PRESS + CONTACT",
               f"{idx:02d} / {total:02d}", theme="light")

    c = Cursor()
    add_kicker(slide, top=c.take(Inches(0.22), gap=Inches(0.28), label="kicker"),
               text="WEB  ·  PRESS  &  CONTACT")
    row_top = c.y
    half_w = (CONTENT_W - Inches(0.5)) / 2

    # ---- left: press
    add_filled_rect(slide, left=CONTENT_LEFT, top=row_top, width=half_w,
                    height=Inches(4.6), fill=SURFACE, border=HAIRLINE, name="press-frame")
    add_label(slide, left=CONTENT_LEFT + Inches(0.3), top=row_top + Inches(0.3),
              width=half_w - Inches(0.6), text="PRESS  ·  FEATURES & CLIENTS",
              color=ACCENT, name="press-k")
    title_box, title_tf = add_textbox(slide, left=CONTENT_LEFT + Inches(0.3),
                                      top=row_top + Inches(0.65),
                                      width=half_w - Inches(0.6), height=Inches(0.9),
                                      name="press-h")
    tp = title_tf.paragraphs[0]
    add_run(tp, "Features & clients.", font=FONT_DISP, size_pt=30, color=INK)

    names = [("Vogue", True), ("Forbes", False), ("AD", False),
             ("Mint", True), ("Condé Nast", False), ("The Hindu", True)]
    col_w = (half_w - Inches(0.6)) / 2
    row_h = Inches(0.55)
    base_y = row_top + Inches(1.7)
    for i, (n, ital) in enumerate(names):
        col = i % 2; row = i // 2
        x = CONTENT_LEFT + Inches(0.3) + col * col_w
        y = base_y + row * row_h
        lb, lt = add_textbox(slide, left=x, top=y, width=col_w, height=row_h,
                             anchor="m", name=f"plogo-{i}")
        lp = lt.paragraphs[0]
        add_run(lp, n, font=FONT_DISP, size_pt=18, italic=ital,
                color=INK if not ital else MUTED)
    fn1_box, fn1_tf = add_textbox(slide, left=CONTENT_LEFT + Inches(0.3),
                                  top=row_top + Inches(4.18),
                                  width=half_w - Inches(0.6), height=Inches(0.3),
                                  name="press-fn")
    fp = fn1_tf.paragraphs[0]
    add_run(fp, "web / press.html", font=FONT_MONO, size_pt=10.5,
            color=INK, tracking=1.0, bold=True)
    add_run(fp, "   →", font=FONT_MONO, size_pt=10.5, color=ACCENT, bold=True)

    # ---- right: contact
    rx = CONTENT_LEFT + half_w + Inches(0.5)
    add_filled_rect(slide, left=rx, top=row_top, width=half_w,
                    height=Inches(4.6), fill=RGBColor(0xF1, 0xF5, 0xFE),
                    border=HAIRLINE, name="contact-frame")
    add_label(slide, left=rx + Inches(0.3), top=row_top + Inches(0.3),
              width=half_w - Inches(0.6), text="CONTACT  ·  ENQUIRY",
              color=ACCENT, name="contact-k")
    title_box, title_tf = add_textbox(slide, left=rx + Inches(0.3),
                                      top=row_top + Inches(0.65),
                                      width=half_w - Inches(0.6), height=Inches(0.9),
                                      name="contact-h")
    tp = title_tf.paragraphs[0]
    add_run(tp, "Interactive enquiry.", font=FONT_DISP, size_pt=30, color=INK)
    body_box, body_tf = add_textbox(slide, left=rx + Inches(0.3),
                                    top=row_top + Inches(1.7),
                                    width=half_w - Inches(0.6), height=Inches(1.6),
                                    name="contact-body")
    bp = body_tf.paragraphs[0]; bp.line_spacing = 1.45
    add_run(bp, "A short form — date, kind of shoot, expected delivery — that quotes back "
                "from the same package model used on Services.",
            font=FONT_BODY, size_pt=14.5, color=MUTED)

    cta_w = Inches(3.0); cta_h = Inches(0.5)
    cta_x = rx + Inches(0.3)
    cta_y = row_top + Inches(3.45)
    cta = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, cta_x, cta_y, cta_w, cta_h)
    cta.adjustments[0] = 0.5
    cta.fill.solid(); cta.fill.fore_color.rgb = INK
    cta.line.fill.background(); cta.name = "contact-cta"
    tf = cta.text_frame; tf.margin_top = tf.margin_bottom = Emu(0)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    pp = tf.paragraphs[0]; pp.alignment = PP_ALIGN.CENTER
    add_run(pp, "kaditya@studio.in   →",
            font=FONT_MONO, size_pt=11.5, color=PAPER, bold=True)

    fn2_box, fn2_tf = add_textbox(slide, left=rx + Inches(0.3),
                                  top=row_top + Inches(4.18),
                                  width=half_w - Inches(0.6), height=Inches(0.3),
                                  name="contact-fn")
    fp2 = fn2_tf.paragraphs[0]
    add_run(fp2, "web / contact.html", font=FONT_MONO, size_pt=10.5,
            color=INK, tracking=1.0, bold=True)
    add_run(fp2, "   →", font=FONT_MONO, size_pt=10.5, color=ACCENT, bold=True)

    add_footer(slide, f"{idx:02d} / {total:02d}  ·  PRESS  +  CONTACT",
               "TWO  SURFACES  ·  ONE  PAGE", theme="light")


slide_press_contact(10, TOTAL)                  # 10  (replaces separate press/contact slides)

# iOS + Android into slide 11? No — keep 11 = DS, 12 = closing. So fold mobile to slide 11/12?
# Refactor: bump DS and closing — total becomes 12. Insert iOS + Android as slides 11 & 12,
# then DS = 13, closing = 14. Let's redo total accounting cleanly.

# We need to add iOS, Android, DS, Closing. So 4 more slides → total 14, not 12. Update labels.

# easiest: recompute footer counters on already-added slides AFTER all slides are added.

slide_surface_card(idx=11, total=14,
    kind_label="iOS  ·  iPhone 15 Pro",
    headline="Native iOS app — three screens.",
    body="SF Pro, large titles, translucent tab bar with backdrop blur. Light & dark adapt "
         "to the system. Built around iOS 18 patterns.",
    filename="mobile-ios.html",
    chrome_l="SURFACE 09 · iOS APP",
    chrome_r="11 / 14",
    accent_right_text="iOS · 3 SCREENS",
    preview_kind="phones")                      # 11

slide_surface_card(idx=12, total=14,
    kind_label="ANDROID  ·  PIXEL 8",
    headline="Material 3 (Material You) app.",
    body="Google Sans + Roboto, rounded chip set, pill extended FAB, navigation bar with "
         "active-blob indicator. Light & dark.",
    filename="mobile-android.html",
    chrome_l="SURFACE 10 · ANDROID APP",
    chrome_r="12 / 14",
    accent_right_text="ANDROID · 3 SCREENS",
    preview_kind="phones")                      # 12

slide_design_system(idx=13, total=14)           # 13
slide_closing(idx=14, total=14)                 # 14


# Fix counters on slides 1..10 (we built them assuming TOTAL=12; rewrite to /14)
# Walk back through prs.slides and rewrite footer-r + chrome-r where they say "/12"
def _fixup_counters():
    for i, slide in enumerate(prs.slides, 1):
        if i > 10:
            continue
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            for para in shape.text_frame.paragraphs:
                for run in para.runs:
                    if "/ 12" in run.text or "/12" in run.text:
                        run.text = run.text.replace("/ 12", "/ 14").replace("/12", "/14")

_fixup_counters()


out = Path(__file__).parent / "aditya-portfolio-index.pptx"
prs.save(str(out))
print(f"wrote {out}")
print(f"slides: {len(prs.slides)}")
