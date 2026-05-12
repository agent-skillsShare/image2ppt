#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Reusable helper functions for building PowerPoint presentations with python-pptx.

These helpers handle:
- Chinese (CJK) font rendering via OOXML
- Common slide elements: rectangles, cards, text boxes, stat bars
- Image insertion from generated assets
- Semi-transparent overlays
"""

from __future__ import annotations
from pathlib import Path

from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
from lxml import etree

NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'


# ── Default Color Palette ──
class Colors:
    BLUE = RGBColor(0x00, 0x3E, 0x8A)
    LIGHT_BLUE = RGBColor(0x00, 0x7A, 0xC1)
    GOLD = RGBColor(0xD4, 0xA0, 0x17)
    WHITE = RGBColor(0xFF, 0xFF, 0xFF)
    DARK = RGBColor(0x2D, 0x2D, 0x2D)
    GRAY = RGBColor(0x66, 0x66, 0x66)
    LIGHT_GRAY = RGBColor(0xF0, 0xF4, 0xF8)
    BORDER = RGBColor(0xDD, 0xDD, 0xDD)
    FAINT_BLUE = RGBColor(0xBB, 0xCC, 0xDD)
    HEAD_BLUE = RGBColor(0xCC, 0xDD, 0xEE)
    SUB_BLUE = RGBColor(0x99, 0xBB, 0xDD)
    FAINT_TEXT = RGBColor(0x88, 0xAA, 0xCC)


C = Colors


def cjk(run, font_name='Microsoft YaHei', sz=None, bold=False, clr=None):
    """Set CJK-compatible font on a text run via OOXML ea/cs/latin elements."""
    run.font.name = font_name
    if sz:
        run.font.size = sz
    run.font.bold = bold
    if clr:
        run.font.color.rgb = clr
    rPr = run._r.get_or_add_rPr()
    for tag in ['latin', 'ea', 'cs']:
        el = rPr.find(f'{{{NS}}}{tag}')
        if el is None:
            el = etree.SubElement(rPr, f'{{{NS}}}{tag}')
        el.set('typeface', font_name)


def rect(slide, left, top, width, height, fill=None, line=None):
    """Add a rectangle shape to the slide."""
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    sh.shadow.inherit = False
    if fill:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill
    else:
        sh.fill.background()
    if line:
        sh.line.color.rgb = line
    else:
        sh.line.fill.background()
    return sh


def rrect(slide, left, top, width, height, fill=None):
    """Add a rounded rectangle (card) shape to the slide."""
    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    sh.shadow.inherit = False
    if fill:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill
    else:
        sh.fill.background()
    sh.line.color.rgb = C.BORDER
    sh.line.width = Pt(0.75)
    sh.adjustments[0] = 0.05
    return sh


def tb(slide, left, top, width, height, text,
       font_name='Microsoft YaHei', sz=Pt(18),
       bold=False, clr=None, align=PP_ALIGN.LEFT):
    """Add a single-line text box to the slide."""
    if clr is None:
        clr = C.DARK
    box = slide.shapes.add_textbox(left, top, width, height)
    box.text_frame.word_wrap = True
    p = box.text_frame.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = text
    cjk(r, font_name, sz, bold, clr)
    return box


def mtb(slide, left, top, width, height, lines,
        font_name='Microsoft YaHei', sz=Pt(14),
        clr=None, align=PP_ALIGN.LEFT, spacing=Pt(6)):
    """Add a multi-paragraph text box to the slide."""
    if clr is None:
        clr = C.DARK
    box = slide.shapes.add_textbox(left, top, width, height)
    box.text_frame.word_wrap = True
    for i, line in enumerate(lines):
        if i == 0:
            p = box.text_frame.paragraphs[0]
        else:
            p = box.text_frame.add_paragraph()
        p.alignment = align
        p.space_after = spacing
        r = p.add_run()
        r.text = line
        cjk(r, font_name, sz, False, clr)
    return box


def img(slide, assets_dir, key, left, top, width, height):
    """Insert a generated image from assets_dir if it exists.

    Args:
        slide: pptx slide object
        assets_dir: Path to generated_assets directory
        key: image name (without .png extension)
        left, top, width, height: position and size

    Returns:
        True if image was inserted, False otherwise
    """
    path = Path(assets_dir) / f'{key}.png'
    if path.exists():
        slide.shapes.add_picture(str(path), left, top, width, height)
        return True
    return False


def header(slide, title, bg=None, slide_width=Inches(13.333)):
    """Add a standard page header with blue top bar and gold accent line."""
    if bg is None:
        bg = C.LIGHT_GRAY
    rect(slide, 0, 0, slide_width, Inches(7.5), fill=bg)
    rect(slide, 0, 0, slide_width, Inches(0.08), fill=C.BLUE)
    tb(slide, Inches(0.8), Inches(0.4), Inches(8), Inches(0.7),
       title, sz=Pt(36), bold=True, clr=C.BLUE)
    rect(slide, Inches(0.8), Inches(1.05), Inches(1.5), Pt(4), fill=C.GOLD)


def card(slide, x, y, w, h, title, body, icon=None):
    """Add a styled info card with optional icon, title, and body text."""
    rrect(slide, x, y, w, h, fill=C.WHITE)
    ty = y + Inches(0.25)
    if icon:
        tb(slide, x + Inches(0.2), ty, Inches(0.5), Inches(0.5),
           icon, sz=Pt(20), bold=True, clr=C.BLUE, align=PP_ALIGN.CENTER)
        ty += Inches(0.05)
    tb(slide, x + Inches(0.25), ty, w - Inches(0.5), Inches(0.4),
       title, sz=Pt(15), bold=True, clr=C.BLUE)
    tb(slide, x + Inches(0.25), ty + Inches(0.45), w - Inches(0.5), h - Inches(1.0),
       body, sz=Pt(11), clr=C.GRAY)


def stat_bar(slide, y, stats, slide_width=Inches(13.333)):
    """Add a statistics highlight bar (blue bg, gold numbers).

    Args:
        slide: pptx slide object
        y: vertical position
        stats: list of (value, label) tuples
        slide_width: total slide width
    """
    bar_w = Inches(11.7)
    bar_x = Inches(0.8)
    rrect(slide, bar_x, y, bar_w, Inches(1.2), fill=C.BLUE)
    n = len(stats)
    for i, (val, label) in enumerate(stats):
        x = bar_x + (bar_w / n) * i + Inches(0.3)
        w = bar_w / n - Inches(0.6)
        tb(slide, x, y + Inches(0.1), w, Inches(0.5),
           val, sz=Pt(26), bold=True, clr=C.GOLD, align=PP_ALIGN.CENTER)
        tb(slide, x, y + Inches(0.65), w, Inches(0.4),
           label, sz=Pt(12), clr=C.WHITE, align=PP_ALIGN.CENTER)


def overlay(shape, alpha_val='55000'):
    """Apply semi-transparent overlay to a shape via OOXML alpha element.

    Args:
        shape: pptx shape with solid fill
        alpha_val: opacity in thousandths (e.g., '55000' = 55%)
    """
    a = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
    sp_pr = shape._element.find(f'{a}spPr')
    if sp_pr is not None:
        solid = sp_pr.find(f'{a}solidFill')
        if solid is not None:
            srgb = solid.find(f'{a}srgbClr')
            if srgb is not None:
                etree.SubElement(srgb, f'{a}alpha').set('val', alpha_val)
