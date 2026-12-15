# -*- coding: utf-8 -*-
"""
yangmuye's ppt — Fixed-Taste Blue-White Academic PPTX Component Library.

Core guarantees:
- 16:9 widescreen (13.333 x 7.500 in)
- Strictly 华文楷体 (STKaiti) across Latin, East Asian, and Complex Script XML nodes
- Flat academic aesthetic (no gradients, no drop shadows, no gray source footers)
- Native editable tables, horizontal bar charts, cards, quote boxes, and aspect-safe photo frames
"""

from pathlib import Path
from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn

FONT_NAME = "华文楷体"

# Signature Blue-White Academic Palette
C_NAVY = RGBColor(0x07, 0x3C, 0x82)
C_NAVY2 = RGBColor(0x0F, 0x4C, 0x9C)
C_BLUE = RGBColor(0x1D, 0x6F, 0xD8)
C_SKY = RGBColor(0xDC, 0xEF, 0xFC)
C_ICE = RGBColor(0xF4, 0xF9, 0xFF)
C_BORDER = RGBColor(0x88, 0xB8, 0xE6)
C_BORDER2 = RGBColor(0xB8, 0xCF, 0xE6)
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
C_DARK = RGBColor(0x1E, 0x29, 0x3B)
C_SUB = RGBColor(0x33, 0x41, 0x55)
C_MUTED = RGBColor(0x5B, 0x6B, 0x7F)
C_RED = RGBColor(0xBB, 0x11, 0x18)
C_RED_BG = RGBColor(0xFE, 0xF2, 0xF2)
C_RED_BD = RGBColor(0xE8, 0xA6, 0xAA)
C_TEAL = RGBColor(0x0B, 0x7A, 0x75)
C_TEAL_BG = RGBColor(0xEA, 0xF7, 0xF5)
C_TEAL_BD = RGBColor(0x88, 0xCB, 0xC4)
C_AMBER = RGBColor(0xB4, 0x53, 0x09)
C_AMBER_BG = RGBColor(0xFF, 0xF7, 0xED)
C_AMBER_BD = RGBColor(0xF0, 0xC0, 0x88)
C_ROW_ALT = RGBColor(0xF6, 0xFA, 0xFE)
C_QUOTE = RGBColor(0xF0, 0xF7, 0xFF)
C_TRACK = RGBColor(0xE6, 0xEE, 0xF8)


def new_presentation():
    """Create a 16:9 widescreen Presentation and return (prs, blank_layout)."""
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.500)
    return prs, prs.slide_layouts[6]


def set_run(run, text, size=12, bold=False, color=C_DARK, font=FONT_NAME):
    """Apply font family across a:latin, a:ea, and a:cs XML nodes to prevent fallback."""
    run.text = text
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is not None:
            rPr.remove(el)
        el = parse_xml(
            f'<{tag} xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" typeface="{font}"/>'
        )
        rPr.append(el)


def add_rect(slide, x, y, w, h, fill=C_WHITE, line=None, line_w=1.0, rounded=False):
    st = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(st, Inches(x), Inches(y), Inches(w), Inches(h))
    if rounded:
        try:
            shp.adjustments[0] = 0.05
        except Exception:
            pass
    if fill is None:
        shp.fill.background()
    else:
        shp.fill.solid()
        shp.fill.fore_color.rgb = fill
    if line is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = line
        shp.line.width = Pt(line_w)
    shp.shadow.inherit = False
    return shp


def add_textbox(
    slide, x, y, w, h, text, size=11.5, bold=False, color=C_DARK,
    align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP, line_spacing=1.24,
    margin=(0.04, 0.04, 0.02, 0.02), font=FONT_NAME
):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(margin[0])
    tf.margin_right = Inches(margin[1])
    tf.margin_top = Inches(margin[2])
    tf.margin_bottom = Inches(margin[3])
    for idx, ln in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        set_run(p.add_run(), ln, size=size, bold=bold, color=color, font=font)
    return tb


def add_rich_textbox(
    slide, x, y, w, h, segments, align=PP_ALIGN.LEFT,
    valign=MSO_ANCHOR.TOP, line_spacing=1.24, space_after=2,
    margin=(0.04, 0.04, 0.02, 0.02), font=FONT_NAME
):
    """Add multi-styled paragraphs. `segments` is a list of (text, size, bold, color) tuples or list of such lists."""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(margin[0])
    tf.margin_right = Inches(margin[1])
    tf.margin_top = Inches(margin[2])
    tf.margin_bottom = Inches(margin[3])
    paragraphs = [segments] if (segments and isinstance(segments[0], tuple)) else segments
    for pi, para in enumerate(paragraphs):
        p = tf.paragraphs[0] if pi == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        p.space_after = Pt(space_after)
        for txt, sz, bld, col in para:
            set_run(p.add_run(), txt, size=sz, bold=bld, color=col, font=font)
    return tb


def add_card(
    slide, x, y, w, h, title, right_tag="", header_fill=C_SKY,
    title_color=C_NAVY, border_color=C_BORDER, body_fill=C_WHITE,
    title_size=13.5, tag_size=10.0
):
    """Add a framed academic content card with a 0.42 in light-blue header strip."""
    add_rect(slide, x, y, w, h, fill=body_fill, line=border_color, line_w=1.0)
    hh = 0.42
    add_rect(slide, x, y, w, hh, fill=header_fill, line=border_color, line_w=0.8)
    tw = w - (2.25 if right_tag else 0.22)
    add_textbox(
        slide, x + 0.12, y, tw, hh, title, size=title_size, bold=True,
        color=title_color, valign=MSO_ANCHOR.MIDDLE, margin=(0.02, 0.02, 0, 0)
    )
    if right_tag:
        add_textbox(
            slide, x + w - 2.22, y, 2.10, hh, right_tag, size=tag_size, bold=False,
            color=C_SUB, align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0.02, 0, 0)
        )


def add_quote_box(slide, x, y, w, h, tag, quote_text, accent=C_NAVY, bg=C_QUOTE, text_size=10.8):
    """Add a left-accented callout box for abstracts, mechanism notes, or caveats."""
    add_rect(slide, x, y, w, h, fill=bg, line=C_BORDER2, line_w=0.8)
    add_rect(slide, x, y, 0.08, h, fill=accent, line=None)
    add_rich_textbox(
        slide, x + 0.14, y + 0.04, w - 0.22, h - 0.08,
        [("【" + tag + "】 ", text_size, True, accent),
         (quote_text, text_size, False, C_DARK)],
        valign=MSO_ANCHOR.MIDDLE, line_spacing=1.24, margin=(0.02, 0.02, 0.01, 0.01)
    )


def add_badge_num(slide, x, y, num_str, size=0.35, bg=C_NAVY):
    shp = add_rect(slide, x, y, size, size, fill=bg, line=None, rounded=True)
    tf = shp.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    set_run(p.add_run(), num_str, size=11.0, bold=True, color=C_WHITE)


def add_arrow_right(slide, x, y, w=0.28, h=0.24, color=C_BLUE):
    shp = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x), Inches(y), Inches(w), Inches(h))
    shp.fill.solid()
    shp.fill.fore_color.rgb = color
    shp.line.fill.background()
    shp.shadow.inherit = False
    return shp


def add_arrow_down(slide, x, y, w=0.22, h=0.20, color=C_BLUE):
    shp = slide.shapes.add_shape(MSO_SHAPE.DOWN_ARROW, Inches(x), Inches(y), Inches(w), Inches(h))
    shp.fill.solid()
    shp.fill.fore_color.rgb = color
    shp.line.fill.background()
    shp.shadow.inherit = False
    return shp


def add_photo_box(slide, x, y, w, h, img_path, caption="", border=C_BORDER2, cap_h=0.30):
    """Frame a verified real-world photo cleanly with aspect-ratio preservation and bottom caption bar."""
    img_path = Path(img_path)
    add_rect(slide, x, y, w, h, fill=C_ICE, line=border, line_w=0.9)
    avail_h = h - (cap_h if caption else 0.06) - 0.08
    avail_w = w - 0.08
    with Image.open(img_path) as im:
        iw, ih = im.size
    scale = min(avail_w / iw, avail_h / ih)
    pw, ph = iw * scale, ih * scale
    px = x + 0.04 + (avail_w - pw) / 2.0
    py = y + 0.04 + (avail_h - ph) / 2.0
    slide.shapes.add_picture(str(img_path), Inches(px), Inches(py), width=Inches(pw), height=Inches(ph))
    if caption:
        add_rect(slide, x, y + h - cap_h, w, cap_h, fill=C_SKY, line=border, line_w=0.6)
        add_textbox(
            slide, x + 0.06, y + h - cap_h, w - 0.12, cap_h, caption,
            size=9.8, bold=False, color=C_NAVY, align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.MIDDLE, margin=(0.01, 0.01, 0, 0)
        )


def add_hbar_list(
    slide, x, y, w, items, max_val, row_h=0.44, label_w=1.85, val_w=1.10,
    bar_h=0.24, font_size=10.2
):
    """Draw 100% native editable horizontal bar list: [(label, numeric_val, display_str, color), ...]."""
    bar_max_w = w - label_w - val_w - 0.18
    cy = y
    for lbl, val, val_str, col in items:
        add_textbox(
            slide, x, cy, label_w, row_h, lbl, size=font_size, bold=True, color=C_DARK,
            align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0.08, 0, 0)
        )
        by = cy + (row_h - bar_h) / 2.0
        bx = x + label_w + 0.06
        add_rect(slide, bx, by, bar_max_w, bar_h, fill=C_TRACK, line=None, rounded=True)
        fw = max(0.08, bar_max_w * (val / max_val))
        add_rect(slide, bx, by, fw, bar_h, fill=col, line=None, rounded=True)
        add_textbox(
            slide, bx + bar_max_w + 0.08, cy, val_w, row_h, val_str, size=font_size,
            bold=True, color=col, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE, margin=(0.02, 0, 0, 0)
        )
        cy += row_h


def add_header_and_banner(slide, title, right_section, banner_segments, page_num, total_pages):
    """Draw standard 5-zone academic slide top chrome (title, rule, conclusion banner, clean page number)."""
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = C_WHITE

    add_textbox(
        slide, 0.32, 0.14, 10.10, 0.46, title, size=22.0, bold=True,
        color=C_NAVY, valign=MSO_ANCHOR.MIDDLE, margin=(0.02, 0, 0, 0)
    )
    add_textbox(
        slide, 10.45, 0.18, 2.56, 0.36, right_section, size=10.6, bold=False,
        color=C_SUB, align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE
    )
    add_rect(slide, 0.32, 0.63, 12.69, 0.03, fill=C_NAVY)

    add_rect(slide, 0.32, 0.73, 12.69, 0.46, fill=C_ICE, line=C_BORDER, line_w=0.9)
    add_rich_textbox(
        slide, 0.44, 0.73, 12.45, 0.46, banner_segments,
        align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0.02, 0.02, 0.01, 0.01)
    )

    # Clean navy page number only — zero gray footer/source text
    add_textbox(
        slide, 11.85, 7.22, 1.16, 0.24, f"{page_num:02d} / {total_pages:02d}",
        size=10.4, bold=True, color=C_NAVY, align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE
    )


def add_bottom_bar(slide, text, y=6.74, h=0.43, fill=C_NAVY, text_color=C_WHITE, size=13.2):
    add_rect(slide, 0.32, y, 12.69, h, fill=fill, line=None)
    add_textbox(
        slide, 0.42, y, 12.49, h, text, size=size, bold=True,
        color=text_color, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE
    )


def set_cell(
    cell, text, size=10.2, bold=False, color=C_DARK, bg=None,
    align=PP_ALIGN.CENTER, border_hex="B8CFE6", font=FONT_NAME
):
    """Style a single native PowerPoint table cell with crisp 0.75 pt blue-gray gridlines."""
    if bg is not None:
        cell.fill.solid()
        cell.fill.fore_color.rgb = bg
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = Inches(0.07)
    cell.margin_right = Inches(0.07)
    cell.margin_top = Inches(0.02)
    cell.margin_bottom = Inches(0.02)
    tf = cell.text_frame
    tf.word_wrap = True
    for idx, ln in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = 1.15
        set_run(p.add_run(), ln, size=size, bold=bold, color=color, font=font)
    tcPr = cell._tc.get_or_add_tcPr()
    for edge in ("lnL", "lnR", "lnT", "lnB"):
        old = tcPr.find(qn(f"a:{edge}"))
        if old is not None:
            tcPr.remove(old)
        ln = parse_xml(
            f'<a:{edge} xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            f'w="9525" cap="flat" cmpd="sng" algn="ctr">'
            f'<a:solidFill><a:srgbClr val="{border_hex}"/></a:solidFill>'
            f'</a:{edge}>'
        )
        tcPr.append(ln)


def add_styled_table(
    slide, x, y, col_widths, headers, rows, header_h=0.38, row_h=0.38,
    header_size=10.2, cell_size=9.8, highlight_rows=None, warn_rows=None,
    left_align_cols=(0,)
):
    """
    Create a complete native editable academic table.
    - highlight_rows / warn_rows: 1-based data row indices for teal/red semantic row highlights.
    """
    highlight_rows = set(highlight_rows or ())
    warn_rows = set(warn_rows or ())
    total_w = sum(col_widths)
    total_h = header_h + row_h * len(rows)
    tbl = slide.shapes.add_table(
        len(rows) + 1, len(headers), Inches(x), Inches(y), Inches(total_w), Inches(total_h)
    ).table
    for ci, cw in enumerate(col_widths):
        tbl.columns[ci].width = Inches(cw)
    tbl.rows[0].height = Inches(header_h)
    for ri in range(1, len(rows) + 1):
        tbl.rows[ri].height = Inches(row_h)

    for ci, ht in enumerate(headers):
        set_cell(tbl.cell(0, ci), ht, size=header_size, bold=True, color=C_WHITE, bg=C_NAVY)

    for ri, row in enumerate(rows, 1):
        is_hi = ri in highlight_rows
        is_warn = ri in warn_rows
        bg = C_TEAL_BG if is_hi else (C_RED_BG if is_warn else (C_WHITE if ri % 2 == 1 else C_ROW_ALT))
        for ci, val in enumerate(row):
            col = C_TEAL if (is_hi and ci in left_align_cols) else (
                C_RED if (is_warn and ci > 0) else (C_NAVY if ci == 0 else C_DARK)
            )
            set_cell(
                tbl.cell(ri, ci), str(val), size=cell_size,
                bold=(ci == 0 or is_hi or is_warn), color=col, bg=bg,
                align=PP_ALIGN.LEFT if ci in left_align_cols else PP_ALIGN.CENTER
            )
    return tbl
