"""Reusable slide helpers matching the 02.ML4DS.Data_de / NN course house style."""

from __future__ import annotations

import re
from pathlib import Path
from typing import Sequence

from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Pt

from build_pptx import TEMPLATE_PPTX, _drop_all_slides, _new_blank_slide, _rgb
from omml import (
    m_acc,
    m_bar,
    m_delim,
    m_frac,
    m_hat,
    m_nary,
    m_r,
    m_sqrt,
    m_sub,
    m_sub_sup,
    m_sup,
    m_txt,
    m_vec,
    wrap_a14_math,
    wrap_inline_vec,
)

# House palette (matching 02.ML4DS.Data_de & NN_Tag10_Autoencoder_Theorie_de)
NAVY = "003366"
BLUE = "5B9BD5"
DARK_BLUE = "2E75B6"
ORANGE = "ED7D31"
RED = "C00000"
SLATE = "44546A"
GREEN = "548235"
BLACK = "000000"
MUTED = "595959"
LIGHT_BG = "F4F7FB"
LIGHT_BORDER = "C9D6E5"
WARM_BG = "FDF4ED"
WARM_BORDER = "F2C7A5"

# Rich inline markup:
#   [[R:text]]   -> red (#C00000)
#   [[B:text]]   -> bold navy (#003366)
#   [[K:text]]   -> bold base color
#   [[C:text]]   -> monospace code (Menlo, #003366)
#   [[I:text]]   -> italic
#   [[SUB:text]] -> subscript
#   [[SUP:text]] -> superscript
#   [[VEC:x]]    -> inline OMML vector arrow
_TAG_RE = re.compile(r"\[\[(R|B|K|C|I|SUB|SUP|VEC):((?:(?!\[\[).)*?)\]\](?!\])")

# Bullet levels matching 02.ML4DS.Data_de.pptx exact EMUs
LEVEL_STYLE = {
    1: {"marL": 203200, "indent": -203200, "bullet": "■\t", "b_color": BLUE, "size": 19.0, "sb": 8.0},
    2: {"marL": 674116, "indent": -203200, "bullet": "❑\t", "b_color": ORANGE, "size": 17.0, "sb": 5.5},
    3: {"marL": 1134364, "indent": -203200, "bullet": "■\t", "b_color": BLUE, "size": 15.5, "sb": 4.5},
}

__all__ = [
    "BLACK",
    "BLUE",
    "DARK_BLUE",
    "GREEN",
    "LEVEL_STYLE",
    "LIGHT_BG",
    "LIGHT_BORDER",
    "MUTED",
    "NAVY",
    "ORANGE",
    "RED",
    "SLATE",
    "WARM_BG",
    "WARM_BORDER",
    "add_agenda_slide",
    "add_arrow",
    "add_bullets",
    "add_card",
    "add_cover_slide",
    "add_flow_cards",
    "add_footer",
    "add_formula_box",
    "add_picture",
    "add_styled_table",
    "add_thank_you_slide",
    "add_title",
    "init_presentation",
    "m_acc",
    "m_bar",
    "m_delim",
    "m_frac",
    "m_hat",
    "m_nary",
    "m_r",
    "m_sqrt",
    "m_sub",
    "m_sub_sup",
    "m_sup",
    "m_txt",
    "m_vec",
    "new_slide",
]


def init_presentation(template_pptx: Path = TEMPLATE_PPTX) -> Presentation:
    """Load the house template PPTX and drop all sample slides."""
    prs = Presentation(str(template_pptx))
    _drop_all_slides(prs)
    return prs


def new_slide(prs: Presentation):
    """Append a fresh blank slide (layout 8, Blank 0) with placeholders removed."""
    return _new_blank_slide(prs)


def add_title(slide, text: str, center: bool = False) -> None:
    """Add a standard 28 pt Calibri Light #003366 slide title."""
    tb = slide.shapes.add_textbox(Pt(53.2), Pt(20.5), Pt(855.0), Pt(44.8))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Pt(2)
    tf.margin_right = Pt(2)
    tf.margin_top = Pt(1)
    tf.margin_bottom = Pt(1)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER if center else PP_ALIGN.LEFT
    pPr = p._p.get_or_add_pPr()
    if pPr.find(qn("a:buNone")) is None:
        etree.SubElement(pPr, qn("a:buNone"))
    r = p.add_run()
    r.text = text
    r.font.name = "Calibri Light"
    r.font.size = Pt(28.0)
    r.font.bold = False
    r.font.color.rgb = _rgb(NAVY)


def add_footer(slide, page_num: int, source: str | None = None) -> None:
    """Add bottom source line and right-aligned slide number at y=513 pt."""
    if source:
        tb_s = slide.shapes.add_textbox(Pt(53.2), Pt(513.0), Pt(790.0), Pt(18.0))
        tf_s = tb_s.text_frame
        tf_s.word_wrap = False
        tf_s.margin_left = tf_s.margin_top = tf_s.margin_bottom = Pt(0)
        p_s = tf_s.paragraphs[0]
        pPr = p_s._p.get_or_add_pPr()
        if pPr.find(qn("a:buNone")) is None:
            etree.SubElement(pPr, qn("a:buNone"))
        rs = p_s.add_run()
        rs.text = source
        rs.font.name = "Calibri Light"
        rs.font.size = Pt(9.5)
        rs.font.color.rgb = _rgb(MUTED)

    tb_n = slide.shapes.add_textbox(Pt(882.0), Pt(513.0), Pt(42.0), Pt(18.0))
    tf_n = tb_n.text_frame
    tf_n.word_wrap = False
    tf_n.margin_right = tf_n.margin_top = tf_n.margin_bottom = Pt(0)
    p_n = tf_n.paragraphs[0]
    p_n.alignment = PP_ALIGN.RIGHT
    pPr = p_n._p.get_or_add_pPr()
    if pPr.find(qn("a:buNone")) is None:
        etree.SubElement(pPr, qn("a:buNone"))
    rn = p_n.add_run()
    rn.text = str(page_num)
    rn.font.name = "Calibri Light"
    rn.font.size = Pt(9.5)
    rn.font.color.rgb = _rgb("666666")


def _emit_rich_runs(p, markup: str, base_size_pt: float, base_color: str = BLACK) -> None:
    """Parse [[TAG:...]] inline markup into styled pptx runs and inline OMML math."""
    pPr = p._p.get_or_add_pPr()
    if pPr.find(qn("a:defRPr")) is None:
        def_rpr = etree.SubElement(pPr, qn("a:defRPr"), sz=str(int(round(base_size_pt * 100))))
        etree.SubElement(def_rpr, qn("a:latin"), typeface="Calibri Light")

    def add_text_run(txt: str, kind: str | None = None) -> None:
        if not txt:
            return
        r = p.add_run()
        r.text = txt
        r.font.name = "Menlo" if kind == "C" else "Calibri Light"
        sz = max(9.0, base_size_pt - 1.5) if kind == "C" else base_size_pt
        r.font.size = Pt(sz)
        if kind == "R":
            r.font.color.rgb = _rgb(RED)
            r.font.bold = False
        elif kind == "B":
            r.font.color.rgb = _rgb(NAVY)
            r.font.bold = True
        elif kind == "K":
            r.font.color.rgb = _rgb(base_color)
            r.font.bold = True
        elif kind == "C":
            r.font.color.rgb = _rgb(NAVY)
        elif kind == "I":
            r.font.color.rgb = _rgb(base_color)
            r.font.italic = True
        elif kind == "SUB":
            r.font.color.rgb = _rgb(base_color)
            r._r.get_or_add_rPr().set("baseline", "-25000")
        elif kind == "SUP":
            r.font.color.rgb = _rgb(base_color)
            r._r.get_or_add_rPr().set("baseline", "30000")
        else:
            r.font.color.rgb = _rgb(base_color)

    pos = 0
    for m in _TAG_RE.finditer(markup):
        if m.start() > pos:
            add_text_run(markup[pos:m.start()], None)
        kind, content = m.group(1), m.group(2)
        if kind == "VEC":
            p._p.append(etree.fromstring(wrap_inline_vec(content)))
        else:
            add_text_run(content, kind)
        pos = m.end()
    if pos < len(markup):
        add_text_run(markup[pos:], None)


def add_bullets(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    items: list[tuple[int, str]] | list[tuple[int, str, float]],
    font_scale: float = 1.0,
    line_spacing: float = 1.12,
    l1_size: float | None = None,
    l2_size: float | None = None,
    l3_size: float | None = None,
) -> None:
    """Add formatted bullet paragraphs matching the 02.ML4DS.Data_de hierarchy."""
    tb = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Pt(2)
    tf.margin_right = Pt(2)
    tf.margin_top = Pt(1)
    tf.margin_bottom = Pt(1)

    size_override = {1: l1_size, 2: l2_size, 3: l3_size}
    for idx, item in enumerate(items):
        lvl = item[0]
        text = item[1]
        custom_sb = item[2] if len(item) > 2 else None
        st = LEVEL_STYLE[lvl]
        txt_sz = round((size_override[lvl] or st["size"]) * font_scale, 1)
        bul_sz = max(9.0, round(txt_sz * 0.72, 1))

        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.line_spacing = line_spacing
        pPr = p._p.get_or_add_pPr()
        if pPr.find(qn("a:buNone")) is None:
            etree.SubElement(pPr, qn("a:buNone"))

        if lvl > 0:
            pPr.set("marL", str(st["marL"]))
            pPr.set("indent", str(st["indent"]))
            br = p.add_run()
            br.text = st["bullet"]
            br.font.name = "Arial"
            br.font.size = Pt(bul_sz)
            br.font.color.rgb = _rgb(st["b_color"])

        if idx > 0:
            sb = custom_sb if custom_sb is not None else st["sb"] * font_scale
            if sb > 0:
                p.space_before = Pt(round(sb, 1))

        _emit_rich_runs(p, text, txt_sz, BLACK)


def add_formula_box(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    omath_inner: str,
    font_size_pt: float = 17.5,
    align: str = "ctr",
    card: bool = True,
    card_fill: str = LIGHT_BG,
    card_border: str = LIGHT_BORDER,
) -> None:
    """Add an optional rounded callout card containing a native OOXML display equation."""
    if card:
        rect = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Pt(x), Pt(y), Pt(w), Pt(h))
        rect.adjustments[0] = 0.08
        rect.fill.solid()
        rect.fill.fore_color.rgb = _rgb(card_fill)
        rect.line.color.rgb = _rgb(card_border)
        rect.line.width = Pt(1.0)

    tb = slide.shapes.add_textbox(Pt(x + 6), Pt(y + 2), Pt(w - 12), Pt(h - 4))
    tf = tb.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = Pt(2)
    tf.margin_top = tf.margin_bottom = Pt(1)
    p = tf.paragraphs[0]
    p_el = p._p
    for child in list(p_el):
        if child.tag != qn("a:pPr"):
            p_el.remove(child)
    pPr = p_el.find(qn("a:pPr"))
    if pPr is None:
        pPr = etree.SubElement(p_el, qn("a:pPr"))
    pPr.set("algn", align)
    defRPr = etree.SubElement(pPr, qn("a:defRPr"), sz=str(int(round(font_size_pt * 100))))
    etree.SubElement(defRPr, qn("a:latin"), typeface="Cambria Math")
    p_el.append(etree.fromstring(wrap_a14_math(omath_inner)))


def add_card(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    title: str,
    lines: list[str],
    fill_hex: str = LIGHT_BG,
    border_hex: str = DARK_BLUE,
    title_color: str = NAVY,
    title_size: float = 15.0,
    body_size: float = 13.5,
    center: bool = False,
) -> None:
    """Add a rounded info/highlight card with a bold title and rich-formatted lines."""
    rect = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Pt(x), Pt(y), Pt(w), Pt(h))
    rect.adjustments[0] = 0.08
    rect.fill.solid()
    rect.fill.fore_color.rgb = _rgb(fill_hex)
    rect.line.color.rgb = _rgb(border_hex)
    rect.line.width = Pt(1.25)

    tb = slide.shapes.add_textbox(Pt(x + 8), Pt(y + 6), Pt(w - 16), Pt(h - 12))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.margin_left = tf.margin_right = Pt(3)
    tf.margin_top = tf.margin_bottom = Pt(2)

    p0 = tf.paragraphs[0]
    p0.alignment = PP_ALIGN.CENTER if center else PP_ALIGN.LEFT
    pPr0 = p0._p.get_or_add_pPr()
    if pPr0.find(qn("a:buNone")) is None:
        etree.SubElement(pPr0, qn("a:buNone"))
    r0 = p0.add_run()
    r0.text = title
    r0.font.name = "Calibri Light"
    r0.font.size = Pt(title_size)
    r0.font.bold = True
    r0.font.color.rgb = _rgb(title_color)

    for line in lines:
        p = tf.add_paragraph()
        p.alignment = PP_ALIGN.CENTER if center else PP_ALIGN.LEFT
        p.space_before = Pt(3.5)
        p.line_spacing = 1.12
        pPr = p._p.get_or_add_pPr()
        if pPr.find(qn("a:buNone")) is None:
            etree.SubElement(pPr, qn("a:buNone"))
        _emit_rich_runs(p, line, body_size, BLACK)


def add_arrow(slide, x: float, y: float, w: float = 20.0, h: float = 18.0, color_hex: str = BLUE) -> None:
    """Add a borderless right-pointing connector arrow."""
    arr = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Pt(x), Pt(y), Pt(w), Pt(h))
    arr.fill.solid()
    arr.fill.fore_color.rgb = _rgb(color_hex)
    arr.line.fill.background()


def add_flow_cards(
    slide,
    x: float,
    y: float,
    card_w: float,
    card_h: float,
    cards: Sequence[tuple[str, list[str], str, str, str]],
    gap: float = 29.0,
    title_size: float = 14.0,
    body_size: float = 12.8,
    arrow_color: str = BLUE,
) -> None:
    """Lay out a horizontal pipeline strip of centered cards connected by right arrows."""
    cx = x
    arrow_w = max(10.0, gap - 10.0)
    arrow_h = 18.0
    arrow_y = y + (card_h - arrow_h) / 2.0
    for idx, (tit, sublines, fl, brd, tcol) in enumerate(cards):
        add_card(
            slide, cx, y, card_w, card_h, tit, sublines,
            fill_hex=fl, border_hex=brd, title_color=tcol,
            title_size=title_size, body_size=body_size, center=True,
        )
        if idx < len(cards) - 1:
            add_arrow(slide, cx + card_w + (gap - arrow_w) / 2.0, arrow_y, arrow_w, arrow_h, arrow_color)
        cx += card_w + gap


def add_picture(slide, img_path: Path, x: float, y: float, w: float, h: float | None = None) -> None:
    """Insert a raster figure scaled to width w (or exact w x h) in pt."""
    if h is None:
        slide.shapes.add_picture(str(img_path), Pt(x), Pt(y), width=Pt(w))
    else:
        slide.shapes.add_picture(str(img_path), Pt(x), Pt(y), width=Pt(w), height=Pt(h))


def _set_cell_borders(cell, border_hex: str = "D0D7DE", width_emu: int = 6350) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    # Keep OOXML schema order: lnL, lnR, lnT, lnB BEFORE fill properties!
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        old = tcPr.find(qn(tag))
        if old is not None:
            tcPr.remove(old)
    solid_fill_idx = None
    for idx, child in enumerate(list(tcPr)):
        if child.tag in (qn("a:noFill"), qn("a:solidFill"), qn("a:gradFill"), qn("a:pattFill")):
            solid_fill_idx = idx
            break

    ln_elements = []
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        ln = etree.Element(qn(tag), w=str(width_emu), cap="flat", cmpd="sng", algn="ctr")
        sf = etree.SubElement(ln, qn("a:solidFill"))
        etree.SubElement(sf, qn("a:srgbClr"), val=border_hex)
        ln_elements.append(ln)

    if solid_fill_idx is None:
        for ln in ln_elements:
            tcPr.append(ln)
    else:
        for offset, ln in enumerate(ln_elements):
            tcPr.insert(solid_fill_idx + offset, ln)


def add_styled_table(
    slide,
    x: float,
    y: float,
    col_widths: list[float],
    row_heights: list[float],
    rows: list[list[str]],
    col_aligns: list[str] | None = None,
    font_size_pt: float = 12.5,
    header_size_pt: float | None = None,
    highlight_cells: dict[tuple[int, int], tuple[str, str, bool]] | None = None,
    monospace_cols: set[int] | None = None,
) -> None:
    """Add a styled native PowerPoint table with navy header, zebra shading, and thin borders."""
    n_rows = len(rows)
    n_cols = len(col_widths)
    total_w = sum(col_widths)
    total_h = sum(row_heights)
    shape = slide.shapes.add_table(n_rows, n_cols, Pt(x), Pt(y), Pt(total_w), Pt(total_h))
    ptbl = shape.table
    for c_i, cw in enumerate(col_widths):
        ptbl.columns[c_i].width = Pt(cw)
    for r_i, rh in enumerate(row_heights):
        ptbl.rows[r_i].height = Pt(rh)

    for r_i, row in enumerate(rows):
        is_hdr = r_i == 0
        for c_i, txt in enumerate(row):
            cell = ptbl.cell(r_i, c_i)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Pt(4)
            cell.margin_right = Pt(4)
            cell.margin_top = Pt(2)
            cell.margin_bottom = Pt(2)

            bg_hex = NAVY if is_hdr else ("F4F7FB" if r_i % 2 == 1 else "FFFFFF")
            fg_hex = "FFFFFF" if is_hdr else BLACK
            bold = is_hdr

            if highlight_cells and (r_i, c_i) in highlight_cells:
                bg_hex, fg_hex, bold = highlight_cells[(r_i, c_i)]

            _set_cell_borders(cell)
            cell.fill.solid()
            cell.fill.fore_color.rgb = _rgb(bg_hex)

            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            align = "ctr" if is_hdr else (col_aligns[c_i] if col_aligns else "l")
            p.alignment = PP_ALIGN.CENTER if align == "ctr" else (PP_ALIGN.RIGHT if align == "r" else PP_ALIGN.LEFT)
            pPr = p._p.get_or_add_pPr()
            if pPr.find(qn("a:buNone")) is None:
                etree.SubElement(pPr, qn("a:buNone"))

            r = p.add_run()
            r.text = txt
            use_mono = (not is_hdr) and monospace_cols and (c_i in monospace_cols)
            r.font.name = "Menlo" if use_mono else "Calibri Light"
            sz = (header_size_pt or font_size_pt) if is_hdr else (font_size_pt - 1.0 if use_mono else font_size_pt)
            r.font.size = Pt(sz)
            r.font.bold = bold
            r.font.color.rgb = _rgb(fg_hex)


def add_cover_slide(
    prs: Presentation,
    series_title: str,
    course_title: str,
    subtitle: str | None = None,
    author: str = "Roman Krawtschenko",
) -> None:
    """Add a house-style cover slide."""
    slide = new_slide(prs)
    tb1 = slide.shapes.add_textbox(Pt(148.0), Pt(128.0), Pt(740.0), Pt(65.0))
    tf1 = tb1.text_frame
    tf1.word_wrap = True
    p1 = tf1.paragraphs[0]
    r1 = p1.add_run()
    r1.text = series_title
    r1.font.name = "Calibri Light"
    r1.font.size = Pt(42.0)
    r1.font.color.rgb = _rgb(BLACK)

    tb2 = slide.shapes.add_textbox(Pt(162.0), Pt(218.0), Pt(740.0), Pt(220.0))
    tf2 = tb2.text_frame
    tf2.word_wrap = True

    p_sub = tf2.paragraphs[0]
    rs = p_sub.add_run()
    rs.text = course_title
    rs.font.name = "Calibri Light"
    rs.font.size = Pt(28.0)
    rs.font.bold = True
    rs.font.color.rgb = _rgb(NAVY)

    if subtitle:
        p_tag = tf2.add_paragraph()
        p_tag.space_before = Pt(12)
        rt = p_tag.add_run()
        rt.text = subtitle
        rt.font.name = "Calibri Light"
        rt.font.size = Pt(18.0)
        rt.font.color.rgb = _rgb(SLATE)

    tf2.add_paragraph()

    p_auth = tf2.add_paragraph()
    p_auth.space_before = Pt(10)
    ra = p_auth.add_run()
    ra.text = author
    ra.font.name = "Calibri Light"
    ra.font.size = Pt(22.0)
    ra.font.color.rgb = _rgb(BLACK)


def add_agenda_slide(
    prs: Presentation,
    page_num: int,
    active_idx: int | None,
    items: Sequence[str],
    footer_text: str | None = None,
) -> None:
    """Add an Übersicht agenda slide matching 02.ML4DS.Data_de (#44546A outline frame)."""
    slide = new_slide(prs)
    add_title(slide, "Übersicht", center=True)

    y0 = 114.0
    step = 44.0
    if active_idx is not None:
        box = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Pt(47.3),
            Pt(y0 + active_idx * step - 2.0),
            Pt(865.3),
            Pt(39.0),
        )
        box.adjustments[0] = 0.14
        box.fill.background()
        box.line.color.rgb = _rgb(SLATE)
        box.line.width = Pt(1.5)

    for idx, label in enumerate(items):
        tb = slide.shapes.add_textbox(Pt(66.7), Pt(y0 + idx * step), Pt(828.0), Pt(35.0))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = Pt(2)
        tf.margin_right = Pt(2)
        tf.margin_top = Pt(0)
        tf.margin_bottom = Pt(0)
        p = tf.paragraphs[0]
        pPr = p._p.get_or_add_pPr()
        if pPr.find(qn("a:buNone")) is None:
            etree.SubElement(pPr, qn("a:buNone"))
        pPr.set("marL", str(LEVEL_STYLE[1]["marL"]))
        pPr.set("indent", str(LEVEL_STYLE[1]["indent"]))

        br = p.add_run()
        br.text = "■\t"
        br.font.name = "Arial"
        br.font.size = Pt(16.6)
        br.font.color.rgb = _rgb(BLUE)

        tr = p.add_run()
        tr.text = label
        tr.font.name = "Calibri Light"
        tr.font.size = Pt(23.0)
        is_active = active_idx == idx
        tr.font.bold = is_active
        tr.font.color.rgb = _rgb(NAVY if is_active else BLACK)

    add_footer(slide, page_num, footer_text)


def add_thank_you_slide(
    prs: Presentation,
    title: str = "Vielen Dank",
    subtitle: str = "Fragen/Feedback/Wünsche?",
) -> None:
    """Add the centered closing Thank-You slide matching the course style."""
    slide = new_slide(prs)
    tb1 = slide.shapes.add_textbox(Pt(47.0), Pt(58.6), Pt(866.0), Pt(52.0))
    tf1 = tb1.text_frame
    p1 = tf1.paragraphs[0]
    p1.alignment = PP_ALIGN.CENTER
    pPr1 = p1._p.get_or_add_pPr()
    etree.SubElement(pPr1, qn("a:buNone"))
    r1 = p1.add_run()
    r1.text = title
    r1.font.name = "Calibri Light"
    r1.font.size = Pt(32.0)
    r1.font.color.rgb = _rgb(NAVY)

    tb2 = slide.shapes.add_textbox(Pt(262.0), Pt(285.0), Pt(436.0), Pt(50.0))
    tf2 = tb2.text_frame
    p2 = tf2.paragraphs[0]
    p2.alignment = PP_ALIGN.CENTER
    pPr2 = p2._p.get_or_add_pPr()
    etree.SubElement(pPr2, qn("a:buNone"))
    r2 = p2.add_run()
    r2.text = subtitle
    r2.font.name = "Calibri Light"
    r2.font.size = Pt(28.0)
    r2.font.color.rgb = _rgb(BLACK)
