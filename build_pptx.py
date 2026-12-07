"""Reconstruct an editable German PPTX deck from translated SlideData using HC_DE template."""

from __future__ import annotations

import re
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

from extract_pdf import FormulaBoxData, ParagraphData, RunData, SlideData, TableData, TextBoxData
from omml import wrap_a14_math, wrap_inline_vec

TEMPLATE_PPTX = Path(
    "/Users/roman/Dropbox/My_businesses/educx/Moduldokumentationen/"
    "ML_Vorlesungen für Tag 1 bis 15_Roman/ML_Hierarchical_clustering_Theorie/"
    "UnsupervisedLearning.Clustering(Hiearchical-based) de.pptx"
)

COVER_SUBTITLES = {
    "09.Reg": "Kurs: Maschinelles Lernen – Regression & Regularisierung",
    "02.Data": "Kurs: Maschinelles Lernen – Daten",
}

_VEC_RE = re.compile(r"\[\[VEC:([^\]]+)\]\]")


def _rgb(hex_str: str) -> RGBColor:
    h = (hex_str or "000000").strip().lstrip("#")
    if len(h) != 6:
        h = "000000"
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _drop_all_slides(prs: Presentation) -> None:
    sldIdLst = prs.slides._sldIdLst
    for sldId in list(sldIdLst):
        rId = sldId.rId
        prs.part.drop_rel(rId)
        sldIdLst.remove(sldId)


def _new_blank_slide(prs: Presentation):
    slide = prs.slides.add_slide(prs.slide_layouts[8])  # Blank 0
    for ph in list(slide.placeholders):
        sp = ph._element
        sp.getparent().remove(sp)
    return slide


def _build_cover_slide(prs: Presentation, deck_key: str) -> None:
    slide = _new_blank_slide(prs)
    tb1 = slide.shapes.add_textbox(Pt(148.0), Pt(137.0), Pt(720.0), Pt(65.0))
    tf1 = tb1.text_frame
    tf1.word_wrap = True
    p1 = tf1.paragraphs[0]
    r1 = p1.add_run()
    r1.text = "Vorlesung: Maschinelles Lernen"
    r1.font.name = "Calibri Light"
    r1.font.size = Pt(42)
    r1.font.color.rgb = _rgb("000000")

    tb2 = slide.shapes.add_textbox(Pt(162.0), Pt(235.0), Pt(720.0), Pt(200.0))
    tf2 = tb2.text_frame
    tf2.word_wrap = True
    p_sub = tf2.paragraphs[0]
    rs = p_sub.add_run()
    rs.text = COVER_SUBTITLES.get(deck_key, "Kurs: Maschinelles Lernen")
    rs.font.name = "Calibri Light"
    rs.font.size = Pt(28)
    rs.font.bold = True
    rs.font.color.rgb = _rgb("003366")

    tf2.add_paragraph()  # spacer

    p_auth = tf2.add_paragraph()
    ra = p_auth.add_run()
    ra.text = "Roman Krawtschenko"
    ra.font.name = "Calibri Light"
    ra.font.size = Pt(22)
    ra.font.color.rgb = _rgb("000000")


def _compute_textbox_rect(
    tb: TextBoxData,
    all_tbs: list[TextBoxData],
    slide: SlideData,
) -> tuple[float, float, float, float]:
    """Compute generous non-overlapping (x0, top, width, height) in pt for German expansion."""
    if tb.role == "title":
        x0 = max(40.0, tb.x0 - 2.0)
        top = max(14.0, tb.top - 4.0)
        w = min(885.0, slide.width_pt - x0 - 22.0)
        h = max(44.0, tb.bottom - tb.top + 14.0)
        return x0, top, w, h

    if tb.role == "label" and tb.rotation_deg != 0.0:
        cx = (tb.x0 + tb.x1) / 2.0
        cy = (tb.top + tb.bottom) / 2.0
        span_w = max(24.0, tb.x1 - tb.x0 + 16.0)
        if len(tb.paragraphs) > 1 and tb.rotation_deg < 0:
            # Multi-line -90° boxes (e.g. KDD stage columns) are bottom-anchored; expand only upward
            top_limit = 96.0
            for other in all_tbs:
                if other is tb or other.role == "title" or other.rotation_deg != 0.0:
                    continue
                if other.bottom < tb.top + 4.0 and min(tb.x1, other.x1) > max(tb.x0, other.x0) - 4.0:
                    top_limit = max(top_limit, other.bottom + 4.0)
            vis_bot = min(slide.height_pt - 36.0, tb.bottom + 2.0)
            vis_top = max(top_limit, min(tb.top - 22.0, vis_bot - 60.0))
            span_h = max(60.0, vis_bot - vis_top)
            cy = (vis_top + vis_bot) / 2.0
        else:
            span_h = max(60.0, tb.bottom - tb.top + 28.0)
        # In PowerPoint, a rotated textbox swaps visual width/height after ±90° rotation
        return cx - span_h / 2.0, cy - span_w / 2.0, span_h, span_w

    x0 = tb.x0
    top = max(8.0, tb.top - 2.0)
    raw_w = max(28.0, tb.x1 - tb.x0)
    raw_h = max(20.0, tb.bottom - tb.top)

    # Find nearest obstacles (other textboxes, tables, formulas, or right-side graphics) vertically overlapping this box
    right_limit = slide.width_pt - 24.0
    left_limit = 16.0
    for other in all_tbs:
        if other is tb or other.role == "title":
            continue
        if not (other.bottom < tb.top + 3 or other.top > tb.bottom - 3):
            if other.x0 > tb.x1 + 8.0:
                right_limit = min(right_limit, other.x0 - 8.0)
            elif other.x1 < tb.x0 - 8.0:
                left_limit = max(left_limit, other.x1 + 8.0)
    for tbl in slide.tables:
        if not (tbl.bottom < tb.top + 3 or tbl.top > tb.bottom - 3):
            if tbl.x0 > tb.x1 + 8.0:
                right_limit = min(right_limit, tbl.x0 - 8.0)
            elif tbl.x1 < tb.x0 - 8.0:
                left_limit = max(left_limit, tbl.x1 + 8.0)
    for fb in slide.formulas:
        if not (fb.bottom < tb.top + 3 or fb.top > tb.bottom - 3):
            if fb.x0 > tb.x1 + 8.0:
                right_limit = min(right_limit, fb.x0 - 8.0)
            elif fb.x1 < tb.x0 - 8.0:
                left_limit = max(left_limit, fb.x1 + 8.0)
    for gf in slide.graphics:
        if not (gf.top + gf.height < tb.top + 3 or gf.top > tb.bottom - 3):
            # Ignore a graphic that encloses this textbox as its background
            if gf.x0 - 5.0 <= tb.x0 and tb.x1 <= gf.x0 + gf.width + 5.0:
                continue
            if gf.x0 > tb.x0 + 30.0 and gf.x0 >= tb.x1 - 16.0:
                right_limit = min(right_limit, gf.x0 - 8.0)

    is_short_label = (
        len(tb.paragraphs) == 1
        and tb.paragraphs[0].bullet_char is None
        and raw_w < 240.0
    )
    if is_short_label:
        txt = "".join(r.text for r in tb.paragraphs[0].runs)
        sz = tb.paragraphs[0].runs[0].size_pt if tb.paragraphs[0].runs else 14.0
        est_w = max(raw_w * 1.25 + 16.0, len(txt) * sz * 0.56 + 24.0)
        if raw_w < 150.0:
            # Expand symmetrically around center for diagram/badge labels so they stay centered
            cx = (tb.x0 + tb.x1) / 2.0
            max_sym_w = min(2 * (cx - left_limit), 2 * (right_limit - cx))
            w = min(max_sym_w, est_w) if max_sym_w >= raw_w else min(right_limit - x0, est_w)
            x0 = max(left_limit, cx - w / 2.0)
        else:
            w = min(right_limit - x0, est_w)
    elif tb.x0 < 150.0:
        # Allow wide expansion up to right_limit (e.g. single-line bullet above a centered equation)
        w = min(right_limit - x0, max(raw_w * 1.32 + 30.0, raw_w + 60.0))
    else:
        w = min(right_limit - x0, max(raw_w * 1.25 + 20.0, 58.0))

    w = max(36.0, min(w, slide.width_pt - x0 - 10.0))
    h = max(raw_h + 16.0, 26.0)
    return x0, top, w, h


def _estimate_fit_scale(tb: TextBoxData, w: float, top: float, slide: SlideData) -> float:
    """If a body box sits above a formula/table/graphic/other box, gently shrink font if German wraps taller."""
    if tb.role != "body" or tb.rotation_deg != 0.0:
        return 1.0
    # Find nearest obstacle strictly below tb.top that overlaps horizontally with [tb.x0, tb.x0 + w]
    bottom_limit = slide.height_pt - 34.0
    x1 = tb.x0 + w
    for other in slide.text_boxes:
        if other is tb or other.role == "title":
            continue
        if other.top > tb.top + 8.0 and min(x1, other.x1) > max(tb.x0, other.x0) + 6.0:
            bottom_limit = min(bottom_limit, other.top - 4.0)
    for tbl in slide.tables:
        if tbl.top > tb.top + 8.0 and min(x1, tbl.x1) > max(tb.x0, tbl.x0) + 6.0:
            bottom_limit = min(bottom_limit, tbl.top - 4.0)
    for fb in slide.formulas:
        if fb.top > tb.top + 8.0 and min(x1, fb.x1) > max(tb.x0, fb.x0) + 6.0:
            bottom_limit = min(bottom_limit, fb.top - 3.0)
    for gf in slide.graphics:
        if gf.x0 - 5.0 <= tb.x0 and tb.x1 <= gf.x0 + gf.width + 5.0:
            continue
        if gf.top > tb.top + 8.0 and min(x1, gf.x0 + gf.width) > max(tb.x0, gf.x0) + 6.0:
            bottom_limit = min(bottom_limit, gf.top - 4.0)

    avail_h = bottom_limit - top
    if avail_h <= 18.0:
        return 1.0

    def est_h(scale: float) -> float:
        total = 4.0
        for p_i, pa in enumerate(tb.paragraphs):
            sz = (pa.runs[0].size_pt if pa.runs else 16.0) * scale
            indent = pa.indent_pt + (16.0 if pa.bullet_char else 0.0)
            usable_w = max(30.0, w - indent - 6.0)
            txt = "".join(r.text for r in pa.runs)
            chars_per_line = max(8.0, usable_w / max(4.5, sz * 0.47))
            n_lines = max(1, int((len(txt) + chars_per_line - 1) // chars_per_line))
            sb = pa.space_before_pt * scale if p_i > 0 else 0.0
            if p_i > 0 and pa.bullet_char is not None and sb < 4.0:
                sb = 4.0 * scale
            total += sb + n_lines * (sz * 1.24)
        return total

    if est_h(1.0) <= avail_h:
        return 1.0
    for s in (0.95, 0.90, 0.85, 0.80):
        if est_h(s) <= avail_h:
            return s
    return 0.80


def _append_run(p, text: str, proto: RunData, override_color: str | None = None, is_title: bool = False, font_scale: float = 1.0) -> None:
    if not text:
        return
    r = p.add_run()
    r.text = text
    r.font.name = proto.font or "Calibri Light"
    r.font.size = Pt(max(9.0, round(proto.size_pt * font_scale, 1)))
    r.font.bold = proto.bold
    r.font.italic = proto.italic
    r.font.color.rgb = _rgb(override_color or ("003366" if is_title and proto.color_hex == "000000" else proto.color_hex))
    if proto.baseline != 0:
        r._r.get_or_add_rPr().set("baseline", str(proto.baseline))
    if proto.link:
        r.hyperlink.address = proto.link


def _add_paragraph_content(p, pa: ParagraphData, base_indent_pt: float, is_title: bool = False, font_scale: float = 1.0) -> None:
    pPr = p._p.get_or_add_pPr()
    # Explicitly disable PowerPoint auto-bullets inherited from layout
    if pPr.find(qn("a:buNone")) is None:
        etree.SubElement(pPr, qn("a:buNone"))

    if pa.bullet_char:
        # Hanging indent so wrapped lines align cleanly under the text start
        hang_pt = 16.0
        mar_l = int(round((pa.indent_pt + hang_pt) * 12700))
        ind = -int(round(hang_pt * 12700))
        pPr.set("marL", str(mar_l))
        pPr.set("indent", str(ind))
        first_run = pa.runs[0] if pa.runs else RunData(text="")
        b_sz = max(9.0, first_run.size_pt * font_scale * 0.72)
        br = p.add_run()
        br.text = f"{pa.bullet_char}\t"
        br.font.name = "Arial"
        br.font.size = Pt(b_sz)
        br.font.color.rgb = _rgb(pa.bullet_color_hex or "003366")
    elif pa.indent_pt > 2.0:
        pPr.set("marL", str(int(round(pa.indent_pt * 12700))))

    if pa.space_before_pt > 0:
        p.space_before = Pt(round(pa.space_before_pt * font_scale, 1))

    for rd in pa.runs:
        if "[[VEC:" in rd.text:
            pos = 0
            for m in _VEC_RE.finditer(rd.text):
                if m.start() > pos:
                    _append_run(p, rd.text[pos:m.start()], rd, is_title=is_title, font_scale=font_scale)
                math_el = etree.fromstring(wrap_inline_vec(m.group(1)))
                p._p.append(math_el)
                pos = m.end()
            if pos < len(rd.text):
                _append_run(p, rd.text[pos:], rd, is_title=is_title, font_scale=font_scale)
        else:
            _append_run(p, rd.text, rd, is_title=is_title, font_scale=font_scale)


def _fit_table_row_font_sizes(tbl: TableData) -> list[float]:
    """Compute a uniform font size per row so cells don't wrap mid-word or overflow row height."""
    n_cols = len(tbl.col_widths_pt)
    min_cw = min(tbl.col_widths_pt) if tbl.col_widths_pt else 60.0
    pad_w = 4.0 if min_cw < 42.0 else 6.0
    row_sizes: list[float] = []
    for r_i, row in enumerate(tbl.rows):
        rh = tbl.row_heights_pt[r_i] if r_i < len(tbl.row_heights_pt) else 18.0
        base_sz = max((c.size_pt for c in row[:n_cols]), default=11.0)
        sz = base_sz
        if rh < 18.5:
            sz = min(sz, max(6.5, (rh - 1.5) * 0.70))
        single_line_row = (rh < 18.5) or (r_i == 0 and rh < base_sz * 1.65)
        for c_i, cell_data in enumerate(row[:n_cols]):
            cw = tbl.col_widths_pt[c_i]
            avail_w = max(12.0, cw - pad_w)
            txt = cell_data.text.strip()
            if not txt:
                continue
            longest_tok = max((len(w) for w in txt.split()), default=1)
            max_tok_sz = avail_w / (longest_tok * 0.62)
            sz = min(sz, max_tok_sz)
            if single_line_row:
                max_line_sz = avail_w / (len(txt) * 0.56)
                sz = min(sz, max_line_sz)
        row_sizes.append(round(max(6.5, sz), 1))
    return row_sizes


def _add_table(slide, tbl: TableData) -> None:
    n_rows = len(tbl.rows)
    n_cols = len(tbl.col_widths_pt)
    if n_rows == 0 or n_cols == 0:
        return
    w_pt = sum(tbl.col_widths_pt)
    h_pt = sum(tbl.row_heights_pt)
    shape = slide.shapes.add_table(n_rows, n_cols, Pt(tbl.x0), Pt(tbl.top), Pt(w_pt), Pt(h_pt))
    ptbl = shape.table
    for c_i, cw in enumerate(tbl.col_widths_pt):
        ptbl.columns[c_i].width = Pt(cw)
    for r_i, rh in enumerate(tbl.row_heights_pt):
        ptbl.rows[r_i].height = Pt(max(14.0, rh))

    row_sizes = _fit_table_row_font_sizes(tbl)
    for r_i, row in enumerate(tbl.rows):
        fit_sz = row_sizes[r_i]
        for c_i, cell_data in enumerate(row):
            if c_i >= n_cols:
                break
            cell = ptbl.cell(r_i, c_i)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            lr_pad = 0.5 if min(tbl.col_widths_pt, default=60.0) < 42.0 else 1.5
            cell.margin_left = Pt(lr_pad)
            cell.margin_right = Pt(lr_pad)
            cell.margin_top = Pt(0.5)
            cell.margin_bottom = Pt(0.5)
            if cell_data.fill_hex:
                cell.fill.solid()
                cell.fill.fore_color.rgb = _rgb(cell_data.fill_hex)
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if cell_data.align == "ctr" else PP_ALIGN.LEFT
            r = p.add_run()
            r.text = cell_data.text
            r.font.name = "Calibri Light"
            r.font.size = Pt(min(cell_data.size_pt, fit_sz))
            r.font.bold = cell_data.bold
            r.font.color.rgb = _rgb(cell_data.color_hex)


def _add_formula_box(slide, fb: FormulaBoxData) -> None:
    x0 = max(4.0, fb.x0 - 6.0)
    top = max(4.0, fb.top - 1.0)
    w = max(80.0, fb.x1 - fb.x0 + 20.0)
    h = max(36.0, fb.bottom - fb.top + 14.0)
    tb = slide.shapes.add_textbox(Pt(x0), Pt(top), Pt(w), Pt(h))
    tf = tb.text_frame
    tf.word_wrap = False
    tf.margin_left = Pt(2)
    tf.margin_right = Pt(2)
    tf.margin_top = Pt(1)
    tf.margin_bottom = Pt(1)
    p = tf.paragraphs[0]
    p_el = p._p
    # Remove any default <a:r>
    for child in list(p_el):
        if child.tag != qn("a:pPr"):
            p_el.remove(child)
    pPr = p_el.find(qn("a:pPr"))
    if pPr is None:
        pPr = etree.SubElement(p_el, qn("a:pPr"))
    pPr.set("algn", fb.align)
    defRPr = etree.SubElement(pPr, qn("a:defRPr"), sz=str(int(round(fb.font_size_pt * 100))))
    etree.SubElement(defRPr, qn("a:latin"), typeface="Cambria Math")
    p_el.append(etree.fromstring(wrap_a14_math(fb.omath_inner)))


def build_pptx(slides: list[SlideData], out_pptx: Path, template_pptx: Path = TEMPLATE_PPTX) -> Path:
    prs = Presentation(str(template_pptx))
    _drop_all_slides(prs)

    for s in slides:
        if s.is_cover:
            _build_cover_slide(prs, s.deck_key)
            continue

        slide = _new_blank_slide(prs)

        # 1. Background / diagram raster & text-stripped vector graphics
        for g in s.graphics:
            img_path = Path(g.image_path)
            if img_path.exists():
                slide.shapes.add_picture(str(img_path), Pt(g.x0), Pt(g.top), Pt(g.width), Pt(g.height))

        # 2. Native PowerPoint tables
        for tbl in s.tables:
            _add_table(slide, tbl)

        # 3. Editable text boxes
        for tb in s.text_boxes:
            if not tb.paragraphs:
                continue
            x0, top, w, h = _compute_textbox_rect(tb, s.text_boxes, s)
            f_scale = _estimate_fit_scale(tb, w, top, s)
            shape = slide.shapes.add_textbox(Pt(x0), Pt(top), Pt(w), Pt(h))
            if tb.rotation_deg != 0.0:
                shape.rotation = tb.rotation_deg
            tf = shape.text_frame
            tf.word_wrap = (tb.role != "label") or (len(tb.paragraphs) > 1)
            tf.margin_left = Pt(2)
            tf.margin_right = Pt(2)
            tf.margin_top = Pt(1)
            tf.margin_bottom = Pt(1)

            is_centered_label = (
                (tb.role == "label" and len(tb.paragraphs) == 1)
                or (len(tb.paragraphs) == 1 and tb.paragraphs[0].bullet_char is None and (tb.x1 - tb.x0) < 150.0)
            )
            for p_i, pa in enumerate(tb.paragraphs):
                p = tf.paragraphs[0] if p_i == 0 else tf.add_paragraph()
                if is_centered_label:
                    p.alignment = PP_ALIGN.CENTER
                elif tb.role == "title":
                    p.alignment = PP_ALIGN.LEFT
                else:
                    p.alignment = PP_ALIGN.LEFT
                # Add modest spacing between distinct bullet paragraphs
                if p_i > 0 and pa.bullet_char is not None and pa.space_before_pt == 0.0:
                    p.space_before = Pt(round(4 * f_scale, 1))
                _add_paragraph_content(p, pa, tb.x0, is_title=(tb.role == "title"), font_scale=f_scale)

        # 4. Native OOXML math display equations
        for fb in s.formulas:
            _add_formula_box(slide, fb)

    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_pptx))
    return out_pptx
