"""PDF slide extractor: text runs, bullets, sub/superscripts, tables, OMML formulas, and text-stripped graphics."""

from __future__ import annotations

import ctypes
import json
import math
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any

import pdfplumber
import pypdfium2 as pdfium
import pypdfium2.raw as pdfium_raw
from PIL import Image
from pdfminer.converter import PDFPageAggregator
from pdfminer.layout import LAParams, LTChar
from pdfminer.pdfdocument import PDFDocument
from pdfminer.pdfinterp import PDFPageInterpreter, PDFResourceManager
from pdfminer.pdfpage import PDFPage
from pdfminer.pdfparser import PDFParser

from cid_maps import ITALIC_MATH_CIDS, decode_char, font_base
from omml import DISPLAY_FORMULAS

BULLET_CHARS = {"■", "❑", "•", "▪", "○", "◦"}

# Pages confirmed by audit to contain real data tables (vs. diagram false positives).
KNOWN_TABLE_PAGES: dict[str, set[int]] = {
    "09.Reg": {3, 7},
    "02.Data": {24, 25, 26, 47, 48, 49, 51, 57, 60, 61, 62},
}

# Regions whose text glyphs belong to vector plots/axes (scatter dots, tick labels) and must remain in the rendered graphic.
KEEP_GRAPHIC_TEXT_BOXES: dict[tuple[str, int], list[tuple[float, float, float, float]]] = {
    ("02.Data", 14): [(890.0, 240.0, 920.0, 300.0)],
    ("02.Data", 44): [(240.0, 410.0, 960.0, 508.0)],
    ("02.Data", 57): [(75.0, 300.0, 315.0, 455.0)],
}


@dataclass
class RunData:
    text: str
    font: str = "Calibri Light"
    size_pt: float = 18.0
    bold: bool = False
    italic: bool = False
    color_hex: str = "000000"
    baseline: int = 0  # 0 normal, -25000 sub, 30000 sup
    link: str | None = None


@dataclass
class ParagraphData:
    runs: list[RunData] = field(default_factory=list)
    bullet_char: str | None = None
    bullet_color_hex: str | None = None
    bullet_level: int = 0
    align: str = "l"
    indent_pt: float = 0.0
    space_before_pt: float = 0.0


@dataclass
class TextBoxData:
    x0: float
    top: float
    x1: float
    bottom: float
    paragraphs: list[ParagraphData] = field(default_factory=list)
    rotation_deg: float = 0.0
    role: str = "body"  # 'title' | 'body' | 'label'


@dataclass
class TableCellData:
    text: str
    fill_hex: str | None = None
    color_hex: str = "000000"
    bold: bool = False
    size_pt: float = 12.0
    align: str = "ctr"


@dataclass
class TableData:
    x0: float
    top: float
    x1: float
    bottom: float
    col_widths_pt: list[float]
    row_heights_pt: list[float]
    rows: list[list[TableCellData]]


@dataclass
class FormulaBoxData:
    x0: float
    top: float
    x1: float
    bottom: float
    omath_inner: str
    font_size_pt: float = 18.0
    align: str = "ctr"


@dataclass
class GraphicLayerData:
    image_path: str
    x0: float
    top: float
    width: float
    height: float


@dataclass
class SlideData:
    deck_key: str
    page_num: int
    width_pt: float
    height_pt: float
    title: str | None = None
    text_boxes: list[TextBoxData] = field(default_factory=list)
    tables: list[TableData] = field(default_factory=list)
    formulas: list[FormulaBoxData] = field(default_factory=list)
    graphics: list[GraphicLayerData] = field(default_factory=list)
    is_cover: bool = False
    is_outline: bool = False
    is_thanks: bool = False
    is_acknowledgements: bool = False


def _color_to_hex(col: Any) -> str:
    if col is None:
        return "000000"
    if isinstance(col, (int, float)):
        v = max(0, min(255, int(round(col * 255))))
        return f"{v:02X}{v:02X}{v:02X}"
    if isinstance(col, (tuple, list)):
        if len(col) == 1:
            return _color_to_hex(col[0])
        if len(col) >= 3:
            r, g, b = [max(0, min(255, int(round(c * 255)))) for c in col[:3]]
            return f"{r:02X}{g:02X}{b:02X}"
    return "000000"


def _bbox_contains(box: tuple[float, float, float, float], x: float, y: float, pad: float = 2.0) -> bool:
    return (box[0] - pad) <= x <= (box[2] + pad) and (box[1] - pad) <= y <= (box[3] + pad)


def _strip_text_objects_from_container(
    page_handle: Any,
    container: Any,
    is_page: bool = True,
    page_height: float = 540.0,
    keep_boxes: list[tuple[float, float, float, float]] | None = None,
) -> None:
    """Recursively remove FPDF_PAGEOBJ_TEXT objects (except any inside keep_boxes)."""
    count = pdfium_raw.FPDFPage_CountObjects(container) if is_page else pdfium_raw.FPDFFormObj_CountObjects(container)
    to_remove = []
    for idx in range(count):
        obj = pdfium_raw.FPDFPage_GetObject(container, idx) if is_page else pdfium_raw.FPDFFormObj_GetObject(container, idx)
        otype = pdfium_raw.FPDFPageObj_GetType(obj)
        if otype == pdfium_raw.FPDF_PAGEOBJ_TEXT:
            if keep_boxes and is_page:
                l, b, r, t = ctypes.c_float(), ctypes.c_float(), ctypes.c_float(), ctypes.c_float()
                pdfium_raw.FPDFPageObj_GetBounds(obj, ctypes.byref(l), ctypes.byref(b), ctypes.byref(r), ctypes.byref(t))
                cx = (l.value + r.value) / 2.0
                cy = page_height - (b.value + t.value) / 2.0
                if any(_bbox_contains(kb, cx, cy, pad=1.0) for kb in keep_boxes):
                    continue
            to_remove.append(obj)
        elif otype == pdfium_raw.FPDF_PAGEOBJ_FORM:
            _strip_text_objects_from_container(
                page_handle, obj, is_page=False, page_height=page_height, keep_boxes=keep_boxes
            )
    for obj in to_remove:
        if is_page:
            pdfium_raw.FPDFPage_RemoveObject(container, obj)
            pdfium_raw.FPDFPageObj_Destroy(obj)
        else:
            # Form object removal isn't directly exposed in all pdfium builds; make text invisible via alpha=0
            pdfium_raw.FPDFPageObj_SetFillColor(obj, 0, 0, 0, 0)
            pdfium_raw.FPDFPageObj_SetStrokeColor(obj, 0, 0, 0, 0)


class _CharCollector(PDFPageAggregator):
    def __init__(self, rsrcmgr: PDFResourceManager, laparams: LAParams):
        super().__init__(rsrcmgr, laparams=laparams)
        self.raw_chars: list[dict[str, Any]] = []
        self.page_height: float = 540.0

    def render_char(self, matrix, font, fontsize, scaling, rise, cid, ncs, graphicstate):
        adv = super().render_char(matrix, font, fontsize, scaling, rise, cid, ncs, graphicstate)
        fn = getattr(font, "fontname", "")
        raw_u = font.to_unichr(cid) if hasattr(font, "to_unichr") else ""
        text = decode_char(fn, cid, raw_u)
        # matrix = (a, b, c, d, e, f); effective font size ~ hypot(a, b) or hypot(c, d)
        a, b, c, d, e, f = matrix
        eff_size = math.hypot(a, b) or math.hypot(c, d) or 12.0
        rot_rad = math.atan2(b, a)
        rot_deg = math.degrees(rot_rad)
        fb = font_base(fn)
        is_bold = "Bold" in fb
        is_italic = ("Italic" in fb) or (fb == "CambriaMath" and cid in ITALIC_MATH_CIDS)
        color = _color_to_hex(getattr(graphicstate, "ncolor", None))
        # Estimate x1 cleanly from adv * eff_size (adv from render_char is width in text units)
        w = max(0.5, abs(adv) * eff_size) if abs(adv) < 5 else abs(adv)
        self.raw_chars.append({
            "text": text,
            "font_raw": fn,
            "font_base": fb,
            "cid": cid,
            "x0": e,
            "x1": e + w,
            "base_y": self.page_height - f,
            "top": self.page_height - f - eff_size * 0.85,
            "bottom": self.page_height - f + eff_size * 0.25,
            "size": eff_size,
            "bold": is_bold,
            "italic": is_italic,
            "color": color,
            "rot_deg": rot_deg,
            "is_rotated_90": abs(abs(rot_deg) - 90.0) < 10.0,
        })
        return adv


def _collect_all_pages_chars(pdf_path: Path) -> list[tuple[float, float, list[dict[str, Any]]]]:
    rm = PDFResourceManager()
    dev = _CharCollector(rm, laparams=LAParams())
    ip = PDFPageInterpreter(rm, dev)
    out = []
    with open(pdf_path, "rb") as fp:
        doc = PDFDocument(PDFParser(fp))
        for page in PDFPage.create_pages(doc):
            _, _, x1, y1 = page.mediabox
            dev.raw_chars = []
            dev.page_height = float(y1)
            ip.process_page(page)
            out.append((float(x1), float(y1), dev.raw_chars))
    return out


def _dedup_cambria(chars: list[dict[str, Any]]) -> list[dict[str, Any]]:
    seen: list[dict[str, Any]] = []
    for ch in chars:
        if ch["font_base"] == "CambriaMath":
            dup = any(
                s["font_base"] == "CambriaMath"
                and s["text"] == ch["text"]
                and abs(s["x0"] - ch["x0"]) < 0.7
                and abs(s["base_y"] - ch["base_y"]) < 0.7
                for s in seen[-12:]
            )
            if dup:
                continue
        seen.append(ch)
    return seen


def _merge_vector_accents(chars: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Replace standalone combining arrow U+20D7 with [[VEC:<char>]] on the underlying letter."""
    vecs = [c for c in chars if c["text"] == "\u20d7"]
    if not vecs:
        return chars
    rest = [c for c in chars if c["text"] != "\u20d7"]
    for vc in vecs:
        vx = (vc["x0"] + vc["x1"]) / 2
        vy = vc["base_y"]
        best = None
        best_d = 1e9
        for rc in rest:
            if rc["text"].strip() and abs(((rc["x0"] + rc["x1"]) / 2) - vx) < 8.0 and -2.0 <= (rc["base_y"] - vy) <= 16.0:
                d = abs(((rc["x0"] + rc["x1"]) / 2) - vx) + abs(rc["base_y"] - vy)
                if d < best_d:
                    best_d = d
                    best = rc
        if best is not None:
            best["text"] = f"[[VEC:{best['text']}]]"
    return rest


def _extract_tables(
    deck_key: str,
    page_num: int,
    pg: Any,
    chars: list[dict[str, Any]],
) -> tuple[list[TableData], list[tuple[float, float, float, float]]]:
    if page_num not in KNOWN_TABLE_PAGES.get(deck_key, set()):
        return [], []

    found = pg.find_tables()
    tables_out: list[TableData] = []
    bboxes: list[tuple[float, float, float, float]] = []

    for tbl in found:
        tx0, ttop, tx1, tbottom = tbl.bbox
        # Extract per-row cell boxes from pdfplumber Table.rows
        raw_rows = tbl.rows
        if not raw_rows or len(raw_rows) < 2:
            continue

        # Build grid of cell boxes and handle newline-merged rows (like 02.Data p60/p61)
        grid_rows: list[list[TableCellData]] = []
        row_heights: list[float] = []
        col_widths: list[float] | None = None

        for r_idx, row in enumerate(raw_rows):
            cells_bbox = row.cells
            if not cells_bbox:
                continue
            if col_widths is None:
                col_widths = [max(10.0, cb[2] - cb[0]) for cb in cells_bbox if cb is not None]

            # Extract text lines inside each cell using our accurate PDFPageAggregator chars
            cell_lines_per_col: list[list[list[dict[str, Any]]]] = []
            max_subrows = 1
            for cb in cells_bbox:
                if cb is None:
                    cell_lines_per_col.append([])
                    continue
                cx0, ctop, cx1, cbot = cb
                cchars = [
                    c for c in chars
                    if not c["is_rotated_90"]
                    and (cx0 - 1.5) <= (c["x0"] + c["x1"]) / 2 <= (cx1 + 1.5)
                    and (ctop - 1.5) <= c["base_y"] <= (cbot + 3.0)
                ]
                # Group into lines by base_y
                lines: list[list[dict[str, Any]]] = []
                for ch in sorted(cchars, key=lambda c: (round(c["base_y"], 1), c["x0"])):
                    if not lines or abs(ch["base_y"] - lines[-1][0]["base_y"]) > 5.0:
                        lines.append([ch])
                    else:
                        lines[-1].append(ch)
                cell_lines_per_col.append(lines)
                if len(lines) > 1 and (cbot - ctop) > len(lines) * 14.0 and r_idx > 0 and len(raw_rows) == 2:
                    max_subrows = max(max_subrows, len(lines))

            # If this is a 2-row table with N stacked subrows inside row 1 (02.Data p60/p61), split them!
            if max_subrows > 1:
                sub_h = (cells_bbox[0][3] - cells_bbox[0][1]) / max_subrows
                for sr in range(max_subrows):
                    row_cells: list[TableCellData] = []
                    for col_i, cb in enumerate(cells_bbox):
                        lines = cell_lines_per_col[col_i]
                        ln = lines[sr] if sr < len(lines) else []
                        txt = _chars_to_string(ln)
                        fill_hex = _find_cell_fill(pg.rects, cb, sr, max_subrows) if cb else None
                        color_hex = _dominant_color(ln)
                        bold = any(c["bold"] for c in ln)
                        sz = _dominant_size(ln, default=11.0)
                        row_cells.append(TableCellData(text=txt, fill_hex=fill_hex, color_hex=color_hex, bold=bold, size_pt=sz))
                    grid_rows.append(row_cells)
                    row_heights.append(sub_h)
            else:
                row_cells = []
                rh = max(14.0, max((cb[3] - cb[1]) for cb in cells_bbox if cb is not None))
                for col_i, cb in enumerate(cells_bbox):
                    if cb is None:
                        row_cells.append(TableCellData(text=""))
                        continue
                    lines = cell_lines_per_col[col_i]
                    txt = "\n".join(_chars_to_string(ln) for ln in lines if _chars_to_string(ln))
                    fill_hex = _find_cell_fill(pg.rects, cb)
                    flat = [c for ln in lines for c in ln]
                    color_hex = _dominant_color(flat)
                    bold = any(c["bold"] for c in flat) or r_idx == 0
                    sz = _dominant_size(flat, default=12.0)
                    row_cells.append(TableCellData(text=txt, fill_hex=fill_hex, color_hex=color_hex, bold=bold, size_pt=sz))
                grid_rows.append(row_cells)
                row_heights.append(rh)

        if grid_rows and col_widths:
            tables_out.append(TableData(
                x0=tx0, top=ttop, x1=tx1, bottom=tbottom,
                col_widths_pt=col_widths, row_heights_pt=row_heights, rows=grid_rows,
            ))
            bboxes.append((tx0, ttop, tx1, tbottom))
    return tables_out, bboxes


def _find_cell_fill(rects: list[dict[str, Any]], cb: tuple[float, float, float, float], sub_idx: int = 0, total_sub: int = 1) -> str | None:
    cx0, ctop, cx1, cbot = cb
    if total_sub > 1:
        h = (cbot - ctop) / total_sub
        ctop = ctop + sub_idx * h
        cbot = ctop + h
    mx = (cx0 + cx1) / 2
    my = (ctop + cbot) / 2
    for r in rects:
        col = r.get("non_stroking_color")
        if col is None or r.get("fill") is False:
            continue
        if r["x0"] - 2 <= mx <= r["x1"] + 2 and r["top"] - 2 <= my <= r["bottom"] + 2:
            hx = _color_to_hex(col)
            if hx != "FFFFFF":
                return hx
    return None


def _dominant_color(chars: list[dict[str, Any]]) -> str:
    non_ws = [c["color"] for c in chars if c["text"].strip()]
    if not non_ws:
        return "000000"
    return max(set(non_ws), key=non_ws.count)


def _dominant_size(chars: list[dict[str, Any]], default: float = 14.0) -> float:
    non_ws = [round(c["size"], 1) for c in chars if c["text"].strip()]
    if not non_ws:
        return default
    return max(set(non_ws), key=non_ws.count)


def _chars_to_string(chars: list[dict[str, Any]]) -> str:
    if not chars:
        return ""
    s = sorted(chars, key=lambda c: c["x0"])
    parts = [s[0]["text"]]
    prev_x1 = s[0]["x1"]
    prev_sz = s[0]["size"]
    for c in s[1:]:
        gap = c["x0"] - prev_x1
        if gap > max(1.8, min(prev_sz, c["size"]) * 0.17) and not parts[-1].endswith(" ") and not c["text"].startswith(" "):
            parts.append(" ")
        parts.append(c["text"])
        prev_x1 = max(prev_x1, c["x1"])
        prev_sz = c["size"]
    return "".join(parts).strip()


def _normalize_font_name(fb: str) -> str:
    if "Courier" in fb:
        return "Courier New"
    if "Calibri-Bold" in fb or fb == "Calibri":
        return "Calibri"
    if "Calibri-Light" in fb:
        return "Calibri Light"
    if "Calibri" in fb:
        return "Calibri Light"
    if "TimesNewRoman" in fb or "Cambria" in fb:
        return "Calibri Light"
    return "Calibri Light"


def _chars_to_runs(chars: list[dict[str, Any]], link: str | None = None) -> list[RunData]:
    if not chars:
        return []
    s = sorted(chars, key=lambda c: c["x0"])
    dom_size = _dominant_size(s, default=16.0)
    normal_ys = [c["base_y"] for c in s if c["text"].strip() and c["size"] >= dom_size * 0.85]
    dom_by = sum(normal_ys) / len(normal_ys) if normal_ys else s[0]["base_y"]

    tokens: list[tuple[str, str, float, bool, bool, str, int]] = []
    prev_x1 = s[0]["x1"]
    prev_sz = s[0]["size"]
    for idx, c in enumerate(s):
        if idx > 0:
            gap = c["x0"] - prev_x1
            if gap > max(1.8, min(prev_sz, c["size"]) * 0.17):
                # Inherit space from previous token style
                if tokens:
                    pt, pf, ps, pb, pi, pc, pbl = tokens[-1]
                    if not pt.endswith(" "):
                        tokens.append((" ", pf, ps, pb, pi, pc, 0))
        prev_x1 = max(prev_x1, c["x1"])
        prev_sz = c["size"]
        baseline = 0
        if c["size"] <= dom_size * 0.82:
            if c["base_y"] > dom_by + 1.5:
                baseline = -25000
            elif c["base_y"] < dom_by - 1.5:
                baseline = 30000
        sz = dom_size if baseline != 0 else round(c["size"], 1)
        fn = _normalize_font_name(c["font_base"])
        tokens.append((c["text"], fn, sz, c["bold"], c["italic"], c["color"], baseline))

    runs: list[RunData] = []
    for text, fn, sz, bold, italic, col, bl in tokens:
        if (
            runs
            and runs[-1].font == fn
            and abs(runs[-1].size_pt - sz) < 0.6
            and runs[-1].bold == bold
            and runs[-1].italic == italic
            and runs[-1].color_hex == col
            and runs[-1].baseline == bl
            and runs[-1].link == link
        ):
            runs[-1].text += text
        else:
            runs.append(RunData(text=text, font=fn, size_pt=sz, bold=bold, italic=italic, color_hex=col, baseline=bl, link=link))
    return runs


def _group_horizontal_lines(chars: list[dict[str, Any]]) -> list[list[dict[str, Any]]]:
    """Group horizontal characters into contiguous line segments, keeping sub/superscripts attached."""
    if not chars:
        return []
    # Establish local segments from largest font sizes first, enforcing horizontal proximity
    # so distant columns on the same baseline never steal each other's sub/superscripts or bullets.
    segs: list[list[dict[str, Any]]] = []
    # [ref_base_y, max_size, min_x0, max_x1]
    seg_meta: list[list[float]] = []
    for c in sorted(chars, key=lambda ch: (-round(ch["size"], 1), ch["base_y"], ch["x0"])):
        if not c["text"]:
            continue
        best_idx = -1
        best_dy = 1e9
        for r_i, (ref_y, ref_sz, r_x0, r_x1) in enumerate(seg_meta):
            max_sz = max(ref_sz, c["size"])
            is_small = c["size"] < ref_sz * 0.85
            tol = max(4.5, max_sz * 0.55) if is_small else max(3.5, max_sz * 0.35)
            dy = abs(c["base_y"] - ref_y)
            if dy > tol:
                continue
            h_pad = 15.0 if is_small else max(22.0, max_sz * 1.45)
            if not (r_x0 - h_pad <= c["x0"] <= r_x1 + h_pad or r_x0 - h_pad <= c["x1"] <= r_x1 + h_pad):
                continue
            if dy < best_dy:
                best_dy = dy
                best_idx = r_i
        if best_idx >= 0:
            segs[best_idx].append(c)
            seg_meta[best_idx][2] = min(seg_meta[best_idx][2], c["x0"])
            seg_meta[best_idx][3] = max(seg_meta[best_idx][3], c["x1"])
        else:
            segs.append([c])
            seg_meta.append([c["base_y"], c["size"], c["x0"], c["x1"]])

    # Merge adjacent segments on the same baseline if separated by <= 24pt (e.g. mixed-size words / bullet indents)
    merged = True
    while merged:
        merged = False
        for i in range(len(segs)):
            if not segs[i]:
                continue
            yi, szi, x0i, x1i = seg_meta[i]
            for j in range(i + 1, len(segs)):
                if not segs[j]:
                    continue
                yj, szj, x0j, x1j = seg_meta[j]
                if abs(yi - yj) <= 2.5 and max(x0i, x0j) - min(x1i, x1j) <= max(20.0, max(szi, szj) * 1.35):
                    segs[i].extend(segs[j])
                    seg_meta[i] = [yi if szi >= szj else yj, max(szi, szj), min(x0i, x0j), max(x1i, x1j)]
                    segs[j] = []
                    merged = True
                    break
            if merged:
                break

    lines: list[list[dict[str, Any]]] = []
    for seg in segs:
        if not seg:
            continue
        seg.sort(key=lambda ch: ch["x0"])
        cur = [seg[0]]
        for ch in seg[1:]:
            gap = ch["x0"] - cur[-1]["x1"]
            is_bullet_gap = len(cur) == 1 and cur[0]["text"].strip() in BULLET_CHARS
            max_gap = 32.0 if is_bullet_gap else max(18.0, cur[-1]["size"] * 1.35)
            if gap > max_gap:
                lines.append(cur)
                cur = [ch]
            else:
                cur.append(ch)
        if cur:
            lines.append(cur)
    return lines


def _extract_textboxes(
    chars: list[dict[str, Any]],
    hyperlinks: list[dict[str, Any]],
    formula_bboxes: list[tuple[float, float, float, float]] | None = None,
) -> list[TextBoxData]:
    horiz = [c for c in chars if not c["is_rotated_90"] and c["text"] != ""]
    rot90 = [c for c in chars if c["is_rotated_90"] and c["text"] != ""]
    boxes: list[TextBoxData] = []

    raw_lines = _group_horizontal_lines(horiz)
    # Remove pure whitespace lines
    lines = [ln for ln in raw_lines if any(c["text"].strip() for c in ln)]
    lines.sort(key=lambda ln: (min(c["top"] for c in ln), min(c["x0"] for c in ln)))

    # Convert each line to a partial paragraph entry with geometry
    line_objs: list[dict[str, Any]] = []
    for ln in lines:
        ln_sorted = sorted(ln, key=lambda c: c["x0"])
        # Strip leading whitespace
        while ln_sorted and not ln_sorted[0]["text"].strip():
            ln_sorted.pop(0)
        while ln_sorted and not ln_sorted[-1]["text"].strip():
            ln_sorted.pop()
        if not ln_sorted:
            continue

        x0 = min(c["x0"] for c in ln_sorted)
        x1 = max(c["x1"] for c in ln_sorted)
        top = min(c["top"] for c in ln_sorted)
        bottom = max(c["bottom"] for c in ln_sorted)
        base_y = sum(c["base_y"] for c in ln_sorted) / len(ln_sorted)
        dom_sz = _dominant_size(ln_sorted)

        bullet_char = None
        bullet_color = None
        first = ln_sorted[0]
        if first["text"].strip() in BULLET_CHARS:
            bullet_char = first["text"].strip()
            bullet_color = first["color"]
            ln_sorted = ln_sorted[1:]
            while ln_sorted and not ln_sorted[0]["text"].strip():
                ln_sorted.pop(0)
        if not ln_sorted:
            continue

        # Check hyperlink overlap
        line_link = None
        for hl in hyperlinks:
            if hl["x0"] - 4 <= (x0 + x1) / 2 <= hl["x1"] + 4 and hl["top"] - 4 <= base_y <= hl["bottom"] + 4:
                line_link = hl.get("uri")
                break

        runs = _chars_to_runs(ln_sorted, link=line_link)
        line_objs.append({
            "x0": x0, "x1": x1, "top": top, "bottom": bottom,
            "base_y": base_y, "size": dom_sz,
            "bullet_char": bullet_char, "bullet_color": bullet_color,
            "runs": runs,
            "text": "".join(r.text for r in runs).strip(),
        })

    # Identify slide title (top < 110, x0 < 200, largest font >= 22pt or first line at top < 85)
    title_indices: set[int] = set()
    for i, lo in enumerate(line_objs):
        if lo["top"] < 95 and lo["x0"] < 260 and lo["size"] >= 20.0 and lo["bullet_char"] is None:
            title_indices.add(i)

    # Group non-title lines into spatial paragraphs/textboxes
    used: set[int] = set(title_indices)
    if title_indices:
        t_lines = [line_objs[i] for i in sorted(title_indices)]
        boxes.append(TextBoxData(
            x0=min(l["x0"] for l in t_lines),
            top=min(l["top"] for l in t_lines),
            x1=max(l["x1"] for l in t_lines),
            bottom=max(l["bottom"] for l in t_lines),
            paragraphs=[ParagraphData(runs=l["runs"]) for l in t_lines],
            role="title",
        ))

    remaining = [lo for i, lo in enumerate(line_objs) if i not in used]
    fboxes = formula_bboxes or []
    clusters: list[list[dict[str, Any]]] = []
    for lo in remaining:
        matched = None
        for cl in clusters:
            last = cl[-1]
            dy = lo["top"] - last["bottom"]
            # Must be close vertically, similar x-column, and matching font size;
            # never bridge across an intervening DisplayFormula or large blank gap (>13pt).
            x_overlap = min(lo["x1"], last["x1"]) - max(lo["x0"], last["x0"])
            same_col = abs(lo["x0"] - last["x0"]) < 95 or x_overlap > 40
            max_dy = max(12.0, last["size"] * 0.72)
            if not (-8.0 <= dy <= max_dy and same_col and abs(lo["size"] - last["size"]) <= 5.0):
                continue
            blocked_by_formula = any(
                last["bottom"] - 2.0 <= fb[1] and fb[3] <= lo["top"] + 4.0
                and min(max(lo["x1"], last["x1"]), fb[2]) > max(min(lo["x0"], last["x0"]), fb[0]) - 30.0
                for fb in fboxes
            )
            if not blocked_by_formula:
                matched = cl
                break
        if matched is not None:
            matched.append(lo)
        else:
            clusters.append([lo])

    for cl in clusters:
        bx0 = min(l["x0"] for l in cl)
        bx1 = max(l["x1"] for l in cl)
        btop = min(l["top"] for l in cl)
        bbot = max(l["bottom"] for l in cl)
        paras: list[ParagraphData] = []
        for idx, l in enumerate(cl):
            if l["bullet_char"] is not None or idx == 0:
                lvl = 0 if l["bullet_char"] in ("■", None) else 1
                sb = 0.0
                if idx > 0:
                    gap_y = l["top"] - cl[idx - 1]["bottom"]
                    if gap_y > 3.0:
                        sb = round(gap_y, 1)
                paras.append(ParagraphData(
                    runs=l["runs"],
                    bullet_char=l["bullet_char"],
                    bullet_color_hex=l["bullet_color"],
                    bullet_level=lvl,
                    indent_pt=max(0.0, l["x0"] - bx0),
                    space_before_pt=sb,
                ))
            else:
                # Continuation wrapped line only if previous line is reasonably wide (not a short stacked label)
                prev = cl[idx - 1]
                dy = l["top"] - prev["bottom"]
                if (
                    dy <= prev["size"] * 0.55
                    and (prev["x1"] - prev["x0"]) > 160.0
                    and l["x0"] >= prev["x0"] - 8.0
                    and abs(l["size"] - prev["size"]) < 2.0
                ):
                    if paras[-1].runs:
                        paras[-1].runs.append(RunData(
                            text=" ",
                            font=l["runs"][0].font,
                            size_pt=l["runs"][0].size_pt,
                            color_hex=l["runs"][0].color_hex,
                        ))
                    paras[-1].runs.extend(l["runs"])
                else:
                    sb = round(dy, 1) if dy > 3.0 else 0.0
                    paras.append(ParagraphData(
                        runs=l["runs"],
                        indent_pt=max(0.0, l["x0"] - bx0),
                        space_before_pt=sb,
                    ))
        boxes.append(TextBoxData(
            x0=bx0, top=btop, x1=bx1, bottom=bbot,
            paragraphs=paras,
            role="body",
        ))

    # Handle 90-degree rotated labels (e.g. 'Attribute X', 'Frequency', KDD vertical arrows)
    if rot90:
        r_lines: list[list[dict[str, Any]]] = []
        for ch in sorted(rot90, key=lambda c: (round(c["x0"] / 8), c["base_y"])):
            if not r_lines or abs(ch["x0"] - r_lines[-1][0]["x0"]) > 10.0 or abs(ch["base_y"] - r_lines[-1][-1]["base_y"]) > 35.0:
                if ch["text"].strip():
                    r_lines.append([ch])
            else:
                r_lines[-1].append(ch)

        parsed_rlines: list[dict[str, Any]] = []
        for rc in r_lines:
            upward = rc[0]["rot_deg"] > 0
            rc.sort(key=lambda c: -c["base_y"] if upward else c["base_y"])
            # Preserve internal space glyphs; insert space only if large reading-direction gap
            parts: list[str] = []
            prev_by: float | None = None
            sz_line = _dominant_size(rc, default=12.0)
            for ch in rc:
                if prev_by is not None:
                    step = abs(ch["base_y"] - prev_by)
                    if step > sz_line * 0.95 and parts and not parts[-1].endswith(" ") and ch["text"] != " ":
                        parts.append(" ")
                parts.append(ch["text"])
                prev_by = ch["base_y"]
            txt = "".join(parts).strip()
            if not txt:
                continue
            parsed_rlines.append({
                "txt": txt,
                "sz": sz_line,
                "col": _dominant_color(rc),
                "x0": min(c["x0"] for c in rc),
                "x1": max(c["x1"] for c in rc),
                "top": min(c["base_y"] for c in rc) - sz_line,
                "bottom": max(c["base_y"] for c in rc) + 4.0,
                "upward": upward,
                "rot": -90.0 if upward else 90.0,
            })

        # Merge adjacent rotated lines in the same vertical box (e.g. KDD stage columns separated by ~19pt)
        parsed_rlines.sort(key=lambda r: (r["x0"], r["top"]))
        r_groups: list[list[dict[str, Any]]] = []
        for rl in parsed_rlines:
            if (
                r_groups
                and r_groups[-1][-1]["rot"] == rl["rot"]
                and (rl["x0"] - r_groups[-1][-1]["x0"]) <= 26.0
                and abs(rl["bottom"] - r_groups[-1][0]["bottom"]) <= 40.0
                and abs(rl["sz"] - r_groups[-1][0]["sz"]) <= 2.5
            ):
                r_groups[-1].append(rl)
            else:
                r_groups.append([rl])

        for grp in r_groups:
            paras: list[ParagraphData] = []
            for idx, rl in enumerate(grp):
                txt = rl["txt"]
                is_bullet = txt.startswith(("•", "■", "❑", "- "))
                if idx == 0 or is_bullet or txt.endswith(":"):
                    paras.append(ParagraphData(runs=[RunData(text=txt, size_pt=rl["sz"], color_hex=rl["col"])]))
                else:
                    # Join wrapped continuation line in same vertical stage box
                    prev_txt = paras[-1].runs[-1].text
                    sep = "" if prev_txt.endswith("/") else " "
                    paras[-1].runs[-1].text = prev_txt + sep + txt
            cx0 = min(r["x0"] for r in grp)
            cx1 = max(r["x1"] for r in grp)
            cy0 = min(r["top"] for r in grp)
            cy1 = max(r["bottom"] for r in grp)
            boxes.append(TextBoxData(
                x0=cx0 - 6.0, top=cy0, x1=cx1 + 8.0, bottom=cy1,
                paragraphs=paras,
                rotation_deg=grp[0]["rot"],
                role="label",
            ))

    return boxes


def _render_graphics_layer(
    pdfium_doc: pdfium.PdfDocument,
    page_idx: int,
    page_num: int,
    width_pt: float,
    height_pt: float,
    mask_boxes: list[tuple[float, float, float, float]],
    out_dir: Path,
    deck_key: str,
    has_visuals: bool,
    keep_boxes: list[tuple[float, float, float, float]] | None = None,
) -> list[GraphicLayerData]:
    if not has_visuals:
        return []
    scale = 3.0
    pg = pdfium_doc[page_idx]
    _strip_text_objects_from_container(pg.raw, pg.raw, is_page=True, page_height=height_pt, keep_boxes=keep_boxes)
    pg.gen_content()
    im = pg.render(scale=scale, fill_color=(0, 0, 0, 0)).to_pil()

    # Erase footer region (top >= 510) and any native table / OMML formula bboxes
    alpha = im.getchannel("A")
    px = alpha.load()
    iw, ih = im.size

    def erase_box(b: tuple[float, float, float, float], pad: float = 2.0) -> None:
        x0 = max(0, int((b[0] - pad) * scale))
        y0 = max(0, int((b[1] - pad) * scale))
        x1 = min(iw, int((b[2] + pad) * scale))
        y1 = min(ih, int((b[3] + pad) * scale))
        for yy in range(y0, y1):
            for xx in range(x0, x1):
                px[xx, yy] = 0

    erase_box((0.0, 508.0, width_pt, height_pt), pad=0.0)
    for mb in mask_boxes:
        erase_box(mb, pad=2.5)
    im.putalpha(alpha)

    bbox = im.getbbox()
    if not bbox:
        return []

    # Split disjoint diagrams/figures into separate bounding boxes using coarse-grid BFS
    # so right-side figures don't artificially pull a left/bottom graphic's x0 leftward.
    cell = 12  # 12px at scale=3 == 4pt
    gw = (iw + cell - 1) // cell
    gh = (ih + cell - 1) // cell
    coarse = alpha.resize((gw, gh), Image.Resampling.BOX)
    cpx = coarse.load()
    active = {(x, y) for y in range(gh) for x in range(gw) if cpx[x, y] > 0}
    if not active:
        return []

    # Dilate active set by 2 cells (~8pt) so tightly adjacent chart elements stay together
    dilated: set[tuple[int, int]] = set()
    for x, y in active:
        for dy in (-2, -1, 0, 1, 2):
            for dx in (-2, -1, 0, 1, 2):
                nx, ny = x + dx, y + dy
                if 0 <= nx < gw and 0 <= ny < gh:
                    dilated.add((nx, ny))

    visited: set[tuple[int, int]] = set()
    comp_boxes: list[tuple[int, int, int, int]] = []
    for seed in dilated:
        if seed in visited:
            continue
        stack = [seed]
        visited.add(seed)
        min_gx = max_gx = seed[0]
        min_gy = max_gy = seed[1]
        while stack:
            cx, cy = stack.pop()
            if cx < min_gx:
                min_gx = cx
            if cx > max_gx:
                max_gx = cx
            if cy < min_gy:
                min_gy = cy
            if cy > max_gy:
                max_gy = cy
            for nx, ny in ((cx - 1, cy), (cx + 1, cy), (cx, cy - 1), (cx, cy + 1)):
                if (nx, ny) in dilated and (nx, ny) not in visited:
                    visited.add((nx, ny))
                    stack.append((nx, ny))
        # Tighten to actual non-transparent pixels inside the coarse box
        rx0 = max(0, min_gx * cell)
        ry0 = max(0, min_gy * cell)
        rx1 = min(iw, (max_gx + 1) * cell)
        ry1 = min(ih, (max_gy + 1) * cell)
        sub_bb = im.crop((rx0, ry0, rx1, ry1)).getbbox()
        if sub_bb:
            ax0, ay0, ax1, ay1 = rx0 + sub_bb[0], ry0 + sub_bb[1], rx0 + sub_bb[2], ry0 + sub_bb[3]
            if (ax1 - ax0) >= 12 and (ay1 - ay0) >= 12:
                comp_boxes.append((ax0, ay0, ax1, ay1))

    comp_boxes.sort(key=lambda b: (b[1], b[0]))
    out_dir.mkdir(parents=True, exist_ok=True)
    layers: list[GraphicLayerData] = []
    for idx, (ax0, ay0, ax1, ay1) in enumerate(comp_boxes):
        crop = im.crop((ax0, ay0, ax1, ay1))
        img_path = out_dir / f"{deck_key}_p{page_num:02d}_bg_{idx}.png"
        crop.save(img_path)
        layers.append(GraphicLayerData(
            image_path=str(img_path),
            x0=ax0 / scale,
            top=ay0 / scale,
            width=(ax1 - ax0) / scale,
            height=(ay1 - ay0) / scale,
        ))
    return layers


def extract_deck(pdf_path: str | Path, deck_key: str, assets_dir: str | Path) -> list[SlideData]:
    pdf_path = Path(pdf_path)
    assets_dir = Path(assets_dir)
    pages_chars = _collect_all_pages_chars(pdf_path)
    pdfium_doc = pdfium.PdfDocument(str(pdf_path))
    slides: list[SlideData] = []

    with pdfplumber.open(str(pdf_path)) as plum_pdf:
        for p_idx, (pg, (w_pt, h_pt, raw_chars)) in enumerate(zip(plum_pdf.pages, pages_chars)):
            pno = p_idx + 1
            chars = _dedup_cambria(raw_chars)
            chars = _merge_vector_accents(chars)

            # Filter running footers cleanly by top >= 508 (preserving p13/p24 equations & source links at ~490-502)
            chars = [c for c in chars if c["top"] < 508.0]

            # 1. Extract tables
            tables, table_bboxes = _extract_tables(deck_key, pno, pg, chars)

            # 2. Extract verified OMML display formulas
            formulas: list[FormulaBoxData] = []
            formula_bboxes: list[tuple[float, float, float, float]] = []
            for df in DISPLAY_FORMULAS.get((deck_key, pno), []):
                formulas.append(FormulaBoxData(
                    x0=df.bbox[0], top=df.bbox[1], x1=df.bbox[2], bottom=df.bbox[3],
                    omath_inner=df.omath_inner, font_size_pt=df.font_size_pt, align=df.align,
                ))
                formula_bboxes.append(df.bbox)

            # 3. Exclude table, display-formula, and kept-graphic characters from free textboxes
            masked = table_bboxes + formula_bboxes
            keep_boxes = KEEP_GRAPHIC_TEXT_BOXES.get((deck_key, pno), [])
            excl = masked + keep_boxes
            free_chars = [
                c for c in chars
                if not any(
                    _bbox_contains(mb, (c["x0"] + c["x1"]) / 2, (c["top"] + c["bottom"]) / 2, pad=1.5)
                    for mb in excl
                )
            ]

            text_boxes = _extract_textboxes(free_chars, pg.hyperlinks or [], formula_bboxes=formula_bboxes)
            title_box = next((tb for tb in text_boxes if tb.role == "title"), None)
            title_text = " ".join("".join(r.text for r in p.runs) for p in title_box.paragraphs).strip() if title_box else None

            t_low = (title_text or "").lower()
            is_cover = pno == 1
            is_outline = t_low.startswith("outline")
            is_thanks = t_low.startswith("thank you")
            is_ack = t_low.startswith("acknowledg")

            # 4. Graphics layer (skip cover slide since we build clean German cover from template)
            has_visuals = (not is_cover) and (
                len(pg.images) > 0 or len(pg.lines) > 0 or len(pg.rects) > 0 or len(pg.curves) > 0
            )
            graphics = _render_graphics_layer(
                pdfium_doc, p_idx, pno, w_pt, h_pt, masked, assets_dir, deck_key, has_visuals, keep_boxes=keep_boxes
            )

            slides.append(SlideData(
                deck_key=deck_key,
                page_num=pno,
                width_pt=w_pt,
                height_pt=h_pt,
                title=title_text,
                text_boxes=text_boxes,
                tables=tables,
                formulas=formulas,
                graphics=graphics,
                is_cover=is_cover,
                is_outline=is_outline,
                is_thanks=is_thanks,
                is_acknowledgements=is_ack,
            ))

    return slides


def save_extracted_json(slides: list[SlideData], out_json: Path) -> None:
    out_json.parent.mkdir(parents=True, exist_ok=True)
    out_json.write_text(json.dumps([asdict(s) for s in slides], indent=2, ensure_ascii=False))
