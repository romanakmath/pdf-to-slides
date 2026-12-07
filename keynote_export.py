"""Keynote 14.2 AppleScript conversion (.pptx -> .key & .pdf), PNG QA grids, and PDF audit."""

from __future__ import annotations

import subprocess
from pathlib import Path
from PIL import Image, ImageDraw
import pdfplumber


def convert_pptx_to_key_and_pdf(pptx_path: Path, key_path: Path, pdf_path: Path) -> None:
    pptx_path = pptx_path.resolve()
    key_path = key_path.resolve()
    pdf_path = pdf_path.resolve()
    key_path.parent.mkdir(parents=True, exist_ok=True)
    pdf_path.parent.mkdir(parents=True, exist_ok=True)

    for p in (key_path, pdf_path):
        if p.exists():
            p.unlink()

    script = f'''
    tell application "Keynote"
        activate
        set doc to open POSIX file "{pptx_path}"
        delay 1.5
        save doc in POSIX file "{key_path}"
        export doc to POSIX file "{pdf_path}" as PDF
        close doc saving no
    end tell
    '''
    subprocess.run(["osascript", "-e", script], check=True, timeout=180)


def render_qa_grids(pdf_path: Path, out_dir: Path, prefix: str, cols: int = 3, rows: int = 3) -> list[Path]:
    """Render PDF pages with pdftoppm and assemble 3x3 thumbnail grids for visual QA."""
    out_dir.mkdir(parents=True, exist_ok=True)
    pages_dir = out_dir / f"{prefix}_pages"
    pages_dir.mkdir(parents=True, exist_ok=True)
    for old in pages_dir.glob("*.png"):
        old.unlink()

    subprocess.run(
        ["pdftoppm", "-png", "-r", "120", str(pdf_path), str(pages_dir / "slide")],
        check=True,
        timeout=120,
    )
    imgs = sorted(pages_dir.glob("slide-*.png"))
    per_grid = cols * rows
    grids: list[Path] = []
    for g_idx in range(0, len(imgs), per_grid):
        batch = imgs[g_idx:g_idx + per_grid]
        sample = Image.open(batch[0])
        tw, th = 640, int(640 * sample.height / sample.width)
        pad = 12
        grid = Image.new("RGB", (cols * tw + (cols + 1) * pad, rows * th + (rows + 1) * pad), (235, 235, 240))
        draw = ImageDraw.Draw(grid)
        for i, p in enumerate(batch):
            r, c = divmod(i, cols)
            im = Image.open(p).convert("RGB").resize((tw, th), Image.Resampling.LANCZOS)
            x = pad + c * (tw + pad)
            y = pad + r * (th + pad)
            grid.paste(im, (x, y))
            draw.rectangle([x, y, x + tw, y + th], outline=(160, 160, 170), width=1)
        g_path = out_dir / f"{prefix}_grid_{g_idx // per_grid + 1:02d}.png"
        grid.save(g_path)
        grids.append(g_path)
    return grids


def audit_qa_pdf(
    pdf_path: Path,
    pptx_path: Path | None = None,
    footer_y: float = 508.0,
    left_limit: float = 32.0,
    right_limit: float = 935.0,
    min_chars: int = 15,
    check_pic_hits: bool = True,
) -> list[dict]:
    """Programmatically check rendered QA PDF pages for stray markup, overflows, and overlaps."""
    findings: list[dict] = []
    slides = None
    if pptx_path is not None:
        from pptx import Presentation

        slides = Presentation(str(pptx_path)).slides

    with pdfplumber.open(str(pdf_path)) as pdf:
        for idx, page in enumerate(pdf.pages, 1):
            issues: list[str] = []
            txt = page.extract_text() or ""
            if "[[" in txt or "]]" in txt:
                issues.append("stray_markup_brackets")
            if "\ufffd" in txt:
                issues.append("replacement_glyph")
            if len(txt.strip()) < min_chars:
                issues.append(f"short_text({len(txt.strip())})")

            words = page.extract_words()
            body = [w for w in words if w["top"] < footer_y]
            if body:
                if min(w["x0"] for w in body) < left_limit:
                    issues.append(f"left_overflow({min(w['x0'] for w in body):.1f})")
                if max(w["x1"] for w in body) > right_limit:
                    issues.append(f"right_overflow({max(w['x1'] for w in body):.1f})")
                if max(w["bottom"] for w in body) > footer_y - 3.0:
                    issues.append(f"near_footer({max(w['bottom'] for w in body):.1f})")

            # Word-pair intersection check (ignores short 1-2 char math tokens)
            long_words = [w for w in body if len(w["text"]) > 2]
            for i, a in enumerate(long_words):
                for b in long_words[i + 1:]:
                    ix = min(a["x1"], b["x1"]) - max(a["x0"], b["x0"])
                    iy = min(a["bottom"], b["bottom"]) - max(a["top"], b["top"])
                    if ix > 3.0 and iy > 3.0:
                        issues.append(f"word_overlap({a['text']!r}/{b['text']!r})")
                        break

            if slides is not None and idx - 1 < len(slides):
                emu = 12700.0
                sh_list = [
                    s for s in slides[idx - 1].shapes
                    if s.left is not None and s.top is not None and s.width is not None and s.height is not None
                ]
                rects = [
                    (s.left / emu, s.top / emu, (s.left + s.width) / emu, (s.top + s.height) / emu)
                    for s in sh_list
                    if s.shape_type == 1 and s.width / emu > 40 and s.height / emu > 25
                ]
                pics = [
                    (s.left / emu, s.top / emu, (s.left + s.width) / emu, (s.top + s.height) / emu)
                    for s in sh_list
                    if s.shape_type == 13
                ]
                tbls = [
                    (s.left / emu, s.top / emu, (s.left + s.width) / emu, (s.top + s.height) / emu)
                    for s in sh_list
                    if s.has_table
                ]
                non_title = [w for w in body if w["top"] >= 75]
                for rx0, ry0, rx1, ry1 in rects:
                    in_card = [
                        w for w in non_title
                        if rx0 - 2 <= w["x0"] and w["x1"] <= rx1 + 4 and ry0 - 2 <= w["top"] <= ry1 + 2
                    ]
                    if in_card and max(w["bottom"] for w in in_card) > ry1 + 1.5:
                        issues.append(f"card_overflow(y={max(w['bottom'] for w in in_card):.1f}>{ry1:.1f})")
                for px0, py0, px1, py1 in pics:
                    if px0 < left_limit or px1 > right_limit or py1 > footer_y - 1.0:
                        issues.append(f"pic_overflow([{px0:.1f}..{px1:.1f}],y1={py1:.1f})")
                    if check_pic_hits:
                        hits = [
                            w for w in non_title
                            if w["x1"] > px0 + 3 and w["x0"] < px1 - 3 and w["bottom"] > py0 + 3 and w["top"] < py1 - 3
                        ]
                        if hits:
                            issues.append(f"pic_text_hit({hits[0]['text']!r})")
                for tx0, ty0, tx1, ty1 in tbls:
                    if tx0 < left_limit or tx1 > right_limit or ty1 > footer_y - 1.0:
                        issues.append(f"table_overflow([{tx0:.1f}..{tx1:.1f}],y1={ty1:.1f})")

            if issues:
                findings.append({"page": idx, "issues": issues})
    return findings

