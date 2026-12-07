"""Keynote 14.2 AppleScript conversion (.pptx -> .key & .pdf) and PNG QA sheet rendering."""

from __future__ import annotations

import subprocess
from pathlib import Path
from PIL import Image, ImageDraw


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
