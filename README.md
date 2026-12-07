# slides-translate (PDF to Editable German Slides)

Pipeline for converting English lecture PDFs into **editable** German PowerPoint (`.pptx`) and Apple Keynote (`.key`) decks—preserving vector/raster figures without baked-in text, native tables, inline formatting, rotated labels, and native OOXML (`<a14:m><m:oMath>`) math equations.

## Pipeline Overview

```
Source PDF
  │
  ├─► [1] extract_pdf.py   PDFMiner char stream + pdfplumber tables + pypdfium2 text-stripped graphics + OMML math
  ├─► [2] translate.py     Markup-preserving German ML translation via `pi -p` with disk caching
  ├─► [3] build_pptx.py    Editable PPTX reconstruction (`python-pptx` + OOXML math + obstacle-aware layout)
  └─► [4] keynote_export.py  Keynote 14.2 AppleScript `.pptx` -> `.key` & QA `.pdf`, plus 3x3 PNG QA grids
```

## Module Map

| File | Responsibility |
|---|---|
| [run_pipeline.py](run_pipeline.py) | CLI entrypoint and `DECKS` configuration (`09.Reg`, `02.Data`) |
| [extract_pdf.py](extract_pdf.py) | Extracts runs, bullets, sub/superscripts, `[[VEC:x]]` accents, tables, OMML display equations, rotated labels, and text-stripped graphics crops |
| [cid_maps.py](cid_maps.py) | Verified `(font_base, cid)` Unicode overrides (`CambriaMath`, `Wingdings-Regular`, `SegoeUISymbol`, `ArialMT`, `SymbolMT`) and italic math CID set |
| [omml.py](omml.py) | OOXML `<a14:m><m:oMath>` builders and verified per-slide `DISPLAY_FORMULAS` registry |
| [translate.py](translate.py) | Serializes paragraphs to inline markup (`[[B]]`, `[[I]]`, `[[SUB]]`, `[[SUP]]`, `[[C:HEX]]`, `[[A:IDX]]`), translates via `pi -p` in batches with disk caching, and restores runs |
| [build_pptx.py](build_pptx.py) | Reconstructs slides using a Keynote/PPTX template, obstacle-aware textbox sizing, per-row table font fitting, and native OOXML equations |
| [keynote_export.py](keynote_export.py) | Drives Keynote via `osascript` to save `.key` and export QA `.pdf`, then renders 3x3 PNG contact sheets via `pdftoppm` |
| [setup_venv.sh](setup_venv.sh) | One-time Python 3.13 `.venv` setup |
| [requirements.txt](requirements.txt) | Python package pins |
| [LEARNINGS.md](LEARNINGS.md) | Engineering notes, PDF/OMML/Keynote pitfalls, and layout solutions discovered during development |

## Prerequisites

- **macOS** with **Keynote** (tested with Keynote 14.2) for `.pptx` → `.key` + QA `.pdf` export
- **Poppler** (`pdftoppm` on `PATH`) for QA PNG rendering (`brew install poppler`)
- **Python 3.13+**
- **`pi` CLI** (`/opt/homebrew/bin/pi`) configured with LLM access (default `xai/grok-4.7`, fallback `zai/glm-5.4`) for `translate.py`

## Setup

```bash
./setup_venv.sh
```

## Usage

Run a configured deck end-to-end:

```bash
./.venv/bin/python run_pipeline.py 09.Reg
./.venv/bin/python run_pipeline.py 02.Data
```

Options:
- `--model <provider/model>` — override the translation model (default `xai/grok-4.7`)
- `--skip-keynote` — stop after building the `.pptx` in `build/`

### Configuration Notes

`run_pipeline.py` (`DEST_ROOT`, `DECKS`) and `build_pptx.py` (`TEMPLATE_PPTX`) currently point to local filesystem paths for the source lecture PDFs, template `.pptx`, and output `.key` folders. Adjust those constants when running in a new environment or adding a new deck.

## Adding a New Deck

1. Register the source PDF and destination path in `DECKS` (`run_pipeline.py`) and cover subtitle in `COVER_SUBTITLES` (`build_pptx.py`).
2. Audit `KNOWN_TABLE_PAGES` (`extract_pdf.py`) so only real data tables are extracted as native PowerPoint tables (preventing diagram boxes from being misclassified as tables).
3. Audit any plot/axis text that should remain baked into vector figures and list their regions in `KEEP_GRAPHIC_TEXT_BOXES` (`extract_pdf.py`).
4. Add any display equations that require multi-line/fraction layout to `DISPLAY_FORMULAS` (`omml.py`), and verify any custom math CIDs in `cid_maps.py`.
5. Run `run_pipeline.py <deck_key>` and inspect the generated QA PDF/grids in `build/`.

See [LEARNINGS.md](LEARNINGS.md) for the detailed technical rationale behind each stage.
