# slides-translate (PDF to Editable German Slides)

Pipeline and reusable slide-authoring toolkit for converting English lecture PDFs into **editable** German PowerPoint (`.pptx`) and Apple Keynote (`.key`) decks—preserving vector/raster figures without baked-in text, native tables, inline formatting, rotated labels, and native OOXML (`<a14:m><m:oMath>`) math equations—plus scripts to author new German lecture decks in the same house style.

## Pipeline Overview

```
Source PDF
  │
  ├─► [1] extract_pdf.py   PDFMiner char stream + pdfplumber tables + pypdfium2 text-stripped graphics + OMML math
  ├─► [2] translate.py     Markup-preserving German ML translation via `pi -p` with disk caching
  ├─► [3] build_pptx.py    Editable PPTX reconstruction (`python-pptx` + OOXML math + obstacle-aware layout)
  └─► [4] keynote_export.py  Keynote 14.2 AppleScript `.pptx` -> `.key` & QA `.pdf`, 3x3 PNG QA grids, `pdfplumber` audit
```

## Module Map

| File | Responsibility |
|---|---|
| [run_pipeline.py](run_pipeline.py) | CLI entrypoint and `DECKS` configuration (`09.Reg`, `02.Data`) |
| [extract_pdf.py](extract_pdf.py) | Extracts runs, bullets, sub/superscripts, `[[VEC:x]]` accents, tables, OMML display equations, rotated labels, and text-stripped graphics crops |
| [cid_maps.py](cid_maps.py) | Verified `(font_base, cid)` Unicode overrides (`CambriaMath`, `Wingdings-Regular`, `SegoeUISymbol`, `ArialMT`, `SymbolMT`) and italic math CID set |
| [omml.py](omml.py) | OOXML `<a14:m><m:oMath>` builders (`m_acc`, `m_vec`, `m_hat`, fractions, n-ary sums, etc.) and verified per-slide `DISPLAY_FORMULAS` registry |
| [translate.py](translate.py) | Serializes paragraphs to inline markup (`[[B]]`, `[[I]]`, `[[SUB]]`, `[[SUP]]`, `[[C:HEX]]`, `[[A:IDX]]`), translates via `pi -p` in batches with disk caching, and restores runs |
| [build_pptx.py](build_pptx.py) | Reconstructs slides using a Keynote/PPTX template, obstacle-aware textbox sizing, per-row table font fitting, and native OOXML equations |
| [deck_helpers.py](deck_helpers.py) | Reusable house-style slide authoring helpers (cover, `Übersicht` agenda, rich `[[R/B/K/C/I/SUB/SUP/VEC:...]]` bullets, cards, flow strips, OMML formula boxes, styled tables, closing slides) |
| [keynote_export.py](keynote_export.py) | Drives Keynote via `osascript` to save `.key` and export QA `.pdf`, renders 3x3 PNG contact sheets via `pdftoppm`, and runs `audit_qa_pdf()` |
| [decks/nn_tag07/](decks/nn_tag07/) | From-scratch Tag 7 lecture deck on text classification, tokenization, embeddings & PyTorch (`generate_plots.py`, `build_deck.py`) |
| [tests/test_slides_helpers.py](tests/test_slides_helpers.py) | Unit tests for OMML accents, rich markup parsing, slide helpers, and `audit_qa_pdf()` |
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

Build the from-scratch Tag 7 lecture deck (`build/nn_tag07/` + `.key`):

```bash
# 1. Generate plots (in an environment with matplotlib, numpy, torch, scikit-learn)
../educx/alle_aufgaben/.venv/bin/python decks/nn_tag07/generate_plots.py

# 2. Build 38-slide PPTX, export .key + QA PDF via Keynote, render QA grids, and run audit_qa_pdf()
./.venv/bin/python decks/nn_tag07/build_deck.py
```

Run unit tests:

```bash
./.venv/bin/python -m pytest
```

### Configuration Notes

`run_pipeline.py` (`DEST_ROOT`, `DECKS`) and `build_pptx.py` (`TEMPLATE_PPTX`) currently point to local filesystem paths for the source lecture PDFs, template `.pptx`, and output `.key` folders. Adjust those constants when running in a new environment or adding a new deck.

## Adding a New Deck

1. Register the source PDF and destination path in `DECKS` (`run_pipeline.py`) and cover subtitle in `COVER_SUBTITLES` (`build_pptx.py`).
2. Audit `KNOWN_TABLE_PAGES` (`extract_pdf.py`) so only real data tables are extracted as native PowerPoint tables (preventing diagram boxes from being misclassified as tables).
3. Audit any plot/axis text that should remain baked into vector figures and list their regions in `KEEP_GRAPHIC_TEXT_BOXES` (`extract_pdf.py`).
4. Add any display equations that require multi-line/fraction layout to `DISPLAY_FORMULAS` (`omml.py`), and verify any custom math CIDs in `cid_maps.py`.
5. Run `run_pipeline.py <deck_key>` and inspect the generated QA PDF/grids in `build/`.

See [LEARNINGS.md](LEARNINGS.md) for the detailed technical rationale behind each stage.
