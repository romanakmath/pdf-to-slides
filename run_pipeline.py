"""End-to-end PDF -> German PPTX -> Keynote (.key + QA PDF/PNGs) pipeline."""

from __future__ import annotations

import argparse
from pathlib import Path

from build_pptx import build_pptx
from extract_pdf import extract_deck, save_extracted_json
from keynote_export import convert_pptx_to_key_and_pdf, render_qa_grids
from translate import translate_slides

DEST_ROOT = Path(
    "/Users/roman/Dropbox/My_businesses/educx/Moduldokumentationen/"
    "ML_Vorlesungen für Tag 1 bis 15_Roman"
)

DECKS = {
    "09.Reg": {
        "src_pdf": Path(
            "/Users/roman/Dropbox/My_businesses/educx/Machine Learning & KI/"
            "Vorlesungen für Tag 1 bis 15-20250609/Slides_to_edit/09.ML4DS.Regression.pdf"
        ),
        "out_dir": DEST_ROOT / "ML_TagX_Regularization",
        "out_stem": "09.ML4DS.Regression_de",
    },
    "02.Data": {
        "src_pdf": Path(
            "/Users/roman/Dropbox/My_businesses/educx/Machine Learning & KI/"
            "Vorlesungen für Tag 1 bis 15-20250609/Slides_to_edit/02.ML4DS.Data.pdf"
        ),
        "out_dir": DEST_ROOT / "ML_TagX_Data",
        "out_stem": "02.ML4DS.Data_de",
    },
}


def run_deck(deck_key: str, model: str = "xai/grok-4.7", skip_keynote: bool = False) -> None:
    cfg = DECKS[deck_key]
    build_dir = Path("/Users/roman/Dropbox/Code/slides-translate/build")
    assets_dir = build_dir / f"assets_{deck_key}"
    extracted_json = build_dir / f"{deck_key}_extracted.json"
    trans_cache = build_dir / f"{deck_key}_translations.json"
    out_pptx = build_dir / f"{cfg['out_stem']}.pptx"
    qa_pdf = build_dir / f"{cfg['out_stem']}_qa.pdf"
    qa_dir = build_dir / f"qa_{deck_key}"
    out_key = cfg["out_dir"] / f"{cfg['out_stem']}.key"

    print(f"[1/4] Extracting {cfg['src_pdf'].name}...")
    slides = extract_deck(cfg["src_pdf"], deck_key, assets_dir)
    save_extracted_json(slides, extracted_json)
    print(f"      Extracted {len(slides)} slides.")

    print(f"[2/4] Translating to German (model={model}, cache={trans_cache.name})...")
    de_slides = translate_slides(slides, trans_cache, model=model)

    print(f"[3/4] Building PPTX -> {out_pptx}...")
    build_pptx(de_slides, out_pptx)

    if not skip_keynote:
        print(f"[4/4] Converting via Keynote 14.2 -> {out_key} + QA grids...")
        convert_pptx_to_key_and_pdf(out_pptx, out_key, qa_pdf)
        grids = render_qa_grids(qa_pdf, qa_dir, deck_key)
        print(f"      Done! Generated {len(grids)} QA grids in {qa_dir}")
        for g in grids:
            print(f"        {g}")


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("deck", choices=sorted(DECKS.keys()))
    ap.add_argument("--model", default="xai/grok-4.7")
    ap.add_argument("--skip-keynote", action="store_true")
    args = ap.parse_args()
    run_deck(args.deck, model=args.model, skip_keynote=args.skip_keynote)


if __name__ == "__main__":
    main()
