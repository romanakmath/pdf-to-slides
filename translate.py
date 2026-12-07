"""LLM slide translation via `pi -p` with German ML terminology and inline-markup preservation."""

from __future__ import annotations

import json
import re
import subprocess
from dataclasses import replace
from pathlib import Path
from typing import Any

from extract_pdf import ParagraphData, RunData, SlideData, TableCellData

PI_BIN = "/opt/homebrew/bin/pi"

SYSTEM_PROMPT = """You are translating university Machine Learning lecture slides from English to German.
Follow the exact conventions of existing German ML4DS slides:
- Style: concise academic German lecture phrasing (not wordy). Keep ~15-20% compactness where natural so text fits slide boxes.
- Terminology:
  - Lecture / Course: Vorlesung: Maschinelles Lernen
  - Outline: Übersicht (or Überblick)
  - Overview and Reading: Überblick und Literatur
  - Hands on experience: Praktische Übung
  - Acknowledgements: Danksagungen (keep "Prof. Dr. Eirini Ntoutsi" and all person names verbatim; "KDD I lecture at LMU Munich" -> "KDD I-Vorlesung an der LMU München")
  - Thank you / Questions/Feedback/Wishes?: Vielen Dank / Fragen/Feedback/Wünsche?
  - Problem formulation: Problemformulierung
  - supervised learning / unsupervised learning: überwachtes Lernen / unüberwachtes Lernen
  - classification / regression: Klassifizierung / Regression
  - class attribute / predictive attribute / feature space: Klassenattribut / Prädiktorattribut (oder Merkmal) / Merkmalsraum
  - instance / training set: Instanz / Trainingsdatensatz
  - discrete / continuous: diskret / kontinuierlich (stetig)
  - empirical error / empirical loss / loss function: empirischer Fehler / empirischer Verlust / Verlustfunktion
  - squared-error loss / absolute-value loss: quadratischer Verlust / Betragsverlust
  - univariate / multivariate linear regression: univariate / multivariate lineare Regression
  - slope / intercept (offset) / bias term: Steigung / Achsenabschnitt (Offset) / Bias-Term
  - weight vector: Gewichtsvektor
  - gradient descent / learning rate / step size: Gradientenabstieg / Lernrate / Schrittweite
  - polynomial regression: polynomiale Regression
  - overfitting / underfitting / regularization: Overfitting / Underfitting / Regularisierung (use "Overfitting (Überanpassung)" only if the source text is a standalone heading or full sentence explaining it; for short plot labels keep simply "Underfitting", "Overfitting", "Bestes Modell")
  - sparse models: dünn besetzte (sparse) Modelle
  - hyperplane / decision boundary: Hyperebene / Entscheidungsgrenze
  - hard threshold / soft threshold / step function: harter Schwellenwert / weicher Schwellenwert / Stufenfunktion
  - logistic regression / sigmoid unit / activation function: logistische Regression / Sigmoid-Einheit / Aktivierungsfunktion
  - data / instances / features (attributes): Daten / Instanzen / Merkmale (Attribute)
  - nominal / ordinal / binary / dichotomous: nominal / ordinal / binär / dichotom
  - central tendency / mean / median / mode: Lagemaße (zentrale Tendenz) / Mittelwert / Median / Modus
  - spread / variance / standard deviation / range / interquartile range: Streuungsmaße / Varianz / Standardabweichung / Spannweite / Interquartilsabstand
  - covariance / correlation / chi-square: Kovarianz / Korrelation / Chi-Quadrat
  - normalization / min-max / z-score: Normalisierung / Min-Max-Normalisierung / Z-Score-Normalisierung
  - proximity / similarity / dissimilarity / distance: Proximität / Ähnlichkeit / Unähnlichkeit / Distanz
  - KDD process: Selection -> Auswahl, Preprocessing/Cleaning -> Vorverarbeitung/Bereinigung, Transformation -> Transformation, Machine Learning/Data Mining -> Maschinelles Lernen/Data Mining, Evaluation -> Evaluation
- CRITICAL FORMATTING RULES:
  1. Preserve all inline markers EXACTLY as written: [[B]]...[[/B]], [[I]]...[[/I]], [[SUB]]...[[/SUB]], [[SUP]]...[[/SUP]], [[C:HEX]]...[[/C]], [[A:IDX]]...[[/A]], and [[VEC:x]].
  2. Do NOT translate mathematical expressions, variable names (X, Y, w, h(), f(x), L_1, L_2), URLs, or person names.
  3. Return ONLY a valid JSON object mapping each string ID to its German translation. No markdown fences or commentary."""

_SKIP_PATTERNS = [
    re.compile(r"^\s*$"),
    re.compile(r"^[\d.,+\-*/=<>≤≥≠≈∈⊆·()\[\]{}\s%K]+$"),
    re.compile(r"^https?://\S+$"),
    re.compile(r"^Prof\.\s*Dr\.\s*Eirini\s*Ntoutsi$"),
]

_TAG_RE = re.compile(r"(\[\[/?(?:B|I|SUB|SUP|C(?::[0-9A-Fa-f]{6})?|A(?::\d+)?)\]\])")
_STRAY_TAG_RE = re.compile(r"\[\[/?(?:B|I|SUB|SUP|C(?::[0-9A-Fa-f]{6})?|A(?::\d+)?)\]\]")


def _should_skip_translation(text: str) -> bool:
    t = text.strip()
    if not t:
        return True
    for pat in _SKIP_PATTERNS:
        if pat.match(t):
            return True
    # Pure short math variable or equation without English words (e.g. "f(x)=2x+3", "W_j←w_j+...")
    if len(re.findall(r"[A-Za-z]{3,}", t)) == 0:
        return True
    return False


def paragraph_to_markup(pa: ParagraphData) -> tuple[str, RunData, list[str]]:
    """Serialize a ParagraphData into tagged markup, returning (markup, base_run, links)."""
    if not pa.runs:
        return "", RunData(text=""), []

    # Base style = style of longest non-whitespace run with baseline == 0
    normal_runs = [r for r in pa.runs if r.text.strip() and r.baseline == 0]
    base = max(normal_runs, key=lambda r: len(r.text)) if normal_runs else pa.runs[0]
    base_run = replace(base, text="", bold=False, italic=False, baseline=0, link=None)

    links: list[str] = []
    # Check if paragraph is completely uniform in non-base formatting
    uniform = all(
        r.baseline == 0
        and r.bold == base.bold
        and r.italic == base.italic
        and r.color_hex == base.color_hex
        and r.link == base.link
        for r in pa.runs
        if r.text.strip()
    )
    if uniform:
        if base.link:
            links.append(base.link)
        return "".join(r.text for r in pa.runs), replace(base, text=""), links

    out: list[str] = []
    for r in pa.runs:
        txt = r.text
        if not txt:
            continue
        if not txt.strip():
            out.append(txt)
            continue
        lead = txt[:len(txt) - len(txt.lstrip())]
        trail = txt[len(txt.rstrip()):]
        core = txt.strip()
        seg = core
        if r.link:
            if r.link not in links:
                links.append(r.link)
            lidx = links.index(r.link)
            seg = f"[[A:{lidx}]]{seg}[[/A]]"
        if r.baseline < 0:
            seg = f"[[SUB]]{seg}[[/SUB]]"
        elif r.baseline > 0:
            seg = f"[[SUP]]{seg}[[/SUP]]"
        if r.color_hex != base_run.color_hex and r.color_hex != "000000":
            seg = f"[[C:{r.color_hex}]]{seg}[[/C]]"
        if r.italic and not base_run.italic:
            seg = f"[[I]]{seg}[[/I]]"
        if r.bold and not base_run.bold:
            seg = f"[[B]]{seg}[[/B]]"
        out.append(f"{lead}{seg}{trail}")
    return "".join(out), base_run, links


def markup_to_runs(markup: str, base_run: RunData, links: list[str]) -> list[RunData]:
    """Parse [[B]]/[[I]]/[[SUB]]/[[SUP]]/[[C:HEX]]/[[A:idx]] back into RunData list."""
    bold = base_run.bold
    italic = base_run.italic
    sub_depth = 0
    sup_depth = 0
    color_stack = [base_run.color_hex]
    link_stack: list[str | None] = [base_run.link]

    runs: list[RunData] = []
    for part in _TAG_RE.split(markup):
        if not part:
            continue
        if part == "[[B]]":
            bold = True
        elif part == "[[/B]]":
            bold = base_run.bold
        elif part == "[[I]]":
            italic = True
        elif part == "[[/I]]":
            italic = base_run.italic
        elif part == "[[SUB]]":
            sub_depth += 1
        elif part == "[[/SUB]]":
            sub_depth = max(0, sub_depth - 1)
        elif part == "[[SUP]]":
            sup_depth += 1
        elif part == "[[/SUP]]":
            sup_depth = max(0, sup_depth - 1)
        elif part.startswith("[[C:") and part.endswith("]]"):
            color_stack.append(part[4:-2].upper())
        elif part == "[[/C]]":
            if len(color_stack) > 1:
                color_stack.pop()
        elif part.startswith("[[A:") and part.endswith("]]"):
            idx = int(part[4:-2])
            link_stack.append(links[idx] if 0 <= idx < len(links) else None)
        elif part == "[[/A]]":
            if len(link_stack) > 1:
                link_stack.pop()
        else:
            clean_part = _STRAY_TAG_RE.sub("", part)
            clean_part = re.sub(r"(\S)→", r"\1 →", clean_part)
            if not clean_part:
                continue
            bl = -25000 if sub_depth > 0 else (30000 if sup_depth > 0 else 0)
            col = color_stack[-1]
            lnk = link_stack[-1]
            if (
                runs
                and runs[-1].bold == bold
                and runs[-1].italic == italic
                and runs[-1].baseline == bl
                and runs[-1].color_hex == col
                and runs[-1].link == lnk
            ):
                runs[-1].text += clean_part
            else:
                runs.append(RunData(
                    text=clean_part,
                    font=base_run.font,
                    size_pt=base_run.size_pt,
                    bold=bold,
                    italic=italic,
                    color_hex=col,
                    baseline=bl,
                    link=lnk,
                ))
    return runs


def _call_pi_json(items: dict[str, str], context_note: str, model: str) -> dict[str, str]:
    prompt = (
        f"{SYSTEM_PROMPT}\n\n"
        f"Slide batch context: {context_note}\n\n"
        f"Translate the values of this JSON object into German:\n"
        f"{json.dumps(items, ensure_ascii=False, indent=2)}"
    )
    cmd = [
        PI_BIN, "-p",
        "--model", model,
        "--no-tools",
        "--no-session",
        "--no-context-files",
        "--no-extensions",
        "--no-skills",
        "--thinking", "off",
        prompt,
    ]
    res = subprocess.run(cmd, capture_output=True, text=True, check=True, timeout=180)
    raw = res.stdout.strip()
    # Strip optional markdown code fences
    if raw.startswith("```"):
        raw = re.sub(r"^```(?:json)?\s*", "", raw)
        raw = re.sub(r"\s*```$", "", raw)
    # Extract first JSON object
    m = re.search(r"\{.*\}", raw, re.DOTALL)
    if not m:
        raise ValueError(f"LLM did not return JSON: {raw[:400]}")
    parsed = json.loads(m.group(0))
    return {str(k): str(v) for k, v in parsed.items()}


def translate_slides(
    slides: list[SlideData],
    cache_path: Path,
    model: str = "xai/grok-4.7",
    batch_size: int = 6,
) -> list[SlideData]:
    """Translate all text_boxes and table cells across slides with disk caching."""
    cache: dict[str, str] = {}
    if cache_path.exists():
        cache = json.loads(cache_path.read_text())

    # Collect translatable items (skip cover page 1 since cover is constructed deterministically)
    pending: list[tuple[str, str, str]] = []  # (key, markup, slide_title)
    meta: dict[str, tuple[RunData, list[str]]] = {}

    for s in slides:
        if s.is_cover:
            continue
        ctx = f"p{s.page_num:02d}: {s.title or ''}"
        for tb_i, tb in enumerate(s.text_boxes):
            for p_i, pa in enumerate(tb.paragraphs):
                markup, base_run, links = paragraph_to_markup(pa)
                key = f"p{s.page_num:02d}_tb{tb_i}_p{p_i}"
                meta[key] = (base_run, links)
                if not _should_skip_translation(markup) and markup not in cache:
                    pending.append((key, markup, ctx))
        for t_i, tbl in enumerate(s.tables):
            for r_i, row in enumerate(tbl.rows):
                for c_i, cell in enumerate(row):
                    txt = cell.text.strip()
                    key = f"p{s.page_num:02d}_t{t_i}_r{r_i}_c{c_i}"
                    if not _should_skip_translation(txt) and txt not in cache:
                        pending.append((key, txt, ctx))

    # Deduplicate identical source strings to save tokens & ensure consistent translations
    unique_to_translate: dict[str, str] = {}
    ctx_map: dict[str, str] = {}
    for _, src, ctx in pending:
        if src not in unique_to_translate:
            uid = f"s{len(unique_to_translate):04d}"
            unique_to_translate[src] = uid
            ctx_map[uid] = ctx

    items_list = [(uid, src) for src, uid in unique_to_translate.items()]
    for start in range(0, len(items_list), 35):
        chunk = items_list[start:start + 35]
        id_to_src = {uid: src for uid, src in chunk}
        ctxs = sorted({ctx_map[uid] for uid, _ in chunk})
        print(f"Translating batch {start // 35 + 1} ({len(chunk)} strings) with {model}...")
        try:
            translated = _call_pi_json(id_to_src, "; ".join(ctxs[:6]), model=model)
        except Exception as exc:
            print(f"Primary model {model} failed ({exc}); falling back to zai/glm-5.4...")
            translated = _call_pi_json(id_to_src, "; ".join(ctxs[:6]), model="zai/glm-5.4")
        for uid, src in id_to_src.items():
            if uid in translated:
                cache[src] = translated[uid]
        cache_path.parent.mkdir(parents=True, exist_ok=True)
        cache_path.write_text(json.dumps(cache, indent=2, ensure_ascii=False))

    # Apply translations to a fresh copy of slides
    out_slides: list[SlideData] = []
    for s in slides:
        if s.is_cover:
            out_slides.append(s)
            continue
        new_tbs = []
        for tb_i, tb in enumerate(s.text_boxes):
            new_pas = []
            for p_i, pa in enumerate(tb.paragraphs):
                key = f"p{s.page_num:02d}_tb{tb_i}_p{p_i}"
                markup, _, _ = paragraph_to_markup(pa)
                base_run, links = meta[key]
                de_markup = cache.get(markup, markup)
                new_runs = markup_to_runs(de_markup, base_run, links)
                new_pas.append(replace(pa, runs=new_runs))
            new_tbs.append(replace(tb, paragraphs=new_pas))

        new_tbls = []
        for t_i, tbl in enumerate(s.tables):
            new_rows = []
            for r_i, row in enumerate(tbl.rows):
                new_row: list[TableCellData] = []
                for c_i, cell in enumerate(row):
                    src = cell.text.strip()
                    de = cache.get(src, cell.text)
                    new_row.append(replace(cell, text=de))
                new_rows.append(new_row)
            new_tbls.append(replace(tbl, rows=new_rows))

        de_title = cache.get(s.title, s.title) if s.title else None
        out_slides.append(replace(s, title=de_title, text_boxes=new_tbs, tables=new_tbls))

    return out_slides
