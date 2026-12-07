"""Build the German Tag 7 Keynote-ready lecture deck on text classification, tokenization, and text similarity."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[2]
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from deck_helpers import (  # noqa: E402
    BLACK,
    BLUE,
    DARK_BLUE,
    GREEN,
    LIGHT_BG,
    LIGHT_BORDER,
    NAVY,
    ORANGE,
    RED,
    WARM_BG,
    WARM_BORDER,
    add_agenda_slide,
    add_bullets,
    add_card,
    add_cover_slide,
    add_flow_cards,
    add_footer,
    add_formula_box,
    add_picture,
    add_styled_table,
    add_thank_you_slide,
    add_title,
    init_presentation,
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
    new_slide,
)
from keynote_export import audit_qa_pdf, convert_pptx_to_key_and_pdf, render_qa_grids  # noqa: E402

WORK_DIR = REPO_ROOT / "build" / "nn_tag07"
ASSETS = WORK_DIR / "assets"
OUT_PPTX = WORK_DIR / "NN_Tag7_Textklassifikation_Tokenisierung_Embeddings_de.pptx"
QA_PDF = WORK_DIR / "NN_Tag7_Textklassifikation_Tokenisierung_Embeddings_de_qa.pdf"
QA_DIR = WORK_DIR / "qa"
DEFAULT_TARGET_KEY = Path(
    "/Users/roman/Dropbox/My_businesses/educx/Neuronale Netze/Vorlesungen-2025/"
    "NN_Tag7_Lösen eines Klassifikationsproblems mit Hilfe eines neuronalen Netzes in Pytorch_Theorie/"
    "NN_Tag7_Textklassifikation_Tokenisierung_Embeddings_de.key"
)

AGENDA_ITEMS = [
    "Textklassifikation: Problem & Grundlagen",
    "Tokenisierung & Textnormalisierung",
    "Texte als Vektoren & Ähnlichkeitsmaße",
    "Dichte Wort-Embeddings (Word2Vec, Eigenschaften & Bias)",
    "Neuronale Netze für Textklassifikation in PyTorch & Ausblick",
]
FOOTER_TAG = "Vorlesung Neuronale Netze · Tag 7"


def build_all_slides(out_key: Path = DEFAULT_TARGET_KEY, skip_keynote: bool = False) -> None:
    prs = init_presentation()
    pno = 1

    # =========================================================================
    # S1: Cover
    # =========================================================================
    add_cover_slide(
        prs,
        series_title="Vorlesung: Neuronale Netze",
        course_title="Kurs: Textklassifikation, Tokenisierung & Vergleich von Texten",
        subtitle="Tag 7 · Theorie & Brückenschlag zu PyTorch (nach Jurafsky & Martin, SLP3)",
        author="Roman Krawtschenko",
    )

    # =========================================================================
    # S2: Übersicht (Sektion 1)
    # =========================================================================
    pno += 1
    add_agenda_slide(prs, pno, 0, items=AGENDA_ITEMS, footer_text=FOOTER_TAG)

    # =========================================================================
    # S3: Was ist Textklassifikation?
    # =========================================================================
    pno += 1
    s = new_slide(prs)
    add_title(s, "Was ist Textklassifikation?")
    add_bullets(
        s, 53.2, 96.0, 855.0, 255.0,
        [
            (1, "[[R:Aufgabe]]: Ordne einem Eingabetext [[I:d]] eine Klasse aus einer festen Menge [[I:Y]] = {[[I:y]][[SUB:1]], …, [[I:y]][[SUB:K]]} zu."),
            (2, "Ausgabe: vorhergesagte Klasse ŷ ∈ [[I:Y]] oder Wahrscheinlichkeitsverteilung [[I:P]]([[I:y]] | [[I:d]])"),
            (1, "Typische Anwendungen im NLP:"),
            (2, "[[B:Themen- & Newsgroup-Zuordnung]] (z. B. 20 Newsgroups), [[B:Spam-Erkennung]], [[B:Sentimentanalyse]]"),
            (2, "[[B:Autorschaftserkennung]] (Wer schrieb den Text?) und [[B:Spracherkennung]]"),
            (1, "[[R:Zentrale Hürde]]: Ein neuronales Netz rechnet nur mit [[R:Zahlenvektoren fester Länge]] – Rohtext ist aber eine Zeichenkette variabler Länge!"),
        ],
        l1_size=18.5, l2_size=16.5,
    )
    add_flow_cards(
        s, 53.2, 368.0, 192.0, 106.0,
        [
            ("1. Rohtext d", ["„The rocket lifts off…“", "variable Länge"], LIGHT_BG, DARK_BLUE, NAVY),
            ("2. Tokenisierung", ["Wörter / Subwords", "Vokabular-Index"], LIGHT_BG, DARK_BLUE, NAVY),
            ("3. Vektorisierung", ["BoW / TF-IDF / Embedding", "feste Dimension d"], WARM_BG, ORANGE, "A64D12"),
            ("4. Klassifikator", ["LogReg / MLP / PyTorch", "ŷ = argmax P(y | x)"], "EEF6EE", GREEN, GREEN),
        ],
        gap=29.0, title_size=14.5, body_size=13.0, arrow_color=BLUE,
    )
    add_footer(s, pno, "Quelle: Jurafsky & Martin (SLP3), Kap. 4.1 & Folien logreg25aug · Praxis: Tag 7")

    # =========================================================================
    # S4: Vom Problem zur Pipeline: Training & Inferenz
    # =========================================================================
    pno += 1
    s = new_slide(prs)
    add_title(s, "Vom Problem zur Pipeline: Zwei Phasen")
    add_card(
        s, 53.2, 98.0, 416.0, 215.0,
        "Phase 1: Training (auf gelabelten Texten)",
        [
            "• Gegeben [[I:m]] Paare ([[I:d]][[SUP:(i)]], [[I:y]][[SUP:(i)]]) aus dem Trainingsset.",
            "• [[R:Vokabular V nur aus Trainingsdaten bauen!]] (Sonst Data Leakage in die Testmenge.)",
            "• Merkmale [[VEC:x]] extrahieren und Gewichte [[I:W]], [[VEC:b]] mittels [[B:Cross-Entropy-Loss]] & Gradientenabstieg lernen.",
        ],
        fill_hex=LIGHT_BG, border_hex=DARK_BLUE, title_color=NAVY, title_size=16.5, body_size=15.0,
    )
    add_card(
        s, 491.0, 98.0, 416.0, 215.0,
        "Phase 2: Test / Inferenz (ungesehene Texte)",
        [
            "• Wende denselben Tokenizer und das [[B:fixierte Trainingsvokabular V]] an.",
            "• Unbekannte Wörter ([[R:OOV]]) fallen bei Bag-of-Words heraus oder werden durch Subwords zerlegt.",
            "• Berechne Logits [[VEC:z]] und Wahrscheinlichkeiten [[I:P]]([[I:y]] | [[VEC:x]]).",
        ],
        fill_hex=WARM_BG, border_hex=ORANGE, title_color="A64D12", title_size=16.5, body_size=15.0,
    )
    add_bullets(
        s, 53.2, 332.0, 855.0, 165.0,
        [
            (1, "[[B:Praxis-Brücke Tag 7 (20 Newsgroups)]]: 4 Themen – [[C:comp.graphics]], [[C:rec.autos]], [[C:sci.space]], [[C:soc.religion.christian]]"),
            (2, "800 Trainings- und 320 Testbeiträge; Kopf-/Fußzeilen & Zitate entfernt ([[C:remove=(\"headers\",\"footers\",\"quotes\")]]), damit das Netz [[R:Inhalt]] statt Absender lernt."),
        ],
        l1_size=17.5, l2_size=15.5,
    )
    add_footer(s, pno, "Quelle: SLP3, Kap. 4.2 & 4.10 · Praxis: Tag 7 Notebook (Meilenstein 5)")

    # =========================================================================
    # S5: Übersicht (Sektion 2)
    # =========================================================================
    pno += 1
    add_agenda_slide(prs, pno, 1, items=AGENDA_ITEMS, footer_text=FOOTER_TAG)

    # =========================================================================
    # S6: Was ist ein Wort? Types, Instances & Sprachvielfalt
    # =========================================================================
    pno += 1
    s = new_slide(prs)
    add_title(s, "Was ist ein Wort? Types, Instances & Sprachvielfalt")
    add_bullets(
        s, 53.2, 96.0, 855.0, 260.0,
        [
            (1, "Beispielsatz: [[I:„They picnicked by the pool, then lay back on the grass and looked at the stars.“]]"),
            (2, "[[B:Word Instances (N)]]: 16 laufende Wörter (18, falls Punkt & Komma als Tokens zählen)"),
            (2, "[[B:Word Types (|V|)]]: 14 eindeutige Wortformen („the“ erscheint dreimal)"),
            (1, "[[R:Warum „Leerzeichen = Wort“ weltweit scheitert]]:"),
            (2, "Viele Schriftsysteme (Chinesisch, Japanisch, Thai) kennen [[R:keine Wort-Leerzeichen]]:"),
            (3, "„[[B:姚明进入总决赛]]“ (Yao Ming erreicht das Finale) → 3 Wörter (CTB) vs. 5 Wörter (PKU) vs. 7 Zeichen"),
            (2, "Auch im Englischen/Deutschen mehrdeutig: Klitika ([[C:don't]], [[C:I'm]]), Bindestriche ([[C:e-mail]]), Abkürzungen ([[C:U.S.A.]]), Zahlen ([[C:3.5]], [[C:3D]])"),
        ],
        l1_size=18.0, l2_size=16.0, l3_size=14.8,
    )
    add_card(
        s, 53.2, 376.0, 855.0, 114.0,
        "Sprachdaten variieren stark (SLP3 Kap. 2.1)",
        [
            "• Gesprochene Sprache enthält Wortfragmente ([[I:main- mainly]]) und Füllwörter ([[I:uh]], [[I:um]]).",
            "• Groß-/Kleinschreibung hängt von der Aufgabe ab: [[I:They]] ≈ [[I:they]] für Themensuche, aber [[I:US]] ≠ [[I:us]] bei Eigennamen & Sentiment.",
        ],
        fill_hex=LIGHT_BG, border_hex=LIGHT_BORDER, title_color=NAVY, title_size=15.0, body_size=14.5,
    )
    add_footer(s, pno, "Quelle: Jurafsky & Martin (SLP3), Kap. 2.1 & Folien tokens_jan26")

    # =========================================================================
    # S7: Das OOV-Problem: Herdan- / Heaps-Gesetz
    # =========================================================================
    pno += 1
    s = new_slide(prs)
    add_title(s, "Das OOV-Problem: Herdan- / Heaps-Gesetz")
    add_bullets(
        s, 53.2, 98.0, 445.0, 275.0,
        [
            (1, "Je größer der Korpus [[I:N]], desto mehr neue Wortformen [[I:|V|]] tauchen auf – das Wachstum [[R:endet nie]]:"),
            (2, "Shakespeare: 884k Wörter → 29k Types"),
            (2, "COCA-Korpus: 440M Wörter → 2M Types"),
            (2, "Google n-grams: 1 Bio. → >13M Types"),
            (1, "Zwei Wortklassen treiben das Gesetz:"),
            (2, "[[B:Funktionswörter]] ([[I:the, of, a]]): früh gesättigt (Anfangssteigung γ ≈ 1)"),
            (2, "[[B:Inhaltswörter & Namen]]: wachsen unbegrenzt (β ≈ 0,44–0,56+)"),
            (1, "Folge: Im Test erscheinen immer [[R:unbekannte Wörter (Out-of-Vocabulary, OOV)]]!")
        ],
        l1_size=16.5, l2_size=14.8,
    )
    heaps_omml = (
        m_delim(m_r("V"), beg="|", end="|")
        + m_txt(" = ")
        + m_r("k") + m_txt(" · ")
        + m_sup(m_r("N"), m_r("β"))
        + m_txt("   (0 < ") + m_r("β") + m_txt(" < 1)")
    )
    add_formula_box(s, 53.2, 412.0, 435.0, 68.0, heaps_omml, font_size_pt=18.5)
    add_picture(s, ASSETS / "fig_heaps_law.png", 506.0, 106.0, 415.0)
    add_footer(s, pno, "Quelle: SLP3, Kap. 2.1, Abb. 2.1–2.2 & Gl. 2.5 (Herdan 1960 / Heaps 1978)")

    # =========================================================================
    # S8: Morphologie & warum Morpheme als Tokens schwer sind
    # =========================================================================
    pno += 1
    s = new_slide(prs)
    add_title(s, "Morphologie & Grenzen von Morphem-Tokens")
    add_bullets(
        s, 53.2, 96.0, 855.0, 196.0,
        [
            (1, "[[R:Morphem]]: kleinste bedeutungstragende Einheit eines Wortes ([[I:cats]] = [[I:cat]] + [[I:-s]])"),
            (2, "[[B:Wurzeln]] ([[I:work, care]]) + [[B:Affixe]]: Flexion ([[I:-ed, -s]]) vs. Derivation ([[I:care-ful-ly]]) + [[B:Klitika]] ([[I:I've]])"),
            (1, "Warum eignen sich Morpheme dennoch kaum als universeller Tokenizer?"),
            (2, "[[B:Agglutinierend]] (Türkisch) vs. [[B:Fusionierend]] (Russisch [[I:stolom]]: [[I:-om]] kodiert Instrumental + Singular + 1. Deklination gleichzeitig – nicht sauber trennbar!)"),
            (2, "Große Spannbreite der Morphemzahl pro Wort über die 7 097 Sprachen der Welt:"),
        ],
        l1_size=17.5, l2_size=15.5,
    )
    add_picture(s, ASSETS / "fig_greenberg_scale.png", 125.0, 294.0, 710.0)
    add_footer(s, pno, "Quelle: SLP3, Kap. 2.2, Abb. 2.3 (Greenberg 1960) & Folien tokens_jan26")

    # =========================================================================
    # S9: Unicode & UTF-8: Wie Computer Zeichen speichern
    # =========================================================================
    pno += 1
    s = new_slide(prs)
    add_title(s, "Unicode & UTF-8: Repräsentation aller Schriftsysteme")
    add_bullets(
        s, 53.2, 96.0, 855.0, 232.0,
        [
            (1, "[[B:ASCII]] (128 Zeichen, 7 Bit): reicht nur für einfaches Englisch – scheitert bei Umlauten ([[I:ä, ö, ü]]), Akzenten ([[I:ñ]]), Hindi/Devanagari, Chinesisch oder Emojis."),
            (1, "[[R:Unicode 16.0]]: über [[B:150 000 Zeichen]] aus [[B:168 Schriften]], jedes mit eindeutigem [[B:Codepoint]] ([[C:U+0000]] bis [[C:U+10FFFF]]), getrennt vom visuellen Glyph."),
            (1, "[[R:UTF-8]] (Unicode Transformation Format 8): Kodierung variabler Länge (1–4 Bytes):"),
            (2, "Abwärtskompatibel zu ASCII (1 Byte), frei von Null-Bytes in Mehrbyte-Sequenzen und selbstsynchronisierend."),
            (2, "[[B:Relevanz für moderne Tokenizer]]: Subword-Verfahren laufen auf den [[B:256 möglichen UTF-8-Bytes]] – damit gibt es [[R:nie wieder unbekannte Zeichen]]!"),
        ],
        l1_size=17.5, l2_size=15.5,
    )
    add_styled_table(
        s, 53.2, 344.0,
        [140.0, 170.0, 162.0, 383.0],
        [27.0, 27.0, 27.0, 27.0, 27.0],
        [
            ["Zeichen", "Codepoint", "UTF-8 Bytes", "Typische Sprachgruppe / Verwendung"],
            ["a", "U+0061", "1 Byte (0x61)", "ASCII: Englisch, Code, Satzzeichen"],
            ["ü / ñ", "U+00FC / U+00F1", "2 Bytes (C3 BC)", "Europäische, nahöstliche & afrikanische Schriften"],
            ["进 (CJK)", "U+8FDB", "3 Bytes (E8 BF 9B)", "Chinesisch, Japanisch, Koreanisch, Devanagari"],
            ["😀", "U+1F600", "4 Bytes (F0 9F 98 80)", "Emojis, historische Schriften & Sondersymbole"],
        ],
        col_aligns=["ctr", "ctr", "ctr", "l"],
        font_size_pt=12.5,
        monospace_cols={1, 2},
    )
    add_footer(s, pno, "Quelle: SLP3, Kap. 2.3, Abb. 2.5 (Unicode 16.0 Core Spec)")

    # =========================================================================
    # S10: Tokenisierungsstrategien im Vergleich
    # =========================================================================
    pno += 1
    s = new_slide(prs)
    add_title(s, "Tokenisierungsstrategien im Überblick")
    add_styled_table(
        s, 53.2, 100.0,
        [170.0, 140.0, 180.0, 150.0, 215.0],
        [32.0, 56.0, 56.0, 56.0, 60.0],
        [
            ["Granularität", "Vokabular |V|", "Umgang mit OOV", "Sequenzlänge", "Typischer Einsatz"],
            ["Wörter (Regex / Split)", "groß (10k–1M+)", "schlecht (OOV fällt weg)", "kurz", "Klassische BoW / TF-IDF (Tag 7 PyTorch-Notebook)"],
            ["Morpheme", "mittel", "gut (falls analysierbar)", "mittel", "Linguistik; schwer automatisch über Sprachen hinweg"],
            ["Zeichen / UTF-8-Bytes", "winzig (256 Bytes)", "keine OOV-Probleme", "sehr lang (teuer)", "Byte-Modelle; zu feinkörnig für viele Klassifikatoren"],
            ["Subwords (BPE / ULM)", "moderat (50k–200k)", "zerlegt seltene Wörter sinnvoll", "kompakt & flexibel", "NLP-Standard: GPT, Llama, BERT, SentencePiece"],
        ],
        col_aligns=["l", "ctr", "l", "ctr", "l"],
        font_size_pt=12.5,
        highlight_cells={(4, 0): ("FDF4ED", RED, True)},
    )
    add_bullets(
        s, 53.2, 378.0, 855.0, 118.0,
        [
            (1, "[[R:Warum Subwords?]] Sie verbinden kompakte Sequenzen (wie Wörter) mit Robustheit gegen neue, zusammengesetzte oder unbekannte Wörter (wie Zeichen)."),
            (2, "Deterministische Tokenisierung macht Modelle und Perplexitätswerte überhaupt erst vergleichbar."),
        ],
        l1_size=17.5, l2_size=15.5,
    )
    add_footer(s, pno, "Quelle: SLP3, Kap. 2.4 & Folien tokens_jan26")

    # =========================================================================
    # S11: Subword-Tokenisierung: Byte-Pair Encoding (BPE)
    # =========================================================================
    pno += 1
    s = new_slide(prs)
    add_title(s, "Subword-Tokenisierung: Byte-Pair Encoding (BPE)")
    add_bullets(
        s, 53.2, 94.0, 435.0, 395.0,
        [
            (1, "[[B:1. BPE-Learner (Training)]] (Sennrich et al. 2016):"),
            (2, "Starte mit Einzelzeichen (bzw. UTF-8-Bytes) innerhalb vorsegmentierter Wörter."),
            (2, "Wiederhole [[I:k]]-mal: Finde das [[R:häufigste benachbarte Paar]] ([[I:t]][[SUB:L]], [[I:t]][[SUB:R]]), verschmelze zu [[I:t]][[SUB:NEU]] und füge es zu [[I:V]] hinzu."),
            (1, "[[B:2. BPE-Encoder (Inferenz)]]:"),
            (2, "Zerlege Testwörter in Zeichen/Bytes und wende die gelernten Merges [[R:gierig in Trainingsreihenfolge]] an (Test-Häufigkeiten spielen keine Rolle!)."),
            (2, "Bekanntes Wort → 1 Token; unbekanntes [[I:lower]] → [[C:low]] + [[C:er]]; [[I:rearrange]] nutzt gelerntes [[C:␣re]]."),
            (2, "Praxis: GPT-4o nutzt 200k BPE-Tokens (oft Englisch-dominiert → andere Sprachen stärker zerteilt)."),
        ],
        l1_size=16.5, l2_size=14.5,
    )
    add_card(
        s, 502.0, 96.0, 405.0, 45.0,
        "SLP3-Beispielkorpus (Wortanfang mit ␣ markiert)",
        ["[[C:set new new renew reset renew]]"],
        fill_hex=WARM_BG, border_hex=ORANGE, title_color="A64D12", title_size=13.0, body_size=12.5, center=True,
    )
    add_styled_table(
        s, 502.0, 152.0,
        [52.0, 118.0, 235.0],
        [27.0, 38.0, 40.0, 40.0, 42.0, 42.0, 40.0],
        [
            ["Schritt", "Merge (Häufigkeit)", "Korpuszustand (mit Häufigkeiten)"],
            ["Start", "–", "2× ␣ n e w  |  2× ␣ r e n e w\n1× ␣ s e t  |  1× ␣ r e s e t"],
            ["1", "(n, e) → ne  (4×)", "2× ␣ ne w  |  2× ␣ r e ne w\n1× ␣ s e t  |  1× ␣ r e s e t"],
            ["2", "(ne, w) → new  (4×)", "2× ␣ new  |  2× ␣ r e new\n1× ␣ s e t  |  1× ␣ r e s e t"],
            ["3", "(␣, r) → ␣r  (3×)", "2× ␣ new  |  2× ␣r e new\n1× ␣ s e t  |  1× ␣r e s e t"],
            ["4", "(␣r, e) → ␣re  (3×)", "2× ␣ new  |  2× ␣re new\n1× ␣re s e t  (Präfix ␣re-!)"],
            ["5–6", "(␣, new), (␣re, new)", "→ ␣new, ␣renew als Wort-Tokens"],
        ],
        col_aligns=["ctr", "l", "l"],
        font_size_pt=10.5,
        highlight_cells={(5, 1): ("FDF4ED", RED, True)},
    )
    add_footer(s, pno, "Quelle: Jurafsky & Martin (SLP3), Kap. 2.4.1–2.4.3, Abb. 2.6 (Bostrom & Durrett 2020)")

    # =========================================================================
    # S12: Reguläre Ausdrücke, Normalisierung & Tag-7-Tokenizer
    # =========================================================================
    pno += 1
    s = new_slide(prs)
    add_title(s, "Normalisierung, Reguläre Ausdrücke & Praxis in Tag 7")
    add_bullets(
        s, 53.2, 94.0, 455.0, 395.0,
        [
            (1, "[[B:Textnormalisierung]] (SLP3 Kap. 2.4.4 / 2.8):"),
            (2, "[[B:Case Folding]]: Groß-/Kleinschreibung angleichen ([[C:.lower()]])."),
            (2, "[[B:Lemmatisierung]] vs. [[B:Stemming]]: [[I:am, are, is]] → Lemma [[I:be]] bzw. Wortstamm via Porter-Stemmer ([[I:fishing → fish]])."),
            (2, "[[B:Satzsegmentierung]]: Punkt „.“ ist mehrdeutig ([[C:Dr.]], [[C:3.5]], [[C:U.S.A.]])."),
            (1, "[[B:Regex-Design]]: Balance zwischen [[R:False Negatives]] (Recall) und [[R:False Positives]] (Präzision), z. B. [[C:the]] → [[C:\\b[tT]he\\b]]."),
            (1, "[[R:Tag 7 Notebook]] (20 Newsgroups):"),
            (2, "[[C:re.findall(r\"[a-z]+\", text.lower())]]"),
            (2, "Einfach und schnell – schneidet Satzzeichen ab, hat aber bewusste Grenzfälle (siehe Tabelle rechts)."),
        ],
        l1_size=16.5, l2_size=14.5,
    )
    add_styled_table(
        s, 522.0, 108.0,
        [145.0, 240.0],
        [30.0, 44.0, 44.0, 44.0, 44.0, 44.0, 44.0],
        [
            ["Eingabetext", "tokenize(text)  (Tag 7)"],
            ["\"The rocket lifts off.\"", "['the', 'rocket', 'lifts', 'off']"],
            ["\"don't\"", "['don', 't']  (Apostroph trennt)"],
            ["\"U.S.A.\"", "['u', 's', 'a']  (Punkte trennen)"],
            ["\"3.5\"", "[]  (Ziffern ignoriert)"],
            ["\"e-mail\"", "['e', 'mail']  (Bindestrich trennt)"],
            ["\"3D\"", "['d']  (3 entfernt, D → 'd')"],
        ],
        col_aligns=["l", "l"],
        font_size_pt=12.0,
        monospace_cols={0, 1},
        highlight_cells={(4, 1): ("FDF4ED", RED, True)},
    )
    add_card(
        s, 522.0, 418.0, 385.0, 74.0,
        "Didaktischer Merksatz (Tag 7 Meilenstein 1)",
        ["Jeder Tokenizer trifft Designentscheidungen – Vorverarbeitung prägt, was das Netz überhaupt sehen kann."],
        fill_hex=LIGHT_BG, border_hex=LIGHT_BORDER, title_color=NAVY, title_size=13.5, body_size=12.8,
    )
    add_footer(s, pno, "Quelle: SLP3, Kap. 2.4.4, 2.6, 2.8 · Praxis: Tag 7 Notebook (Meilenstein 1)")

    # =========================================================================
    # S13: Übersicht (Sektion 3)
    # =========================================================================
    pno += 1
    add_agenda_slide(prs, pno, 2, items=AGENDA_ITEMS, footer_text=FOOTER_TAG)

    # =========================================================================
    # S14: Vom Token zum Vektor: Vokabular & One-Hot-Kodierung
    # =========================================================================
    pno += 1
    s = new_slide(prs)
    add_title(s, "Vom Token zum Vektor: Vokabular & One-Hot-Kodierung")
    add_bullets(
        s, 53.2, 96.0, 855.0, 265.0,
        [
            (1, "[[B:Vokabular V]]: sortierte Liste aller bekannten Tokens aus den Trainingsdaten, mit festem [[B:Index]] ([[C:INDEX['car']=663]], [[C:INDEX['god']=1978]], [[C:INDEX['rocket']=4054]])."),
            (2, "Tag 7 (20 Newsgroups): 148 556 Tokens → 14 755 Unique Types → mit [[C:MIN_HAEUFIGKEIT = 3]] auf [[R:|V| = 5 342]] gefiltert (Tippfehler raus!)."),
            (1, "[[R:One-Hot-Vektor]] [[VEC:e]][[SUB:i]] ∈ {0, 1}[[SUP:|V|]]: eine 1 an Position des Wort-Index, sonst überall 0."),
            (1, "[[R:Zwei fundamentale Schwächen]] von One-Hot-Vektoren:"),
            (2, "[[B:Extrem sparse (dünn besetzt)]]: Mini-Korpus 29/30 Nullen (96,7 %), Tag 7: 5 341/5 342 Nullen (99,98 %)."),
            (2, "[[B:Orthogonalität (keine Ähnlichkeit)]]: [[VEC:e]][[SUB:rocket]] · [[VEC:e]][[SUB:space]] = 0 genau wie [[VEC:e]][[SUB:rocket]] · [[VEC:e]][[SUB:cheese]] = 0!"),
        ],
        l1_size=17.5, l2_size=15.5,
    )
    add_card(
        s, 53.2, 378.0, 855.0, 114.0,
        "Illustration im Tag-7-Mini-Korpus (6 Sätze, |V| = 30 Tokens)",
        [
            "• [[C:rocket]] (Index 23) → [0, 0, …, [[R:1]], …, 0] ∈ ℝ[[SUP:30]]   |   [[C:car]] (Index 4) → [0, 0, 0, 0, [[R:1]], 0, …, 0] ∈ ℝ[[SUP:30]]",
            "• Geometrisch stehen alle Wortvektoren senkrecht aufeinander – Ähnlichkeit lässt sich daraus allein nicht ableiten.",
        ],
        fill_hex=LIGHT_BG, border_hex=DARK_BLUE, title_color=NAVY, title_size=14.5, body_size=14.0,
    )
    add_footer(s, pno, "Quelle: SLP3, Kap. 4.7 & 6.5 (Abb. 6.11) · Praxis: Tag 7 Notebook (Meilenstein 2)")

    # =========================================================================
    # S15: Bag-of-Words & Term-Dokument-Matrix
    # =========================================================================
    pno += 1
    s = new_slide(prs)
    add_title(s, "Bag-of-Words & Term-Dokument-Matrix")
    add_bullets(
        s, 53.2, 94.0, 455.0, 195.0,
        [
            (1, "[[R:Bag-of-Words (BoW)]]: Summe der One-Hot-Vektoren aller Tokens eines Dokuments."),
            (2, "Wortstellung geht verloren ([[I:„car needs“]] = [[I:„needs car“]]), Häufigkeiten bleiben erhalten."),
            (1, "[[B:Term-Dokument-Matrix]]: Spalten/Zeilen sind Dokumente, andere Achse das Vokabular |V|."),
            (2, "Tag 7: [[C:MINI_X]] (6 × 30, 80 % Nullen), [[C:X_train]] (800 × 5 342, [[R:98,5 % Nullen]])."),
        ],
        l1_size=16.5, l2_size=14.5,
    )
    add_styled_table(
        s, 53.2, 304.0,
        [105.0, 90.0, 90.0, 90.0, 78.0],
        [27.0, 26.0, 26.0, 26.0, 26.0],
        [
            ["Wort \\ Stück", "As You Like It", "Twelfth Night", "Julius Caesar", "Henry V"],
            ["battle", "1", "0", "7", "13"],
            ["good", "114", "80", "62", "89"],
            ["fool", "36", "58", "1", "4"],
            ["wit", "20", "15", "2", "3"],
        ],
        col_aligns=["l", "ctr", "ctr", "ctr", "ctr"],
        font_size_pt=12.0,
        highlight_cells={
            (1, 3): ("FDF4ED", RED, True),
            (1, 4): ("FDF4ED", RED, True),
            (3, 1): ("EEF4FB", NAVY, True),
            (3, 2): ("EEF4FB", NAVY, True),
        },
    )
    add_card(
        s, 53.2, 444.0, 453.0, 52.0,
        "SLP3 Abb. 11.3–11.5: Dokumentvektoren als Spalten",
        ["Komödien (viel [[I:fool, wit]]) gruppieren sich getrennt von Historien/Tragödien (viel [[I:battle]])."],
        fill_hex=LIGHT_BG, border_hex=LIGHT_BORDER, title_color=NAVY, title_size=12.5, body_size=12.0,
    )
    add_picture(s, ASSETS / "fig_shakespeare_2d.png", 520.0, 108.0, 392.0)
    add_footer(s, pno, "Quelle: SLP3, Kap. 11.1.1, Abb. 11.2–11.5 · Praxis: Tag 7 Notebook (Meilenstein 3)")

    # =========================================================================
    # S16: Wort für Wort: Die Ko-Okkurrenz-Matrix (SLP3 5.3)
    # =========================================================================
    pno += 1
    s = new_slide(prs)
    add_title(s, "Wort für Wort: Die Ko-Okkurrenz-Matrix")
    add_bullets(
        s, 53.2, 94.0, 855.0, 155.0,
        [
            (1, "[[R:Distributionshypothese]] (Firth 1957 / SLP3 Kap. 5.1): Wörter mit ähnlichen Nachbarwörtern haben ähnliche Bedeutungen (z. B. unbekanntes [[I:ongchoi]] neben [[I:garlic, sautéed, spinach]])."),
            (1, "[[B:Wort-Kontext-Matrix]] (|V| × |V|): zähle pro Zielwort [[I:w]], wie oft Kontextwort [[I:c]] im Fenster ±4 erscheint."),
        ],
        l1_size=17.0,
    )
    add_card(
        s, 53.2, 240.0, 412.0, 44.0,
        "Mini-Beispiel: ±4-Fenster (SLP3 Abb. 5.2 / Tag 7)",
        ["4 Zeilen (Zielwörter) × 3 Spalten (Kontextwörter)"],
        fill_hex=LIGHT_BG, border_hex=LIGHT_BORDER, title_color=NAVY, title_size=13.5, body_size=12.0,
    )
    add_styled_table(
        s, 53.2, 290.0,
        [132.0, 85.0, 105.0, 90.0],
        [28.0, 30.0, 30.0, 30.0, 30.0],
        [
            ["Ziel \\ Kontext", "a", "computer", "pie"],
            ["cherry", "1", "0", "1"],
            ["strawberry", "0", "0", "2"],
            ["digital", "0", "1", "0"],
            ["information", "1", "1", "0"],
        ],
        col_aligns=["l", "ctr", "ctr", "ctr"],
        font_size_pt=12.5,
        highlight_cells={
            (1, 3): ("FDF4ED", RED, True),
            (2, 3): ("FDF4ED", RED, True),
            (3, 2): ("EEF4FB", NAVY, True),
            (4, 2): ("EEF4FB", NAVY, True),
        },
    )
    add_card(
        s, 495.0, 240.0, 412.0, 44.0,
        "Echte Zählungen: Wikipedia-Korpus (SLP3 Abb. 5.3)",
        ["Jede Zeile ist ein Vektor im ℝ[[SUP:|V|]] (hier 3 von |V| ≈ 50k Dimensionen)"],
        fill_hex=WARM_BG, border_hex=ORANGE, title_color="A64D12", title_size=13.5, body_size=12.0,
    )
    add_styled_table(
        s, 495.0, 290.0,
        [132.0, 85.0, 95.0, 100.0],
        [28.0, 36.0, 36.0, 36.0],
        [
            ["Ziel \\ Kontext", "pie", "data", "computer"],
            ["cherry", "442", "8", "2"],
            ["digital", "5", "1 683", "1 670"],
            ["information", "5", "3 982", "3 325"],
        ],
        col_aligns=["l", "ctr", "ctr", "ctr"],
        font_size_pt=12.5,
        highlight_cells={
            (1, 1): ("FDF4ED", RED, True),
            (2, 2): ("EEF4FB", NAVY, True),
            (2, 3): ("EEF4FB", NAVY, True),
            (3, 2): ("EEF4FB", NAVY, True),
            (3, 3): ("EEF4FB", NAVY, True),
        },
    )
    add_bullets(
        s, 53.2, 452.0, 855.0, 48.0,
        [(1, "In der Praxis meist |V| ≈ 10 000–50 000 Wörter – extrem dünn besetzt (sparse), da fast alle Zellen 0 sind.")],
        l1_size=15.5,
    )
    add_footer(s, pno, "Quelle: SLP3, Kap. 5.1 & 5.3, Abb. 5.2–5.3 · Praxis: Tag 7 Notebook (Meilenstein 3)")

    # =========================================================================
    # S17: Kosinus-Ähnlichkeit statt rohem Skalarprodukt (SLP3 5.4)
    # =========================================================================
    pno += 1
    s = new_slide(prs)
    add_title(s, "Kosinus-Ähnlichkeit statt rohem Skalarprodukt")
    add_bullets(
        s, 53.2, 94.0, 455.0, 228.0,
        [
            (1, "[[R:Problem des Skalarprodukts]] [[VEC:v]] · [[VEC:w]]: bevorzugt [[R:lange Vektoren]] – häufige Wörter und lange Dokumente gewinnen fälschlich."),
            (1, "[[B:Lösung]]: Teile durch beide Vektorlängen |[[VEC:v]]| · |[[VEC:w]]| → misst nur den [[B:Winkel θ]], nicht die Länge!"),
            (1, "[[B:Wertebereich]]: −1 bis +1; bei Zählvektoren (≥ 0) immer [[B:0 bis 1]]."),
            (2, "Für [[B:Einheitsvektoren]] ([[VEC:v]] / |[[VEC:v]]|) gilt direkt [[VEC:v̂]] · [[VEC:ŵ]] = cos θ."),
        ],
        l1_size=16.5, l2_size=14.5,
    )
    cos_omml = (
        m_txt("cos(") + m_vec(m_r("v")) + m_txt(", ") + m_vec(m_r("w")) + m_txt(") = ")
        + m_frac(
            m_vec(m_r("v")) + m_txt(" · ") + m_vec(m_r("w")),
            m_delim(m_vec(m_r("v")), beg="|", end="|") + m_delim(m_vec(m_r("w")), beg="|", end="|"),
        )
        + m_txt(" = ")
        + m_frac(
            m_nary("∑", m_r("i") + m_txt("=1"), m_r("N"), m_sub(m_r("v"), m_r("i")) + m_sub(m_r("w"), m_r("i"))),
            m_sqrt(m_nary("∑", m_r("i") + m_txt("=1"), m_r("N"), m_sub_sup(m_r("v"), m_r("i"), m_txt("2"))))
            + m_sqrt(m_nary("∑", m_r("i") + m_txt("=1"), m_r("N"), m_sub_sup(m_r("w"), m_r("i"), m_txt("2")))),
        )
    )
    add_formula_box(s, 53.2, 336.0, 455.0, 102.0, cos_omml, font_size_pt=16.5)
    add_card(
        s, 53.2, 448.0, 455.0, 46.0,
        "Ergebnis mit Wikipedia-Zahlen (SLP3 Kap. 5.4)",
        ["cos(cherry, information) = [[R:0,018]]   ≪   cos(digital, information) = [[B:0,996]]"],
        fill_hex=LIGHT_BG, border_hex=LIGHT_BORDER, title_color=NAVY, title_size=12.5, body_size=13.0, center=True,
    )
    add_picture(s, ASSETS / "fig_cosine_slp3.png", 522.0, 106.0, 392.0)
    add_footer(s, pno, "Quelle: SLP3, Kap. 5.4, Gl. 5.7–5.10 & Abb. 5.5 · Praxis: Tag 7 Notebook (Aufgabe 4.1)")

    # =========================================================================
    # S18: Stoppwort-Falle beim Textvergleich (Tag 7 Praxis)
    # =========================================================================
    pno += 1
    s = new_slide(prs)
    add_title(s, "Die Stoppwort-Falle beim Textvergleich (Tag 7)")
    add_bullets(
        s, 53.2, 96.0, 450.0, 290.0,
        [
            (1, "[[R:Überraschung im Tag-7-Mini-Korpus]]:"),
            (2, "Satz 1 ([[C:sci.space]]): [[I:„The rocket lifts off in the morning.“]]"),
            (2, "Satz 5 ([[C:comp.graphics]]): [[I:„The graphics card renders the scene.“]]"),
            (2, "Kosinus(Satz 1, Satz 5) = [[R:0,47]] – höher als Satz 1 vs. Satz 2 ([[B:0,14]], beide [[C:sci.space]])!"),
            (2, "Grund: Beide enthalten zweimal das Stoppwort [[C:„the“]] (2 · 2 = 4 im Zähler!)."),
            (1, "[[B:Dasselbe in 20 Newsgroups (Aufgabe 4.2)]]:"),
            (2, "Beitrag 80 ([[C:rec.autos]], Aerodynamik) hat zu Beitrag 0 ([[C:comp.graphics]]) cos = [[R:0,41]] – ähnlicher als andere Grafik-Beiträge (0,40 und 0,31)!"),
        ],
        l1_size=16.5, l2_size=14.5,
    )
    add_card(
        s, 53.2, 404.0, 450.0, 88.0,
        "Lehre für den Vergleich roher Zählvektoren",
        ["Allerweltswörter ([[C:the, a, of, to]]) erzeugen eine Grundähnlichkeit zwischen allen Texten – wir brauchen eine [[R:Gewichtung statt roher Zählung]]."],
        fill_hex=WARM_BG, border_hex=ORANGE, title_color="A64D12", title_size=13.5, body_size=13.0,
    )
    add_picture(s, ASSETS / "fig_mini_cosine_heatmap.png", 516.0, 102.0, 398.0)
    add_footer(s, pno, "Praxis: Tag 7 Tutorial (Meilenstein 4) & Lösungen Aufgabe 4.2")

    # =========================================================================
    # S19: Abhilfe beim Gewichten: TF-IDF & BM25 (SLP3 Kap. 11.1)
    # =========================================================================
    pno += 1
    s = new_slide(prs)
    add_title(s, "Gewichtung statt roher Zählung: TF-IDF & BM25")
    add_bullets(
        s, 53.2, 92.0, 475.0, 165.0,
        [
            (1, "[[B:Warum keine bloße Stoppliste?]] Sie löscht Phrasen wie [[I:„to be or not to be“]] → besser [[R:kontinuierlich abwerten]] per IDF!"),
            (1, "[[B:1. TF (Term Frequency)]]: log-Dämpfung (100× Wort ≠ 100× wichtiger)"),
            (1, "[[B:2. IDF (Inverse Document Frequency)]]: seltene Wörter im Korpus wiegen schwerer ([[I:N]] = Dokumentanzahl, df[[SUB:t]] = Dokumente mit [[I:t]])."),
        ],
        l1_size=16.0,
    )
    tf_omml = (
        m_sub(m_r("tf"), m_r("t,d")) + m_txt(" = 1 + ")
        + m_sub(m_txt("log"), m_txt("10")) + m_r(" count") + m_delim(m_r("t,d"))
        + m_txt("   (0 falls 0)")
    )
    idf_omml = (
        m_sub(m_r("idf"), m_r("t")) + m_txt(" = ")
        + m_sub(m_txt("log"), m_txt("10"))
        + m_frac(m_r("N"), m_sub(m_r("df"), m_r("t")))
        + m_txt(" ,   tf-idf(") + m_r("t,d") + m_txt(") = ")
        + m_sub(m_r("tf"), m_r("t,d")) + m_txt(" · ") + m_sub(m_r("idf"), m_r("t"))
    )
    add_formula_box(s, 53.2, 266.0, 475.0, 56.0, tf_omml, font_size_pt=15.0)
    add_formula_box(s, 53.2, 330.0, 475.0, 68.0, idf_omml, font_size_pt=15.0)
    add_card(
        s, 53.2, 408.0, 475.0, 88.0,
        "BM25 (Standard im Information Retrieval, SLP3 Gl. 11.12)",
        [
            "• Erweitert TF-IDF um Sättigung [[I:k]] ∈ [1,2; 2] und Dokumentlängen-Normierung [[I:b]] ≈ 0,75 relativ zur Durchschnittslänge |[[I:d]][[SUB:avg]]|.",
            "• Dokument-Scoring: score([[VEC:q]], [[VEC:d]]) = cos([[VEC:q]], [[VEC:d]]) über TF-IDF-Vektoren.",
        ],
        fill_hex=WARM_BG, border_hex=ORANGE, title_color="A64D12", title_size=13.0, body_size=12.0,
    )
    add_card(
        s, 544.0, 96.0, 364.0, 44.0,
        "Shakespeare-IDF (N = 37 Stücke, SLP3 11.1.2)",
        ["Je seltener über die Stücke, desto höher das Gewicht:"],
        fill_hex=LIGHT_BG, border_hex=LIGHT_BORDER, title_color=NAVY, title_size=13.0, body_size=12.0,
    )
    add_styled_table(
        s, 544.0, 146.0,
        [134.0, 105.0, 125.0],
        [27.0, 27.0, 27.0, 27.0, 27.0, 27.0],
        [
            ["Wort", "df_t (von 37)", "idf_t"],
            ["Romeo", "1", "1,57"],
            ["Falstaff", "4", "0,967"],
            ["battle", "21", "0,246"],
            ["fool", "36", "0,012"],
            ["good / sweet", "37", "0,000"],
        ],
        col_aligns=["l", "ctr", "ctr"],
        font_size_pt=12.0,
        highlight_cells={(1, 2): ("EEF4FB", NAVY, True), (5, 2): ("FDF4ED", RED, True)},
    )
    add_card(
        s, 544.0, 326.0, 364.0, 170.0,
        "Beispiel-Ranking (SLP3 Abb. 11.6)",
        [
            "• Anfrage: [[C:„sweet love“]]",
            "• Doc 1 ([[I:„Sweet sweet nurse! Love?“]]): Kosinus = [[B:0,747]]",
            "• Doc 2 ([[I:„Sweet sorrow“]]): Kosinus = [[R:0,0779]]",
            "• Effiziente Suche über [[B:Inverted Index]] (Wörterbuch + Postings-Listen).",
        ],
        fill_hex=LIGHT_BG, border_hex=DARK_BLUE, title_color=NAVY, title_size=13.5, body_size=12.5,
    )
    add_footer(s, pno, "Quelle: Jurafsky & Martin (SLP3), Kap. 11.1.2–11.1.5, Gl. 11.4–11.12 & Abb. 11.6")

    # =========================================================================
    # S20: Übersicht (Sektion 4)
    # =========================================================================
    pno += 1
    add_agenda_slide(prs, pno, 3, items=AGENDA_ITEMS, footer_text=FOOTER_TAG)

    # =========================================================================
    # S21: Sparse vs. Dense Vectors: Warum dichte Embeddings?
    # =========================================================================
    pno += 1
    s = new_slide(prs)
    add_title(s, "Sparse vs. Dense Vectors: Warum dichte Embeddings?")
    add_card(
        s, 53.2, 98.0, 416.0, 186.0,
        "Sparse Count- / TF-IDF-Vektoren",
        [
            "• [[B:Sehr lang]]: Dimension = |[[I:V]]| ≈ 10 000–50 000+",
            "• [[B:Meist Nullen]]: >98 % leere Einträge",
            "• Jede Achse = genau ein Wort → Synonyme wie [[I:car]] und [[I:automobile]] bleiben [[R:orthogonal]]!",
        ],
        fill_hex=WARM_BG, border_hex=ORANGE, title_color="A64D12", title_size=16.5, body_size=15.0,
    )
    add_card(
        s, 491.0, 98.0, 416.0, 186.0,
        "Dense Word Embeddings (z. B. Word2Vec, GloVe)",
        [
            "• [[B:Kurz]]: typisch [[I:d]] = 50–1 000 (z. B. 300)",
            "• [[B:Dicht besetzt]]: fast alle Werte ≠ 0 (reellwertig)",
            "• Gelernte Bedeutungskoordinaten → Synonyme zeigen in [[B:ähnliche Richtungen]]!",
        ],
        fill_hex=LIGHT_BG, border_hex=DARK_BLUE, title_color=NAVY, title_size=16.5, body_size=15.0,
    )
    add_bullets(
        s, 53.2, 304.0, 855.0, 190.0,
        [
            (1, "[[R:Drei entscheidende Vorteile dichter Embeddings]] (SLP3 Kap. 5.5):"),
            (2, "[[B:Weniger Gewichte]]: 300 statt 50 000 Eingangsgewichte pro Neuron im Klassifikator."),
            (2, "[[B:Bessere Generalisierung]]: kleinerer Parameterraum reduziert Overfitting (vgl. Tag 7 mit 342k Parametern!)."),
            (2, "[[B:Synonymie & Paraphrasen]]: Modell erkennt Nähe zwischen [[I:car]] und [[I:automobile]], auch wenn nur eines im Training war."),
        ],
        l1_size=17.5, l2_size=15.5,
    )
    add_footer(s, pno, "Quelle: Jurafsky & Martin (SLP3), Kap. 5.5 & Folien vector25aug")

    # =========================================================================
    # S22: Word2Vec: Skip-Gram mit Negative Sampling (SGNS)
    # =========================================================================
    pno += 1
    s = new_slide(prs)
    add_title(s, "Word2Vec: Skip-Gram mit Negative Sampling (SGNS)")
    add_bullets(
        s, 53.2, 92.0, 470.0, 210.0,
        [
            (1, "[[R:Idee (Self-Supervision)]]: Keine manuellen Labels nötig – laufender Text liefert Positivpaare!"),
            (1, "Binäre Hilfsaufgabe: [[I:„Kommt Wort c nahe Zielwort w vor?“]]"),
            (2, "Nach Training mit logistischer Regression werden die [[B:gelernten Gewichte]] als Embeddings genutzt."),
            (1, "Zwei Matrizen [[I:W, C]] ∈ ℝ[[SUP:|V|×d]] (Ziel- & Kontextvektoren)."),
        ],
        l1_size=16.5, l2_size=14.5,
    )
    sgns_omml = (
        m_r("P") + m_delim(m_txt("+ | ") + m_r("w, c")) + m_txt(" = ")
        + m_r("σ") + m_delim(m_vec(m_r("c")) + m_txt(" · ") + m_vec(m_r("w")))
        + m_txt(" = ")
        + m_frac(m_txt("1"), m_txt("1 + exp(−") + m_vec(m_r("c")) + m_txt(" · ") + m_vec(m_r("w")) + m_txt(")"))
    )
    add_formula_box(s, 53.2, 312.0, 470.0, 74.0, sgns_omml, font_size_pt=16.0)
    noise_omml = (
        m_sub(m_r("P"), m_r("α")) + m_delim(m_r("w")) + m_txt(" = ")
        + m_frac(
            m_sup(m_txt("count(") + m_r("w") + m_txt(")"), m_r("α")),
            m_nary("∑", m_r("w'"), "", m_sup(m_txt("count(") + m_r("w'") + m_txt(")"), m_r("α"))),
        )
        + m_txt("   (") + m_r("α") + m_txt(" = 0,75)")
    )
    add_formula_box(
        s, 53.2, 396.0, 470.0, 80.0, noise_omml, font_size_pt=15.0,
        card_fill=WARM_BG, card_border=WARM_BORDER,
    )
    add_card(
        s, 540.0, 96.0, 368.0, 78.0,
        "Trainingsbeispiel (SLP3 Kap. 5.5.1, Fenster ±2)",
        [
            "[[C:… lemon, a [tablespoon of apricot jam, a] pinch …]]",
            "Zielwort [[R:w = apricot]], Kontext [[B:c₁..c₄]]",
        ],
        fill_hex=LIGHT_BG, border_hex=DARK_BLUE, title_color=NAVY, title_size=13.5, body_size=12.5,
    )
    add_styled_table(
        s, 540.0, 184.0,
        [184.0, 184.0],
        [28.0, 29.0, 29.0, 29.0, 29.0],
        [
            ["Positiv (+) aus Kontext", "Negativ (−) Rauschwörter (k=2)"],
            ["(apricot, tablespoon)", "(apricot, aardvark), (…, seven)"],
            ["(apricot, of)", "(apricot, my), (…, forever)"],
            ["(apricot, jam)", "(apricot, where), (…, dear)"],
            ["(apricot, a)", "(apricot, coaxial), (…, if)"],
        ],
        col_aligns=["l", "l"],
        font_size_pt=11.5,
        highlight_cells={(0, 0): ("548235", "FFFFFF", True), (0, 1): ("C00000", "FFFFFF", True)},
    )
    add_card(
        s, 540.0, 348.0, 368.0, 128.0,
        "Warum P_α(w) mit α = 0,75?",
        [
            "• Ungewichtetes Sampling wählt fast nur Stoppwörter ([[I:the]]) als Rauschen.",
            "• α = 0,75 hebt seltene Wörter an: P(b)=0,01 steigt auf [[B:0,03]] (Gl. 5.20).",
            "• Gradientenabstieg zieht Zielwort [[I:w]] näher an echte Kontexte und weg von Rauschwörtern.",
        ],
        fill_hex=LIGHT_BG, border_hex=LIGHT_BORDER, title_color=NAVY, title_size=13.0, body_size=12.0,
    )
    add_footer(s, pno, "Quelle: Jurafsky & Martin (SLP3), Kap. 5.5.1–5.5.2, Gl. 5.14–5.21 & Abb. 5.6")

    # =========================================================================
    # S23: Statische Embeddings im Vergleich: Word2Vec, GloVe & fastText
    # =========================================================================
    pno += 1
    s = new_slide(prs)
    add_title(s, "Word2Vec, GloVe, fastText & Grenze statischer Embeddings")
    add_styled_table(
        s, 53.2, 100.0,
        [145.0, 260.0, 240.0, 210.0],
        [30.0, 62.0, 62.0, 68.0],
        [
            ["Verfahren", "Kernprinzip", "Stärke", "Umgang mit OOV"],
            ["Word2Vec\n(Mikolov et al. 2013)", "Skip-Gram / CBOW: binäre Kontextvorhersage im ±L-Fenster", "Schnell, einfach, starkes Signal für lokale Nachbarn", "Kein Embedding für unbekannte Wörter"],
            ["GloVe\n(Pennington et al. 2014)", "Faktorisierung der globalen Log-Ko-Okkurrenz-Matrix X_ij", "Verbindet globale Statistik & lokale Fenster", "Kein Embedding für unbekannte Wörter"],
            ["fastText\n(Bojanowski et al. 2017)", "Wort = Summe von Zeichen-n-Grammen (<wh, whe, her, ere, re>)", "Ideal für morphologisch reiche Sprachen (157 Sprachen)", "Löst OOV via Subword-n-Gramme!"],
        ],
        col_aligns=["l", "l", "l", "l"],
        font_size_pt=12.5,
        highlight_cells={(3, 3): ("EEF4FB", NAVY, True)},
    )
    add_card(
        s, 53.2, 342.0, 855.0, 150.0,
        "Wichtige Grenze: Statische vs. Kontextuelle Embeddings (SLP3 Kap. 5.5 & 6.5)",
        [
            "• Word2Vec, GloVe und fastText lernen [[R:genau einen festen Vektor pro Worttyp]] ([[B:statische Embeddings]]).",
            "• Polysemie bleibt ungelöst: [[I:„Bank“]] (Sitzgelegenheit vs. Geldinstitut) oder [[I:„mouse“]] (Tier vs. Hardware) teilen denselben Vektor.",
            "• [[B:Ausblick]]: Moderne Transformer (BERT, GPT – SLP3 Kap. 9) berechnen [[B:kontextuelle Embeddings]], die je nach Satzkontext variieren.",
        ],
        fill_hex=WARM_BG, border_hex=ORANGE, title_color="A64D12", title_size=15.0, body_size=14.0,
    )
    add_footer(s, pno, "Quelle: Jurafsky & Martin (SLP3), Kap. 5.5.3 & 6.5")

    # =========================================================================
    # S24: Semantische Eigenschaften: Kontextfenster & Analogien
    # =========================================================================
    pno += 1
    s = new_slide(prs)
    add_title(s, "Semantische Eigenschaften: Fenstergröße & Analogien")
    add_bullets(
        s, 53.2, 94.0, 455.0, 285.0,
        [
            (1, "[[B:Einfluss der Fenstergröße]] (Levy & Goldberg 2014):"),
            (2, "Kleines Fenster (±2): syntaktisch & taxonomisch ähnliche Wörter ([[I:Hogwarts]] → andere Zauberschulen)."),
            (2, "Großes Fenster (±5): thematische Nachbarn ([[I:Dumbledore, Malfoy]])."),
            (1, "[[B:1. vs. 2. Ordnung]]: syntagmatisch ([[I:wrote]] neben [[I:book]]) vs. paradigmatisch ([[I:wrote]] ≈ [[I:said]])."),
            (1, "[[R:Parallelogramm-Modell für Analogien]] (a : b :: a* : ?):"),
            (2, "[[I:king − man + woman ≈ queen]], [[I:Paris − France + Italy ≈ Rome]]"),
            (2, "[[R:Grenzen]]: funktioniert gut für häufige Wörter/Hauptstädte, versagt oft bei komplexen Relationen (Inputwörter ausschließen!)."),
        ],
        l1_size=16.0, l2_size=14.0,
    )
    analogy_omml = (
        m_sup(m_hat(m_r("b")), m_txt("*")) + m_txt(" = ")
        + m_txt("argmin")
        + m_txt(" dist(") + m_r("x") + m_txt(", ")
        + m_r("b") + m_txt(" − ") + m_r("a") + m_txt(" + ") + m_sup(m_r("a"), m_txt("*")) + m_txt(")")
    )
    add_formula_box(s, 53.2, 412.0, 455.0, 70.0, analogy_omml, font_size_pt=16.0)
    add_picture(s, ASSETS / "fig_analogy_parallelogram.png", 522.0, 108.0, 390.0)
    add_footer(s, pno, "Quelle: SLP3, Kap. 5.7, Gl. 5.28 & Abb. 5.8–5.9 (Rumelhart & Abrahamson 1973; Mikolov 2013)")

    # =========================================================================
    # S25: Gesellschaftlicher Bias, Schäden & Evaluation
    # =========================================================================
    pno += 1
    s = new_slide(prs)
    add_title(s, "Bias in Embeddings, gesellschaftliche Schäden & Evaluation")
    add_card(
        s, 53.2, 96.0, 418.0, 250.0,
        "Embeddings reproduzieren & verstärken Bias (SLP3 5.8)",
        [
            "• Stereotype Analogien (Bolukbasi et al. 2016): [[I:programmer − man + woman → homemaker]]; [[I:father:doctor :: mother:nurse]].",
            "• Implizite Assoziationen per Kosinus repliziert (Caliskan et al. 2017, IAT); historische Berufskorrelation (Garg et al. 2018).",
            "• [[R:Bias Amplification]]: Modelle verstärken Verzerrungen stärker als die Trainingsstatistik selbst!",
            "• Debiasing reduziert messbaren Bias, beseitigt ihn aber nicht vollständig (Gonen & Goldberg 2019).",
        ],
        fill_hex=WARM_BG, border_hex=RED, title_color=RED, title_size=15.0, body_size=13.5,
    )
    add_card(
        s, 489.0, 96.0, 418.0, 250.0,
        "Evaluation von Vektormodellen (SLP3 5.9)",
        [
            "• [[B:Extrinsische Evaluation]] (wichtigste!): Verbessern die Vektoren die eigentliche Endaufgabe (z. B. Textklassifikation)?",
            "• [[B:Intrinsische Evaluation (ohne Kontext)]]: Korrelation mit Menschen – [[C:WordSim-353]], [[C:SimLex-999]] (unterscheidet [[I:cup/mug]] vs. [[I:cup/coffee]]), [[C:TOEFL]]-Synonyme.",
            "• [[B:Mit Kontext]]: [[C:SCWS]] & [[C:WiC]] (Word-in-Context).",
        ],
        fill_hex=LIGHT_BG, border_hex=DARK_BLUE, title_color=NAVY, title_size=15.0, body_size=13.5,
    )
    add_bullets(
        s, 53.2, 362.0, 855.0, 130.0,
        [
            (1, "[[R:Zwei Schadenstypen]] (Crawford 2017; Blodgett et al. 2020) – auch bei Textklassifikatoren (SLP3 4.12):"),
            (2, "[[B:Allokationsschaden]]: unfaire Vergabe von Ressourcen (z. B. Bewerber-Ranking benachteiligt Namen)."),
            (2, "[[B:Repräsentationsschaden]]: Abwertung oder schlechtere Leistung für Minderheiten, Dialekte & ressourcenarme Sprachen."),
        ],
        l1_size=16.5, l2_size=14.8,
    )
    add_footer(s, pno, "Quelle: Jurafsky & Martin (SLP3), Kap. 4.12 & 5.8–5.9")

    # =========================================================================
    # S26: Übersicht (Sektion 5)
    # =========================================================================
    pno += 1
    add_agenda_slide(prs, pno, 4, items=AGENDA_ITEMS, footer_text=FOOTER_TAG)

    # =========================================================================
    # S27: Multinomiale Logistische Regression & Softmax (SLP3 4.7)
    # =========================================================================
    pno += 1
    s = new_slide(prs)
    add_title(s, "Multinomiale Logistische Regression & Softmax")
    add_bullets(
        s, 53.2, 94.0, 855.0, 198.0,
        [
            (1, "Bei [[I:K]] > 2 Klassen (z. B. 4 Newsgroups): Jede Klasse [[I:k]] besitzt einen eigenen Gewichtsvektor [[VEC:w]][[SUB:k]] (Zeile in [[I:W]] ∈ ℝ[[SUP:K×d]]) und Bias [[I:b]][[SUB:k]] – interpretierbar als [[B:Klassen-Prototyp]]!"),
            (1, "Das lineare Scoring liefert [[R:Logits]] [[VEC:z]] = [[I:W]][[VEC:x]] + [[VEC:b]] ∈ ℝ[[SUP:K]] (reelle Rohwerte)."),
            (1, "[[R:Softmax]] normiert beliebige Logits auf Wahrscheinlichkeiten in [0, 1] mit Summe 1:"),
        ],
        l1_size=17.0,
    )
    softmax_omml = (
        m_txt("softmax(") + m_sub(m_r("z"), m_r("i")) + m_txt(") = ")
        + m_frac(
            m_txt("exp(") + m_sub(m_r("z"), m_r("i")) + m_txt(")"),
            m_nary("∑", m_r("j") + m_txt("=1"), m_r("K"), m_txt("exp(") + m_sub(m_r("z"), m_r("j")) + m_txt(")")),
        )
        + m_txt(" ,     ")
        + m_hat(m_r("y")) + m_txt(" = softmax(") + m_r("W") + m_r("x") + m_txt(" + ") + m_r("b") + m_txt(")")
    )
    add_formula_box(s, 53.2, 294.0, 855.0, 84.0, softmax_omml, font_size_pt=17.5)
    add_card(
        s, 53.2, 392.0, 420.0, 102.0,
        "Rechenbeispiel aus SLP3 (Kap. 4.7.1)",
        [
            "• Logits [[C:z = [0,6; 1,1; -1,5; 1,2; 3,2; -1,1]]]",
            "• Softmax: [[B:[0,05; 0,09; 0,01; 0,10; 0,74; 0,01]]]",
            "• Größter Logit (3,2) dominiert durch exp(·) deutlich.",
        ],
        fill_hex=LIGHT_BG, border_hex=DARK_BLUE, title_color=NAVY, title_size=13.5, body_size=12.5,
    )
    add_card(
        s, 488.0, 392.0, 420.0, 102.0,
        "Bedingte Merkmalsgewichte (SLP3 Kap. 4.7.3)",
        [
            "• Ein Merkmal wirkt je nach Klasse unterschiedlich!",
            "• Beispiel Ausrufezeichen „!“ in 3-Klassen-Sentiment:",
            "  [[I:w]][[SUB:+]] = +3,5   |   [[I:w]][[SUB:−]] = +3,1   |   [[I:w]][[SUB:neutral]] = [[R:−5,3]]",
        ],
        fill_hex=WARM_BG, border_hex=ORANGE, title_color="A64D12", title_size=13.5, body_size=12.5,
    )
    add_footer(s, pno, "Quelle: Jurafsky & Martin (SLP3), Kap. 4.7.1–4.7.3, Gl. 4.33–4.36")

    # =========================================================================
    # S28: Vom linearen Modell zum 2-Schicht-MLP & Aktivierungen
    # =========================================================================
    pno += 1
    s = new_slide(prs)
    add_title(s, "Vom linearen Modell zum 2-Schicht-MLP & Aktivierungen")
    add_bullets(
        s, 53.2, 94.0, 440.0, 200.0,
        [
            (1, "[[R:Warum eine versteckte Schicht + Nichtlinearität?]]"),
            (2, "Ohne Nichtlinearität kollabieren beliebig viele Schichten zu einer einzigen linearen Schicht!"),
            (2, "Mit [[B:ReLU(z) = max(0, z)]] lernt das Hidden Layer nichtlineare [[B:Merkmalskombinationen]] (z. B. [[I:„not“]] + [[I:„good“]])."),
            (1, "[[B:Zählkonvention]]: Eingabeschicht zählt nicht mit → 2 Gewichtsmatrizen ([[I:W, U]]) = 2-Schicht-MLP."),
        ],
        l1_size=16.0, l2_size=14.2,
    )
    mlp_omml = (
        m_r("h") + m_txt(" = ReLU(") + m_r("W") + m_r("x") + m_txt(" + ") + m_r("b") + m_txt("),   ")
        + m_r("z") + m_txt(" = ") + m_r("U") + m_r("h") + m_txt(" + ") + m_sub(m_r("b"), m_txt("2"))
    )
    add_formula_box(s, 53.2, 306.0, 440.0, 56.0, mlp_omml, font_size_pt=15.5)
    collapse_omml = (
        m_sub(m_r("W"), m_txt("2")) + m_delim(m_sub(m_r("W"), m_txt("1")) + m_r("x"))
        + m_txt(" = ") + m_r("W'") + m_r("x")
        + m_txt("   (rein linear → Kollaps!)")
    )
    add_formula_box(
        s, 53.2, 372.0, 440.0, 52.0, collapse_omml, font_size_pt=14.5,
        card_fill=WARM_BG, card_border=WARM_BORDER,
    )
    add_card(
        s, 53.2, 434.0, 440.0, 56.0,
        "Vektorisierte Batch-Schreibweise (SLP3 Gl. 6.20 / PyTorch)",
        ["[[I:H]] = ReLU([[I:XW]][[SUP:T]] + [[I:b]]),   [[I:Z]] = [[I:HU]][[SUP:T]] + [[I:b]][[SUB:2]]   für [[I:m]] Beispiele parallel."],
        fill_hex=LIGHT_BG, border_hex=LIGHT_BORDER, title_color=NAVY, title_size=12.5, body_size=12.2,
    )
    add_picture(s, ASSETS / "fig_activations.png", 506.0, 128.0, 412.0)
    add_footer(s, pno, "Quelle: Jurafsky & Martin (SLP3), Kap. 6.3–6.4, Gl. 6.12–6.20 & Abb. 6.1–6.3")

    # =========================================================================
    # S29: Cross-Entropy-Loss & PyTorch vs. Keras (Tag 6 -> Tag 7)
    # =========================================================================
    pno += 1
    s = new_slide(prs)
    add_title(s, "Cross-Entropy-Loss & Brückenschlag Keras ↔ PyTorch")
    add_bullets(
        s, 53.2, 92.0, 855.0, 122.0,
        [
            (1, "Bei Hard-Klassifikation (genau eine wahre Klasse [[I:c]] mit [[I:y]][[SUB:c]] = 1, sonst 0) vereinfacht sich die Kreuzentropie zur [[R:Negative Log-Likelihood]]:"),
            (1, "Bei [[I:K]] = 4 gleichwahrscheinlichen Klassen liegt das [[B:Zufallsniveau]] bei −log(1/4) = ln 4 ≈ [[R:1,386]]."),
        ],
        l1_size=16.8,
    )
    ce_omml = (
        m_sub(m_r("L"), m_txt("CE")) + m_delim(m_hat(m_r("y")) + m_txt(", ") + m_r("y")) + m_txt(" = −")
        + m_nary("∑", m_r("k") + m_txt("=1"), m_r("K"), m_sub(m_r("y"), m_r("k")) + m_txt(" log ") + m_sub(m_hat(m_r("y")), m_r("k")))
        + m_txt(" = −log ") + m_sub(m_hat(m_r("y")), m_r("c"))
        + m_txt(" = −log ")
        + m_frac(
            m_txt("exp(") + m_sub(m_r("z"), m_r("c")) + m_txt(")"),
            m_nary("∑", m_r("j") + m_txt("=1"), m_r("K"), m_txt("exp(") + m_sub(m_r("z"), m_r("j")) + m_txt(")")),
        )
    )
    add_formula_box(s, 53.2, 208.0, 855.0, 80.0, ce_omml, font_size_pt=16.5)

    add_styled_table(
        s, 53.2, 302.0,
        [175.0, 325.0, 355.0],
        [29.0, 38.0, 38.0, 38.0, 38.0],
        [
            ["Schritt im Workflow", "Keras (Tag 6)", "PyTorch (Tag 7)"],
            ["Ausgabeschicht im Netz", "Dense(K, activation='softmax')", "nn.Linear(64, 4) → Logits (kein Softmax in forward!)"],
            ["Ziel-Labels y", "One-Hot-Vektor [0, 1, 0, 0]", "Klassen-Index 0, 1, 2, 3 (Ganzzahl)"],
            ["Verlustfunktion", "categorical_crossentropy", "nn.CrossEntropyLoss() (LogSoftmax + NLLLoss)"],
            ["Training / Inferenz", "model.fit(...)  /  model.predict(...)", "zero_grad → forward → loss → backward → step"],
        ],
        col_aligns=["l", "l", "l"],
        font_size_pt=12.0,
        highlight_cells={(1, 2): ("FDF4ED", RED, True), (2, 2): ("EEF4FB", NAVY, True)},
    )
    add_footer(s, pno, "Quelle: SLP3, Kap. 6.6.1, Gl. 6.26–6.28 · Praxis: Tag 7 Tutorial & Aufgaben (Meilenstein 5–6)")

    # =========================================================================
    # S30: Fallstudie Tag 7: TextMLP auf 20 Newsgroups
    # =========================================================================
    pno += 1
    s = new_slide(prs)
    add_title(s, "Fallstudie Tag 7: TextMLP auf 20 Newsgroups")
    add_bullets(
        s, 53.2, 94.0, 445.0, 265.0,
        [
            (1, "[[B:Datensatz]]: 4 Kategorien (800 Train / 320 Test, balanciert je 200 / 80), Metadaten entfernt."),
            (1, "[[B:Vorverarbeitung]]:"),
            (2, "148 556 Tokens → 14 755 Types → [[R:|V| = 5 342]] ([[C:min_freq=3]])."),
            (2, "BoW-Matrix [[C:X_train]]: (800 × 5 342), [[R:98,5 % Nullen]]."),
            (1, "[[B:PyTorch-Modell (TextMLP)]]:"),
            (2, "[[C:5 342 → 64 (ReLU) → 4 (Logits)]]"),
            (2, "[[R:342 212 Parameter]] (5 342·64 + 64 + 64·4 + 4)."),
            (2, "Optimizer [[C:Adam (lr=0.001)]], Batchgröße [[C:32]], Seed 42."),
        ],
        l1_size=16.0, l2_size=14.2,
    )
    add_card(
        s, 53.2, 378.0, 445.0, 114.0,
        "Unterschied zum Bild-MLP (MNIST)",
        [
            "• Ein BoW-Text ist [[B:bereits ein 1D-Vektor]] – kein [[C:Flatten]] nötig!",
            "• Fast die gesamte Parameterzahl (341 952 von 342 212) steckt in der ersten Schicht [[C:fc1]] – Gefahr von Overfitting bei nur 800 Trainingsbeiträgen.",
        ],
        fill_hex=LIGHT_BG, border_hex=DARK_BLUE, title_color=NAVY, title_size=13.5, body_size=12.5,
    )
    add_picture(s, ASSETS / "fig_token_hist.png", 512.0, 120.0, 400.0)
    add_footer(s, pno, "Praxis: Tag 7 Tutorial & Lösungen (Meilenstein 5–6)")

    # =========================================================================
    # S31: Trainingsverlauf, Overfitting & Lernkurven (Tag 7)
    # =========================================================================
    pno += 1
    s = new_slide(prs)
    add_title(s, "Trainingsverlauf, Overfitting & Lernkurven (Tag 7)")
    add_bullets(
        s, 53.2, 92.0, 855.0, 115.0,
        [
            (1, "Train-Loss sinkt in 5 Epochen von [[B:1,237 → 0,247]] (klar unter Zufallswert ln 4 ≈ 1,39); nach 10 Epochen 0,094."),
            (1, "[[R:Overfitting-Lücke sichtbar]]: Nach 10 Epochen Training [[B:97,8 %]] vs. Test [[R:83,1 %]] (Maximum 85,3 % in Epoche 3) – das Netz merkt sich seltene Einzelwörter aus dem Trainingsset."),
        ],
        l1_size=16.5,
    )
    add_picture(s, ASSETS / "fig_tag7_learning_curves.png", 112.0, 206.0, 736.0)
    add_footer(s, pno, "Praxis: Tag 7 Tutorial (Meilenstein 6–7, 10 Epochen, Seed 42)")

    # =========================================================================
    # S32: Evaluation über Accuracy hinaus: Confusion Matrix & F1
    # =========================================================================
    pno += 1
    s = new_slide(prs)
    add_title(s, "Evaluation: Confusion Matrix, Precision, Recall & F₁")
    add_bullets(
        s, 53.2, 90.0, 470.0, 185.0,
        [
            (1, "[[R:Warum Accuracy allein täuscht]]: Bei 99,99 % Negativen (SLP3 Pie-Beispiel) erreicht ein „Immer-Nein“-Modell 99,99 % Accuracy!"),
            (1, "[[B:Macro- vs. Micro-Averaging]] (SLP3 Kap. 4.9.1):"),
            (2, "[[B:Macro]]: Mittel über Klassen-Scores → kleine Klassen zählen gleich stark (Tag 7 Macro-F₁ = [[B:0,849]])."),
            (2, "[[B:Micro]]: Zählungen poolen → von großen Klassen dominiert; bei Single-Label = Accuracy ([[B:0,847]])."),
        ],
        l1_size=15.0, l2_size=13.5,
    )
    f1_omml = (
        m_r("P") + m_txt(" = ") + m_frac(m_r("TP"), m_r("TP") + m_txt(" + ") + m_r("FP"))
        + m_txt(" ,  ")
        + m_r("R") + m_txt(" = ") + m_frac(m_r("TP"), m_r("TP") + m_txt(" + ") + m_r("FN"))
        + m_txt(" ,  ")
        + m_sub(m_r("F"), m_txt("1")) + m_txt(" = ") + m_frac(m_txt("2") + m_r("PR"), m_r("P") + m_txt(" + ") + m_r("R"))
    )
    add_formula_box(s, 53.2, 280.0, 470.0, 54.0, f1_omml, font_size_pt=14.5)
    add_styled_table(
        s, 53.2, 344.0,
        [185.0, 95.0, 95.0, 95.0],
        [25.0, 24.0, 24.0, 24.0, 24.0, 25.0],
        [
            ["Kategorie (5 Epochen)", "Precision", "Recall", "F₁-Score"],
            ["comp.graphics", "0,845", "0,887", "0,866"],
            ["rec.autos", "0,742", "0,863", "0,798"],
            ["sci.space", "0,855", "0,812", "0,833"],
            ["soc.religion.christian", "0,985", "0,825", "0,898"],
            ["Macro / Micro (271/320)", "0,857 / 0,847", "0,847 / 0,847", "0,849 / 0,847"],
        ],
        col_aligns=["l", "ctr", "ctr", "ctr"],
        font_size_pt=11.0,
        highlight_cells={
            (2, 1): ("FDF4ED", RED, True),
            (4, 1): ("EEF4FB", NAVY, True),
            (5, 0): ("EEF4FB", NAVY, True),
            (5, 3): ("EEF4FB", NAVY, True),
        },
    )
    add_picture(s, ASSETS / "fig_tag7_confusion_matrix.png", 538.0, 94.0, 376.0)
    add_card(
        s, 538.0, 396.0, 376.0, 94.0,
        "Fehleranalyse (Tag 7 Aufgabe 6.3)",
        ["Größte Verwechslung zwischen [[C:rec.autos]] & [[C:sci.space]] (9 + 8): Wörter wie [[I:engine, fuel, launch]] passen zu beiden!"],
        fill_hex=WARM_BG, border_hex=ORANGE, title_color="A64D12", title_size=12.5, body_size=12.0,
    )
    add_footer(s, pno, "Quelle: SLP3, Kap. 4.9.1, Gl. 4.42–4.44 & Abb. 4.8–4.9 · Praxis: Tag 7 Lösungen Aufg. 6.3 (5 Epochen)")

    # =========================================================================
    # S33: Grenzen von Bag-of-Words & Vorhersage neuer Sätze
    # =========================================================================
    pno += 1
    s = new_slide(prs)
    add_title(s, "Grenzen von Bag-of-Words: Test an neuen Sätzen (Tag 7)")
    add_styled_table(
        s, 53.2, 98.0,
        [430.0, 175.0, 90.0, 160.0],
        [29.0, 38.0, 38.0, 38.0, 38.0, 44.0],
        [
            ["Neuer Eingabesatz (Tutorial, 10 Epochen)", "Vorhersage", "P(ŷ)", "Bewertung"],
            ["\"My car engine makes a strange noise when I start it in the morning.\"", "rec.autos", "0,77", "Korrekt (0,55 bei 5 Ep.)"],
            ["\"How do I render a 3D scene with realistic shadows?\"", "comp.graphics", "0,50", "Korrekt"],
            ["\"We pray every Sunday morning in our church.\"", "soc.religion.christian", "0,50", "Korrekt"],
            ["\"The rocket launch was delayed because of the weather.\"", "sci.space", "0,40", "Korrekt"],
            ["\"The new telescope will take sharp pictures of distant galaxies.\"", "comp.graphics", "0,34", "Fehlklassifikation!"],
        ],
        col_aligns=["l", "ctr", "ctr", "l"],
        font_size_pt=11.5,
        highlight_cells={(5, 1): ("FDF4ED", RED, True), (5, 3): ("FDF4ED", RED, True)},
    )
    add_bullets(
        s, 53.2, 342.0, 855.0, 155.0,
        [
            (1, "[[R:Warum landet das Teleskop bei comp.graphics?]]"),
            (2, "Das Wort [[C:„pictures“]] (und [[C:„sharp“]]) triggert [[C:comp.graphics]] stärker als [[C:„telescope“ / „galaxies“]] für [[C:sci.space]]."),
            (1, "[[B:Drei strukturelle Grenzen von Bag-of-Words]]: (1) Keine [[R:Wortstellung/Syntax]], (2) keine [[R:Negation]] ([[I:„not good“]] ≈ [[I:„good“]] + [[I:„not“]]), (3) keine [[R:Synonyme]] ohne Embeddings."),
        ],
        l1_size=16.5, l2_size=14.8,
    )
    add_footer(s, pno, "Praxis: Tag 7 Tutorial (Meilenstein 7, Zelle 17)")

    # =========================================================================
    # S34: Ausblick: Von BoW-MLPs zu Embedding-Layern & Transformern (SLP3 6.5)
    # =========================================================================
    pno += 1
    s = new_slide(prs)
    add_title(s, "Ausblick: Embedding-Layer, Pooling & Transformer")
    add_flow_cards(
        s, 53.2, 96.0, 192.0, 102.0,
        [
            ("1. Subword-IDs", ["BPE / SentencePiece", "w = [3, 524, 902]"], LIGHT_BG, DARK_BLUE, NAVY),
            ("2. Lookup E[|V|×d]", ["One-Hot × E", "N × [1×d] Vektoren"], LIGHT_BG, DARK_BLUE, NAVY),
            ("3. Pooling / Sequenz", ["Mean- / Max-Pooling", "oder Attention/RNN"], WARM_BG, ORANGE, "A64D12"),
            ("4. MLP → Softmax", ["Hidden h → Logits z", "ŷ = softmax(z)"], "EEF6EE", GREEN, GREEN),
        ],
        gap=29.0, title_size=14.0, body_size=12.8, arrow_color=BLUE,
    )
    pool_omml = (
        m_sub(m_r("x"), m_txt("mean")) + m_txt(" = ")
        + m_frac(m_txt("1"), m_r("N"))
        + m_nary("∑", m_r("i") + m_txt("=1"), m_r("N"), m_r("e") + m_delim(m_sub(m_r("w"), m_r("i"))))
        + m_txt(" ,     ")
        + m_r("E") + m_txt(" ∈ ")
        + m_sup(m_txt("ℝ"), m_delim(m_r("V"), beg="|", end="|") + m_txt("×") + m_r("d"))
    )
    add_formula_box(s, 53.2, 214.0, 855.0, 74.0, pool_omml, font_size_pt=17.0)
    add_bullets(
        s, 53.2, 302.0, 855.0, 195.0,
        [
            (1, "[[B:Representation Learning]] (SLP3 Kap. 6.5): Statt handgebauter Features lernt die Embedding-Matrix [[I:E]] (bzw. [[C:nn.Embedding]]) nützliche Merkmale direkt mit."),
            (2, "[[B:Mean-/Max-Pooling]] bündelt beliebig lange Texte zu einem [1×[[I:d]]]-Vektor (effizient für Klassifikation, ignoriert noch die Reihenfolge)."),
            (2, "[[B:Nächste Schritte im Kurs]]: Sequenzmodelle [[B:RNN / LSTM / GRU]] (Tag 14) und [[R:Transformer / kontextuelle Embeddings]] (BERT, GPT) lösen Wortstellung & Polysemie."),
            (1, "[[B:Gute Praxis]]: 10-fache Kreuzvalidierung, Signifikanztests, Interpretierbarkeit & [[B:Model Cards]] (SLP3 Kap. 4.10–4.13)."),
        ],
        l1_size=16.5, l2_size=14.8,
    )
    add_footer(s, pno, "Quelle: Jurafsky & Martin (SLP3), Kap. 4.10–4.13 & 6.5, Gl. 6.21–6.22, Abb. 6.11–6.13")

    # =========================================================================
    # S35: Übersicht (Closing overview)
    # =========================================================================
    pno += 1
    add_agenda_slide(prs, pno, None, items=AGENDA_ITEMS, footer_text=FOOTER_TAG)

    # =========================================================================
    # S36: Überblick und Literatur
    # =========================================================================
    pno += 1
    s = new_slide(prs)
    add_title(s, "Überblick und Literatur")
    add_bullets(
        s, 53.2, 102.0, 855.0, 395.0,
        [
            (1, "[[B:Überblick]]"),
            (2, "Textklassifikation: Aufgabe, Trainings-/Test-Pipeline & Vermeidung von Data Leakage"),
            (2, "Tokenisierung: Types vs. Instances, Heaps-Gesetz, Morphologie, Unicode/UTF-8, BPE & Regex"),
            (2, "Textvergleich: One-Hot, Bag-of-Words, Ko-Okkurrenzen, Kosinus-Ähnlichkeit, Stoppwort-Falle & TF-IDF/BM25"),
            (2, "Dichte Embeddings: Word2Vec (SGNS), GloVe, fastText, Analogien, Bias & Evaluation"),
            (2, "PyTorch-TextMLP: Softmax, ReLU, Cross-Entropy, Lernkurven, Macro/Micro-F₁ & Ausblick auf Embedding-Layer"),
            (1, "[[B:Literatur]]", 14.0),
            (2, "Daniel Jurafsky & James H. Martin: [[I:Speech and Language Processing]] (3. Aufl., Entwurf 2025/2026) – Kap. 2, 4, 5, 6 & 11 ([[C:https://web.stanford.edu/~jurafsky/slp3/]])"),
            (2, "Begleitende Praxis: Tag-7-Notebooks [[C:Tag07_Tutorial.ipynb]] & [[C:Tag07_Aufgaben_Grundlegend.ipynb]] (20 Newsgroups)"),
        ],
        l1_size=19.0, l2_size=16.0,
    )
    add_footer(s, pno, FOOTER_TAG)

    # =========================================================================
    # S37: Vielen Dank / Fragen/Feedback/Wünsche?
    # =========================================================================
    pno += 1
    add_thank_you_slide(prs)

    # =========================================================================
    # S38: Danksagungen
    # =========================================================================
    pno += 1
    s = new_slide(prs)
    add_title(s, "Danksagungen")
    add_bullets(
        s, 53.2, 112.0, 855.0, 350.0,
        [
            (1, "Die Folien und Materialien basieren auf"),
            (2, "Daniel Jurafsky & James H. Martin, Stanford University: [[I:Speech and Language Processing (3rd ed. draft)]] und Vorlesungsfolien ([[C:https://web.stanford.edu/~jurafsky/slp3/]])"),
            (2, "Vorlesungsdesign und deutsche Kursstruktur in Anlehnung an Prof. Dr. Eirini Ntoutsi (Freie Universität Berlin) und die LMU-München-KDD-I-Vorlesung"),
            (2, "Begleitende PyTorch-Experimente auf Basis des scikit-learn 20-Newsgroups-Datensatzes (Tag 7 – Neuronale Netze)"),
        ],
        l1_size=19.0, l2_size=16.5,
    )
    add_footer(s, pno, FOOTER_TAG)

    OUT_PPTX.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(OUT_PPTX))
    print(f"Saved PPTX ({len(prs.slides)} slides) -> {OUT_PPTX}")

    if skip_keynote:
        return

    print("Converting PPTX -> Keynote (.key) + QA PDF via Keynote...")
    convert_pptx_to_key_and_pdf(OUT_PPTX, out_key, QA_PDF)
    print(f"Saved Keynote -> {out_key}")

    grids = render_qa_grids(QA_PDF, QA_DIR, "nn_tag07", cols=3, rows=3)
    print(f"Generated {len(grids)} QA grids:")
    for g in grids:
        print(f"  {g}")

    findings = audit_qa_pdf(QA_PDF, OUT_PPTX)
    print(f"QA audit findings: {findings}")
    if findings:
        raise RuntimeError(f"QA audit reported issues: {findings}")


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--out-key", type=Path, default=DEFAULT_TARGET_KEY)
    ap.add_argument("--skip-keynote", action="store_true")
    args = ap.parse_args()
    build_all_slides(out_key=args.out_key, skip_keynote=args.skip_keynote)


if __name__ == "__main__":
    main()
