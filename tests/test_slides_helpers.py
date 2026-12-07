"""Unit tests for reusable OMML builders, slide helpers, and PDF QA checks."""

from __future__ import annotations

from pathlib import Path
from lxml import etree
from pptx import Presentation

import deck_helpers as dh
import omml
from keynote_export import audit_qa_pdf


def _write_text_pdf(path: Path, text: str, x: float = 72.0, y: float = 450.0) -> None:
    """Write a minimal single-page 960x540 PDF containing one text string."""
    escaped = text.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
    stream = f"BT /F1 14 Tf {x:.1f} {y:.1f} Td ({escaped}) Tj ET".encode("latin-1")
    objs = [
        b"1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj\n",
        b"2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj\n",
        b"3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 960 540] "
        b"/Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >> endobj\n",
        b"4 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> endobj\n",
        f"5 0 obj << /Length {len(stream)} >>\nstream\n".encode("ascii")
        + stream
        + b"\nendstream endobj\n",
    ]
    out = bytearray(b"%PDF-1.4\n")
    offsets: list[int] = []
    for obj in objs:
        offsets.append(len(out))
        out.extend(obj)
    xref_pos = len(out)
    out.extend(f"xref\n0 {len(objs) + 1}\n0000000000 65535 f \n".encode("ascii"))
    for off in offsets:
        out.extend(f"{off:010d} 00000 n \n".encode("ascii"))
    out.extend(
        f"trailer << /Size {len(objs) + 1} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode(
            "ascii"
        )
    )
    path.write_bytes(bytes(out))


def test_omml_accents_and_xml() -> None:
    vec_xml = omml.wrap_a14_math(omml.m_vec(omml.m_r("x")))
    hat_xml = omml.wrap_a14_math(omml.m_hat(omml.m_r("y")))
    vec_el = etree.fromstring(vec_xml)
    hat_el = etree.fromstring(hat_xml)
    ns = {"m": omml.M_NS}
    assert vec_el.xpath(".//m:accPr/m:chr/@m:val", namespaces=ns) == ["⃗"]
    assert hat_el.xpath(".//m:accPr/m:chr/@m:val", namespaces=ns) == ["\u0302"]


def test_rich_markup_handles_brackets_and_inline_vec() -> None:
    prs = Presentation()
    prs.slide_width = dh.Pt(960)
    prs.slide_height = dh.Pt(540)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    dh.add_bullets(
        slide,
        53.2,
        96.0,
        800.0,
        200.0,
        [
            (1, "[[C:INDEX['car']=663]] und [[C:z = [0,6; 1,1]]] und [[C:\\b[tT]he\\b]]"),
            (2, "Vektor [[VEC:x]] mit [[R:Fehler]] und [[B:Fett]]"),
        ],
    )
    tf = slide.shapes[0].text_frame
    p0_text = "".join(r.text for r in tf.paragraphs[0].runs)
    assert "[[" not in p0_text and "]]" not in p0_text
    assert "INDEX['car']=663" in p0_text
    assert "z = [0,6; 1,1]" in p0_text
    assert "\\b[tT]he\\b" in p0_text

    # Inline OMML element is appended directly to paragraph XML
    p1_xml = etree.tostring(tf.paragraphs[1]._p, encoding="unicode")
    assert "a14:m" in p1_xml and "m:oMath" in p1_xml


def test_slide_helpers_build_components() -> None:
    prs = Presentation()
    prs.slide_width = dh.Pt(960)
    prs.slide_height = dh.Pt(540)
    blank = prs.slide_layouts[6]

    slide = prs.slides.add_slide(blank)
    dh.add_title(slide, "Testfolie")
    dh.add_flow_cards(
        slide,
        53.2,
        120.0,
        190.0,
        90.0,
        [
            ("1. Schritt", ["Zeile A"], dh.LIGHT_BG, dh.DARK_BLUE, dh.NAVY),
            ("2. Schritt", ["Zeile B"], dh.WARM_BG, dh.ORANGE, "A64D12"),
        ],
    )
    dh.add_formula_box(slide, 53.2, 240.0, 400.0, 60.0, omml.m_hat(omml.m_r("y")) + omml.m_txt(" = 1"))
    dh.add_styled_table(
        slide,
        53.2,
        320.0,
        [150.0, 150.0],
        [28.0, 28.0],
        [["Spalte A", "Spalte B"], ["Wert 1", "Wert 2"]],
        monospace_cols={1},
    )
    dh.add_footer(slide, 1, "Quelle: Test")

    assert any(sh.has_table for sh in slide.shapes)
    assert len(slide.shapes) >= 8


def test_audit_qa_pdf_detects_clean_and_broken_pages(tmp_path: Path) -> None:
    clean_pdf = tmp_path / "clean.pdf"
    _write_text_pdf(clean_pdf, "Clean slide body text without issues", x=60.0, y=450.0)
    assert audit_qa_pdf(clean_pdf) == []

    broken_pdf = tmp_path / "broken.pdf"
    _write_text_pdf(broken_pdf, "Stray [[C:tag]] overflow", x=10.0, y=450.0)
    findings = audit_qa_pdf(broken_pdf)
    assert len(findings) == 1
    issues = findings[0]["issues"]
    assert "stray_markup_brackets" in issues
    assert any(i.startswith("left_overflow") for i in issues)
