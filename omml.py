"""OOXML Math (<a14:m><m:oMath>) builders and verified display formula registry."""

from __future__ import annotations

from dataclasses import dataclass
from html import escape

A14_NS = "http://schemas.microsoft.com/office/drawing/2010/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def m_r(text: str, italic: bool = True, size_pt: float | None = None) -> str:
    """Math run; sty='p' keeps operators/upright text non-italic if needed."""
    sty = "" if italic else '<m:rPr><m:sty m:val="p"/></m:rPr>'
    rpr = ""
    if size_pt is not None:
        sz = int(round(size_pt * 100))
        rpr = f'<a:rPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" sz="{sz}"/><a:latin xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" typeface="Cambria Math"/>'
        # a:rPr sits inside m:r only in PowerPoint if wrapped properly; Keynote ignores or uses default size,
        # so we set paragraph defRPr size on the containing <a:p> instead.
        rpr = ""
    return f"<m:r>{sty}{rpr}<m:t>{escape(text)}</m:t></m:r>"


def m_txt(text: str) -> str:
    return m_r(text, italic=False)


def m_frac(num: str, den: str) -> str:
    return f"<m:f><m:num>{num}</m:num><m:den>{den}</m:den></m:f>"


def m_sqrt(body: str) -> str:
    return f'<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/>{f"<m:e>{body}</m:e>"}</m:rad>'


def m_sub(base: str, sub: str) -> str:
    return f"<m:sSub><m:e>{base}</m:e><m:sub>{sub}</m:sub></m:sSub>"


def m_sup(base: str, sup: str) -> str:
    return f"<m:sSup><m:e>{base}</m:e><m:sup>{sup}</m:sup></m:sSup>"


def m_sub_sup(base: str, sub: str, sup: str) -> str:
    return f"<m:sSubSup><m:e>{base}</m:e><m:sub>{sub}</m:sub><m:sup>{sup}</m:sup></m:sSubSup>"


def m_bar(body: str) -> str:
    return f'<m:bar><m:barPr><m:pos m:val="top"/></m:barPr><m:e>{body}</m:e></m:bar>'


def m_acc(body: str, chr_val: str = "⃗") -> str:
    """Accent mark above an expression (e.g. vector arrow or hat)."""
    return f'<m:acc><m:accPr><m:chr m:val="{escape(chr_val)}"/></m:accPr><m:e>{body}</m:e></m:acc>'


def m_vec(body: str) -> str:
    return m_acc(body, "⃗")


def m_hat(body: str) -> str:
    return m_acc(body, "\u0302")


def m_delim(body: str, beg: str = "(", end: str = ")") -> str:
    return f'<m:d><m:dPr><m:begChr m:val="{escape(beg)}"/><m:endChr m:val="{escape(end)}"/></m:dPr><m:e>{body}</m:e></m:d>'


def m_nary(chr_val: str, sub: str, sup: str, body: str, lim_loc: str = "undOvr") -> str:
    sub_xml = f"<m:sub>{sub}</m:sub>" if sub else "<m:sub/>"
    sup_xml = f"<m:sup>{sup}</m:sup>" if sup else "<m:sup/>"
    return (
        f'<m:nary><m:naryPr><m:chr m:val="{escape(chr_val)}"/><m:limLoc m:val="{lim_loc}"/>'
        f'{"<m:subHide m:val=\"1\"/>" if not sub else ""}'
        f'{"<m:supHide m:val=\"1\"/>" if not sup else ""}'
        f"</m:naryPr>{sub_xml}{sup_xml}<m:e>{body}</m:e></m:nary>"
    )


def wrap_a14_math(inner_omath: str) -> str:
    return (
        f'<a14:m xmlns:a14="{A14_NS}" xmlns:m="{M_NS}">'
        f"<m:oMathPara><m:oMath>{inner_omath}</m:oMath></m:oMathPara>"
        f"</a14:m>"
    )


def wrap_inline_vec(letter: str) -> str:
    return wrap_a14_math(m_vec(m_r(letter)))


@dataclass(frozen=True)
class DisplayFormula:
    """A verified display equation replacing PDF glyphs inside bbox (x0, top, x1, bottom) pt."""
    bbox: tuple[float, float, float, float]
    omath_inner: str
    font_size_pt: float = 18.0
    align: str = "ctr"  # 'l' | 'ctr' | 'r'
    # Optional placement override (x0, top, width, height) in pt; defaults to bbox padded
    place_box: tuple[float, float, float, float] | None = None


def _cost_eq() -> str:
    return (
        m_r("Cost") + m_delim(m_r("h")) + m_txt(" = ")
        + m_r("Loss") + m_delim(m_r("h")) + m_txt(" + ")
        + m_r("λ") + m_r("Complexity") + m_delim(m_r("h"))
    )


def _xbar() -> str:
    return m_bar(m_r("x"))


def _ybar() -> str:
    return m_bar(m_r("y"))


def _chi_sq_def() -> str:
    num = m_sup(
        m_delim(m_sub(m_r("o"), m_r("ij")) + m_txt(" − ") + m_sub(m_r("e"), m_r("ij"))),
        m_txt("2"),
    )
    frac = m_frac(num, m_sub(m_r("e"), m_r("ij")))
    inner = m_nary("∑", m_r("j") + m_txt("=1"), m_r("r"), frac)
    outer = m_nary("∑", m_r("i") + m_txt("=1"), m_r("c"), inner)
    return m_sup(m_r("χ"), m_txt("2")) + m_txt(" = ") + outer


def _eij_def() -> str:
    return m_sub(m_r("e"), m_r("ij")) + m_txt(" = ") + m_frac(
        m_sub(m_r("h"), m_r("i")) + m_sub(m_r("h"), m_r("j")), m_r("n")
    )


# Keyed by (deck_key, 1-indexed page_num).
# Coordinates are PDF points (960 x 540).
DISPLAY_FORMULAS: dict[tuple[str, int], list[DisplayFormula]] = {
    ("09.Reg", 10): [
        DisplayFormula(
            bbox=(385.0, 224.0, 565.0, 250.0),
            omath_inner=(
                m_sub(m_r("f"), m_r("w")) + m_delim(m_r("x")) + m_txt(" = ")
                + m_sub(m_r("w"), m_txt("1")) + m_txt(" · ") + m_r("x")
                + m_txt(" + ") + m_sub(m_r("w"), m_txt("0"))
            ),
            font_size_pt=20.0,
        ),
    ],
    ("09.Reg", 13): [
        DisplayFormula(
            bbox=(708.0, 458.0, 888.0, 502.0),
            omath_inner=(
                m_sub(m_r("w"), m_r("i")) + m_txt(" ← ") + m_sub(m_r("w"), m_r("i"))
                + m_txt(" − ") + m_r("η")
                + m_frac(m_r("∂", italic=False), m_r("∂", italic=False) + m_sub(m_r("w"), m_r("i")))
                + m_r("Loss") + m_delim(m_r("w"))
            ),
            font_size_pt=14.0,
            align="l",
        ),
    ],
    ("09.Reg", 15): [
        DisplayFormula(
            bbox=(308.0, 210.0, 642.0, 238.0),
            omath_inner=(
                m_r("f") + m_delim(m_r("x")) + m_txt(" = ")
                + m_sub(m_r("w"), m_txt("0")) + m_txt(" + ")
                + m_sub(m_r("w"), m_txt("1")) + m_r("x") + m_txt(" + ")
                + m_sub(m_r("w"), m_txt("2")) + m_sup(m_r("x"), m_txt("2"))
                + m_txt(" + ⋯ + ") + m_sub(m_r("w"), m_r("n")) + m_sup(m_r("x"), m_r("n"))
            ),
            font_size_pt=18.0,
        ),
        DisplayFormula(
            bbox=(136.0, 289.0, 262.0, 310.0),
            omath_inner=(
                m_r("f") + m_delim(m_r("x")) + m_txt(" = ")
                + m_sub(m_r("w"), m_txt("0")) + m_txt(" + ") + m_sub(m_r("w"), m_txt("1")) + m_r("x")
            ),
            font_size_pt=15.0,
            align="l",
        ),
        DisplayFormula(
            bbox=(100.0, 334.0, 300.0, 358.0),
            omath_inner=(
                m_r("f") + m_delim(m_r("x")) + m_txt(" = ")
                + m_sub(m_r("w"), m_txt("0")) + m_txt(" + ") + m_sub(m_r("w"), m_txt("1")) + m_r("x")
                + m_txt(" + ") + m_sub(m_r("w"), m_txt("2")) + m_sup(m_r("x"), m_txt("2"))
            ),
            font_size_pt=15.0,
            align="l",
        ),
        DisplayFormula(
            bbox=(100.0, 381.0, 358.0, 405.0),
            omath_inner=(
                m_r("f") + m_delim(m_r("x")) + m_txt(" = ")
                + m_sub(m_r("w"), m_txt("0")) + m_txt(" + ") + m_sub(m_r("w"), m_txt("1")) + m_r("x")
                + m_txt(" + ") + m_sub(m_r("w"), m_txt("2")) + m_sup(m_r("x"), m_txt("2"))
                + m_txt(" + ") + m_sub(m_r("w"), m_txt("3")) + m_sup(m_r("x"), m_txt("3"))
            ),
            font_size_pt=15.0,
            align="l",
        ),
    ],
    ("09.Reg", 18): [
        DisplayFormula(
            bbox=(202.0, 430.0, 490.0, 450.0),
            omath_inner=_cost_eq(),
            font_size_pt=18.0,
        ),
    ],
    ("09.Reg", 21): [
        DisplayFormula(
            bbox=(248.0, 217.5, 700.0, 290.0),
            omath_inner=(
                m_sub(m_r("f"), m_r("w")) + m_delim(m_r("x")) + m_txt(" = ")
                + m_sub(m_r("w"), m_txt("1")) + m_txt(" · ") + m_sub(m_r("x"), m_txt("1"))
                + m_txt(" + ") + m_sub(m_r("w"), m_txt("2")) + m_sub(m_r("x"), m_txt("2"))
                + m_txt(" + ⋯ + ") + m_sub(m_r("w"), m_r("n")) + m_sub(m_r("x"), m_r("n"))
                + m_txt(" + ") + m_sub(m_r("w"), m_txt("0")) + m_txt(" = ")
                + m_nary("∑", m_r("i") + m_txt("=0"), m_r("n"), m_sub(m_r("w"), m_r("i")) + m_sub(m_r("x"), m_r("i")))
            ),
            font_size_pt=18.0,
        ),
    ],
    ("09.Reg", 24): [
        DisplayFormula(
            bbox=(306.0, 454.0, 642.0, 476.0),
            omath_inner=_cost_eq(),
            font_size_pt=18.0,
        ),
    ],
    ("09.Reg", 28): [
        DisplayFormula(
            bbox=(690.0, 378.0, 820.0, 428.0),
            omath_inner=(
                m_r("σ") + m_delim(m_r("z")) + m_txt(" = ")
                + m_frac(m_txt("1"), m_txt("1 + ") + m_sup(m_r("e"), m_txt("−") + m_r("z")))
            ),
            font_size_pt=18.0,
        ),
    ],
    # 02.Data display equations
    ("02.Data", 32): [
        DisplayFormula(
            bbox=(205.0, 238.0, 322.0, 308.0),
            omath_inner=(
                _xbar() + m_txt(" = ") + m_frac(m_txt("1"), m_r("n")) + m_txt(" · ")
                + m_nary("∑", m_r("i") + m_txt("=1"), m_r("n"), m_sub(m_r("x"), m_r("i")))
            ),
            font_size_pt=18.0,
        ),
        DisplayFormula(
            bbox=(196.0, 372.0, 308.0, 478.0),
            omath_inner=(
                _xbar() + m_txt(" = ")
                + m_frac(
                    m_nary("∑", m_r("i") + m_txt("=1"), m_r("n"), m_sub(m_r("w"), m_r("i")) + m_sub(m_r("x"), m_r("i"))),
                    m_nary("∑", m_r("i") + m_txt("=1"), m_r("n"), m_sub(m_r("w"), m_r("i"))),
                )
            ),
            font_size_pt=18.0,
        ),
    ],
    ("02.Data", 33): [
        DisplayFormula(
            bbox=(212.0, 174.0, 325.0, 240.0),
            omath_inner=(
                _xbar() + m_txt(" = ") + m_frac(m_txt("1"), m_r("n")) + m_txt(" · ")
                + m_nary("∑", m_r("i") + m_txt("=1"), m_r("n"), m_sub(m_r("x"), m_r("i")))
            ),
            font_size_pt=18.0,
        ),
    ],
    ("02.Data", 37): [
        DisplayFormula(
            bbox=(216.0, 218.0, 396.0, 290.0),
            omath_inner=(
                m_sup(m_r("σ"), m_txt("2")) + m_txt(" = ") + m_frac(m_txt("1"), m_r("n"))
                + m_nary(
                    "∑",
                    m_r("i") + m_txt("=1"),
                    m_r("n"),
                    m_sup(m_delim(m_sub(m_r("x"), m_r("i")) + m_txt(" − ") + _xbar()), m_txt("2")),
                )
            ),
            font_size_pt=18.0,
        ),
        DisplayFormula(
            bbox=(202.0, 390.0, 408.0, 458.0),
            omath_inner=(
                m_r("σ") + m_txt(" = ")
                + m_sqrt(
                    m_frac(m_txt("1"), m_r("n")) + m_txt(" · ")
                    + m_nary(
                        "∑",
                        m_r("i") + m_txt("=1"),
                        m_r("n"),
                        m_sup(m_delim(m_sub(m_r("x"), m_r("i")) + m_txt(" − ") + _xbar()), m_txt("2")),
                    )
                )
            ),
            font_size_pt=18.0,
        ),
    ],
    ("02.Data", 44): [
        DisplayFormula(
            bbox=(256.0, 152.0, 440.0, 230.0),
            omath_inner=(
                m_sub(m_r("r"), m_r("XY")) + m_txt(" = ")
                + m_frac(
                    m_nary(
                        "∑",
                        m_r("i") + m_txt("=1"),
                        m_r("n"),
                        m_delim(m_sub(m_r("x"), m_r("i")) + m_txt(" − ") + _xbar())
                        + m_txt(" · ")
                        + m_delim(m_sub(m_r("y"), m_r("i")) + m_txt(" − ") + _ybar()),
                    ),
                    m_sub(m_r("σ"), m_r("X")) + m_sub(m_r("σ"), m_r("Y")),
                )
            ),
            font_size_pt=18.0,
        ),
    ],
    ("02.Data", 46): [
        DisplayFormula(
            bbox=(195.0, 415.0, 384.0, 495.0),
            omath_inner=_chi_sq_def(),
            font_size_pt=17.0,
        ),
        DisplayFormula(
            bbox=(676.0, 424.0, 785.0, 502.0),
            omath_inner=_eij_def(),
            font_size_pt=17.0,
        ),
    ],
    ("02.Data", 47): [
        DisplayFormula(
            bbox=(798.0, 418.0, 880.0, 482.0),
            omath_inner=_eij_def(),
            font_size_pt=17.0,
        ),
    ],
    ("02.Data", 49): [
        DisplayFormula(
            bbox=(325.0, 278.0, 498.0, 344.0),
            omath_inner=_chi_sq_def(),
            font_size_pt=17.0,
        ),
        DisplayFormula(
            bbox=(145.0, 360.0, 758.0, 418.0),
            omath_inner=(
                m_sup(m_r("χ"), m_txt("2")) + m_txt(" = ")
                + m_frac(m_sup(m_delim(m_txt("250 − 90")), m_txt("2")), m_txt("90")) + m_txt(" + ")
                + m_frac(m_sup(m_delim(m_txt("50 − 210")), m_txt("2")), m_txt("210")) + m_txt(" + ")
                + m_frac(m_sup(m_delim(m_txt("200 − 360")), m_txt("2")), m_txt("360")) + m_txt(" + ")
                + m_frac(m_sup(m_delim(m_txt("1000 − 840")), m_txt("2")), m_txt("840"))
                + m_txt(" = 507.93")
            ),
            font_size_pt=16.0,
        ),
    ],
    ("02.Data", 51): [
        DisplayFormula(
            bbox=(325.0, 278.0, 498.0, 344.0),
            omath_inner=_chi_sq_def(),
            font_size_pt=17.0,
        ),
        DisplayFormula(
            bbox=(145.0, 360.0, 758.0, 418.0),
            omath_inner=(
                m_sup(m_r("χ"), m_txt("2")) + m_txt(" = ")
                + m_frac(m_sup(m_delim(m_txt("250 − 90")), m_txt("2")), m_txt("90")) + m_txt(" + ")
                + m_frac(m_sup(m_delim(m_txt("50 − 210")), m_txt("2")), m_txt("210")) + m_txt(" + ")
                + m_frac(m_sup(m_delim(m_txt("200 − 360")), m_txt("2")), m_txt("360")) + m_txt(" + ")
                + m_frac(m_sup(m_delim(m_txt("1000 − 840")), m_txt("2")), m_txt("840"))
                + m_txt(" = 507.93")
            ),
            font_size_pt=16.0,
        ),
    ],
    ("02.Data", 58): [
        DisplayFormula(
            bbox=(284.0, 262.0, 770.0, 322.0),
            omath_inner=(
                m_r("v'") + m_txt(" = ")
                + m_frac(
                    m_r("v") + m_txt(" − ") + m_sub(m_r("min"), m_r("A")),
                    m_sub(m_r("max"), m_r("A")) + m_txt(" − ") + m_sub(m_r("min"), m_r("A")),
                )
                + m_delim(
                    m_sub(m_r("new_max"), m_r("A")) + m_txt(" − ") + m_sub(m_r("new_min"), m_r("A"))
                )
                + m_txt(" + ") + m_sub(m_r("new_min"), m_r("A"))
            ),
            font_size_pt=16.0,
        ),
    ],
    ("02.Data", 59): [
        DisplayFormula(
            bbox=(356.0, 194.0, 496.0, 256.0),
            omath_inner=(
                m_r("v'") + m_txt(" = ")
                + m_frac(
                    m_r("v") + m_txt(" − ") + m_sub(m_r("mean"), m_r("A")),
                    m_sub(m_r("stand_dev"), m_r("A")),
                )
            ),
            font_size_pt=17.0,
        ),
    ],
    ("02.Data", 61): [
        DisplayFormula(
            bbox=(210.0, 294.0, 492.0, 333.0),
            omath_inner=(
                m_r("d") + m_delim(m_r("jack, mary")) + m_txt(" = ")
                + m_frac(m_txt("0 + 1"), m_txt("2 + 0 + 1")) + m_txt(" = 0.33")
            ),
            font_size_pt=15.0,
            align="l",
        ),
        DisplayFormula(
            bbox=(210.0, 333.0, 472.0, 372.0),
            omath_inner=(
                m_r("d") + m_delim(m_r("jack, jim")) + m_txt(" = ")
                + m_frac(m_txt("1 + 1"), m_txt("1 + 1 + 1")) + m_txt(" = 0.67")
            ),
            font_size_pt=15.0,
            align="l",
        ),
        DisplayFormula(
            bbox=(210.0, 372.0, 478.0, 411.0),
            omath_inner=(
                m_r("d") + m_delim(m_r("jim, mary")) + m_txt(" = ")
                + m_frac(m_txt("1 + 2"), m_txt("1 + 1 + 2")) + m_txt(" = 0.75")
            ),
            font_size_pt=15.0,
            align="l",
        ),
    ],
    ("02.Data", 62): [
        DisplayFormula(
            bbox=(152.0, 230.0, 304.0, 288.0),
            omath_inner=(
                m_r("d") + m_delim(m_r("i, j")) + m_txt(" = ") + m_frac(m_r("p") + m_txt(" − ") + m_r("m"), m_r("p"))
            ),
            font_size_pt=16.0,
            align="l",
        ),
    ],
}
