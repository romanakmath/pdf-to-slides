"""Verified CID-to-Unicode overrides and CambriaMath deduplication helpers."""

from __future__ import annotations

# Verified (font_base, cid) -> Unicode string overrides where PDF ToUnicode is wrong/missing.
CID_OVERRIDES: dict[tuple[str, int], str] = {
    # CambriaMath (09.ML4DS.Regression.pdf & 02.ML4DS.Data.pdf)
    ("CambriaMath", 0x0028): "(",
    ("CambriaMath", 0x0029): ")",
    ("CambriaMath", 0x002B): "+",
    ("CambriaMath", 0x002C): ",",
    ("CambriaMath", 0x0030): "0",
    ("CambriaMath", 0x0031): "1",
    ("CambriaMath", 0x0032): "2",
    ("CambriaMath", 0x0033): "3",
    ("CambriaMath", 0x003D): "=",
    ("CambriaMath", 0x003E): ">",
    ("CambriaMath", 0x0209): "·",
    ("CambriaMath", 0x0526): "\u20d7",  # combining right arrow above (vector accent)
    ("CambriaMath", 0x0539): "ℝ",
    ("CambriaMath", 0x055A): "←",
    ("CambriaMath", 0x05D0): "∈",
    ("CambriaMath", 0x0643): "⊆",
    ("CambriaMath", 0x06AE): "⋯",
    ("CambriaMath", 0x0725): "C",
    ("CambriaMath", 0x072E): "L",
    ("CambriaMath", 0x073B): "Y",
    ("CambriaMath", 0x0741): "e",
    ("CambriaMath", 0x0742): "f",
    ("CambriaMath", 0x0744): "h",
    ("CambriaMath", 0x0745): "i",
    ("CambriaMath", 0x0748): "l",
    ("CambriaMath", 0x0749): "m",
    ("CambriaMath", 0x074A): "n",
    ("CambriaMath", 0x074B): "o",
    ("CambriaMath", 0x074C): "p",
    ("CambriaMath", 0x074F): "s",
    ("CambriaMath", 0x0750): "t",
    ("CambriaMath", 0x0752): "v",
    ("CambriaMath", 0x0753): "w",
    ("CambriaMath", 0x0754): "x",
    ("CambriaMath", 0x0755): "y",
    ("CambriaMath", 0x0756): "z",
    ("CambriaMath", 0x07DF): "η",
    ("CambriaMath", 0x07E3): "λ",
    ("CambriaMath", 0x07EA): "σ",
    ("CambriaMath", 0x07F4): "∂",
    ("CambriaMath", 0x0B34): "0",
    ("CambriaMath", 0x0B40): "=",
    ("CambriaMath", 0x0BDC): "i",
    ("CambriaMath", 0x0BE1): "n",
    ("CambriaMath", 0x0D46): "−",
    ("CambriaMath", 0x0D52): "≥",
    ("CambriaMath", 0x0DCD): "∑",
    # Wingdings-Regular
    ("Wingdings-Regular", 0x00C5): "←",
    ("Wingdings-Regular", 0x00C6): "→",
    ("Wingdings-Regular", 0x00CE): "→",
    # SegoeUISymbol
    ("SegoeUISymbol", 0x0671): "❑",
    # ArialMT bullets
    ("ArialMT", 0x0095): "•",
    ("ArialMT", 0x0176): "■",
    ("ArialMT", 0x0192): "▪",
    # SymbolMT
    ("SymbolMT", 0x000E): "+",
    ("SymbolMT", 0x0010): "−",
    ("SymbolMT", 0x0020): "=",
    ("SymbolMT", 0x0046): "χ",
    ("SymbolMT", 0x0056): "σ",
    ("SymbolMT", 0x0066): "∞",
    ("SymbolMT", 0x007C): "≈",
    ("SymbolMT", 0x0098): "·",
    ("SymbolMT", 0x00A6): "∑",
}

ITALIC_MATH_CIDS = {
    0x0725, 0x072E, 0x073B, 0x0741, 0x0742, 0x0744, 0x0745, 0x0748,
    0x0749, 0x074A, 0x074B, 0x074C, 0x074F, 0x0750, 0x0752, 0x0753,
    0x0754, 0x0755, 0x0756, 0x07DF, 0x07E3, 0x07EA, 0x07F4, 0x0BDC,
    0x0BE1,
}


def font_base(fontname: str) -> str:
    """Strip PDF subset tag like 'ZLRZUK+'."""
    return fontname.split("+")[-1] if "+" in fontname else fontname


def decode_char(fontname: str, cid: int, fallback_text: str) -> str:
    """Return clean Unicode text for a PDF character."""
    fb = font_base(fontname)
    if (fb, cid) in CID_OVERRIDES:
        return CID_OVERRIDES[(fb, cid)]
    if fallback_text == "\uf0e0":
        return "→"
    if fallback_text == "\uf0df":
        return "←"
    if fallback_text == "\uf0e8":
        return "→"
    # Fix doubled CambriaMath ToUnicode strings like '𝑥𝑥' if any slipped through
    if fb == "CambriaMath" and len(fallback_text) == 2 and fallback_text[0] == fallback_text[1]:
        return fallback_text[0]
    return fallback_text
