"""Offline conversion: LaTeX text / OMML -> MathType OLE without Word.

This is the no-Word, no-MathType path (e.g. CI, Linux via Wine-free pipeline,
machines without MathType installed, or Word-mode non-mojibake CJK equations):

1. LaTeX text formulas (``$...$``, ``$$...$$``, ``\\[...\\]``, ``\\(...\\)``)
   are rewritten as OMML using ``latex2mathml`` + ``MML2OMML.XSL`` (or
   pure-Python fallback), with combining accents, stretchy matrix fences,
   upright operator names, and optional font-size styling;
2. ``omml-converter`` replaces every OMML equation outside ``mc:Fallback``
   with a MathType OLE object (``Equation.DSMT4``); existing ``mc:Fallback``
   subtrees are stashed across ``omml-converter`` so running offline mode
   incrementally on an already-converted document never duplicates or nests
   fallback equations;
3. Enhanced MTEF v5 encoding during conversion:
   - ECMA-376 ``<m:mr><m:e>`` matrices and ``<m:d>`` stretchy delimiters map
     to genuine MTEF v5 ``MATRIX (0x05)`` and expanding fence templates
     (``tmPAREN`` / ``tmBRACE`` / ``tmBRACK`` / ``tmBAR`` / ``tmDBAR``);
   - ``\\dot`` / ``\\ddot`` / ``\\hat`` / ``\\tilde`` / ``\\bar`` / ``\\vec``
     emit genuine MTEF v5 ``EMBELL (0x06)`` accents (or ``tmOBAR`` / ``tmUBAR``
     for multi-character expressions);
   - Greek letters and math operators include Windows Symbol 8-bit glyph codes
     (``xfENC_CHAR_8 = 0x04``) so MathType 7 / ``MT6.dll`` renders ``−``, ``∂``,
     ``≈``, ``≤``, ``≥``, ``×``, ``∞`` cleanly with zero missing-glyph diamonds;
   - CJK characters use MTEF ``TF_TEXT_FE`` (typeface 12, East Asian text font
     such as Songti) so MathType 7 renders Chinese cleanly without mojibake;
   - ``\\sum`` / ``\\prod`` / ``\\int`` limits emit true MTEF v5 big-operator
     templates (``tmSUM`` / ``tmPROD`` / ``tmINTEG`` with correct ``tvINT_1``
     and ``tvBO_LOWER`` / ``tvBO_UPPER`` variation flags);
   - Configurable equation point size via ``font_size`` (defaults to ``12.0``
     pt in standalone offline mode, or omits the explicit override when
     ``MT6.dll`` will apply ``.eqp`` preferences right after);
   - Proportional ``<v:shape>`` dimensions estimated from formula structure.
4. the ProgID is normalized to ``Equation.DSMT4`` (MathType 7 registration).
"""

from __future__ import annotations

import argparse
from contextlib import contextmanager
import importlib
import json

from lxml import etree

from . import mt_prefs
from .fallback_omml import fallback
from .io_utils import M_NS, local_name, read_docx_items, write_docx_atomic

_STASH_ATTR = "docx2mt_fallback_stash"
_MML_NS = "http://www.w3.org/1998/Math/MathML"

# MTEF v5 constants
_TF_TEXT_FE = 12
_TF_EXPAND = 22
_SYM_SIZE = bytes([0x0D])

# Big-operator selectors: (selector, unicode_cp, default_centered, base_variation)
_BIGOP_SELECTORS = {
    "\u2211": (0x10, 0x2211, True, 0x00),   # ∑ tmSUM
    "\u220f": (0x11, 0x220F, True, 0x00),   # ∏ tmPROD
    "\u222b": (0x0F, 0x222B, False, 0x01),  # ∫ tmINTEG (tvINT_1 = 0x01)
}

# MTEF v5 EMBELL (0x06) embellishment type codes for single-char accents
_ACCENT_EMBELL = {
    "\u02d9": 2,  # ˙ emb1DOT (\dot)
    "\u0307": 2,
    "\u00a8": 3,  # ¨ emb2DOT (\ddot)
    "\u0308": 3,
    "\u20db": 4,  # emb3DOT (\dddot)
    "~": 8,       # embTILDE (\tilde)
    "\u02dc": 8,
    "\u0303": 8,
    "^": 9,       # embHAT (\hat)
    "\u02c6": 9,
    "\u0302": 9,
    "\u2192": 11, # → embRARROW (\vec)
    "\u20d7": 11,
    "\u2190": 12, # ← embLARROW
    "\u2194": 13, # ↔ embBARROW
    "\u00af": 17, # ¯ embOBAR (\bar)
    "\u02c9": 17,
    "\u0304": 17,
    "\u0305": 17,
    "\u2015": 17,
}
_OVERBAR_CHARS = {"\u00af", "\u02c9", "\u0304", "\u0305", "\u2015"}
_UNDERBAR_CHARS = {"_", "\u0332", "\u00af", "\u2015"}

# MTEF v5 fence template descriptors: (selector, left_mtcode, right_mtcode)
_FENCE_SPECS = {
    ("(", ")"): (0x01, 0x0028, 0x0029),        # tmPAREN
    ("{", "}"): (0x02, 0x007B, 0x007D),        # tmBRACE
    ("[", "]"): (0x03, 0x005B, 0x005D),        # tmBRACK
    ("|", "|"): (0x04, 0xEC07, 0xEC08),        # tmBAR
    ("\u2016", "\u2016"): (0x05, 0x2016, 0x2016),  # tmDBAR (‖)
    ("\u27e8", "\u27e9"): (0x00, 0x27E8, 0x27E9),  # tmANGLE (⟨⟩)
    ("\u230a", "\u230b"): (0x06, 0x230A, 0x230B),  # tmFLOOR (⌊⌋)
    ("\u2308", "\u2309"): (0x07, 0x2308, 0x2309),  # tmCEILING (⌈⌉)
}
_LEFT_ONLY_FENCES = {
    "(": (0x01, 0x0028),
    "{": (0x02, 0x007B),
    "[": (0x03, 0x005B),
    "|": (0x04, 0xEC07),
    "\u2016": (0x05, 0x2016),
    "\u27e8": (0x00, 0x27E8),
}
_RIGHT_ONLY_FENCES = {
    ")": (0x01, 0x0029),
    "}": (0x02, 0x007D),
    "]": (0x03, 0x005D),
    "|": (0x04, 0xEC08),
    "\u2016": (0x05, 0x2016),
    "\u27e9": (0x00, 0x27E9),
}

# Standard Windows Symbol font 8-bit glyph encoding (xfENC_CHAR_8 = 0x04)
_GREEK_ENC8 = {
    # Lowercase Greek (TF_LCGREEK)
    0x03B1: 0x61, 0x03B2: 0x62, 0x03C7: 0x63, 0x03B4: 0x64, 0x03B5: 0x65,
    0x03F5: 0x65, 0x03C6: 0x66, 0x03D5: 0x6A, 0x03B3: 0x67, 0x03B7: 0x68,
    0x03B9: 0x69, 0x03BA: 0x6B, 0x03BB: 0x6C, 0x03BC: 0x6D, 0x03BD: 0x6E,
    0x03BF: 0x6F, 0x03C0: 0x70, 0x03B8: 0x71, 0x03D1: 0x4A, 0x03C1: 0x72,
    0x03F1: 0x72, 0x03C3: 0x73, 0x03C2: 0x56, 0x03C4: 0x74, 0x03C5: 0x75,
    0x03D6: 0x76, 0x03C9: 0x77, 0x03BE: 0x78, 0x03C8: 0x79, 0x03B6: 0x7A,
    # Uppercase Greek (TF_UCGREEK)
    0x0391: 0x41, 0x0392: 0x42, 0x03A7: 0x43, 0x0394: 0x44, 0x0395: 0x45,
    0x03A6: 0x46, 0x0393: 0x47, 0x0397: 0x48, 0x0399: 0x49, 0x039A: 0x4B,
    0x039B: 0x4C, 0x039C: 0x4D, 0x039D: 0x4E, 0x039F: 0x4F, 0x03A0: 0x50,
    0x0398: 0x51, 0x03A1: 0x52, 0x03A3: 0x53, 0x03A4: 0x54, 0x03A5: 0x55,
    0x03A9: 0x57, 0x039E: 0x58, 0x03A8: 0x59, 0x0396: 0x5A,
}

_SYMBOL_ENC8 = {
    0x002B: 0x2B,  # +
    0x002D: 0x2D,  # -
    0x003C: 0x3C,  # <
    0x003D: 0x3D,  # =
    0x003E: 0x3E,  # >
    0x007C: 0x7C,  # |
    0x007E: 0x7E,  # ~
    0x00AC: 0xD8,  # ¬
    0x00B0: 0xB0,  # °
    0x00B1: 0xB1,  # ±
    0x00B7: 0xD7,  # ·
    0x00D7: 0xB4,  # ×
    0x00F7: 0xB8,  # ÷
    0x2022: 0xB7,  # •
    0x2026: 0xBC,  # …
    0x2032: 0xA2,  # ′
    0x2033: 0xB2,  # ″
    0x2044: 0xA4,  # ⁄
    0x2190: 0xAC,  # ←
    0x2191: 0xAD,  # ↑
    0x2192: 0xAE,  # →
    0x2193: 0xAF,  # ↓
    0x2194: 0xAB,  # ↔
    0x21D0: 0xDC,  # ⇐
    0x21D1: 0xDD,  # ⇑
    0x21D2: 0xDE,  # ⇒
    0x21D3: 0xDF,  # ⇓
    0x21D4: 0xDB,  # ⇔
    0x2200: 0x22,  # ∀
    0x2202: 0xB6,  # ∂
    0x2203: 0x24,  # ∃
    0x2205: 0xC6,  # ∅
    0x2207: 0xD1,  # ∇
    0x2208: 0xCE,  # ∈
    0x2209: 0xCF,  # ∉
    0x220B: 0x27,  # ∋
    0x220F: 0xD5,  # ∏
    0x2211: 0xE5,  # ∑
    0x2212: 0x2D,  # − (minus sign)
    0x2217: 0x2A,  # ∗
    0x221A: 0xD6,  # √
    0x221D: 0xB5,  # ∝
    0x221E: 0xA5,  # ∞
    0x2220: 0xD0,  # ∠
    0x2227: 0xD9,  # ∧
    0x2228: 0xDA,  # ∨
    0x2229: 0xC7,  # ∩
    0x222A: 0xC8,  # ∪
    0x222B: 0xF2,  # ∫
    0x2234: 0x5C,  # ∴
    0x223C: 0x7E,  # ∼
    0x2245: 0x40,  # ≅
    0x2248: 0xBB,  # ≈
    0x2260: 0xB9,  # ≠
    0x2261: 0xBA,  # ≡
    0x2264: 0xA3,  # ≤
    0x2265: 0xB3,  # ≥
    0x2282: 0xCC,  # ⊂
    0x2283: 0xC9,  # ⊃
    0x2284: 0xCB,  # ⊄
    0x2286: 0xCD,  # ⊆
    0x2287: 0xCA,  # ⊇
    0x2295: 0xC5,  # ⊕
    0x2297: 0xC4,  # ⊗
    0x22A5: 0x5E,  # ⊥
    0x22C5: 0xD7,  # ⋅
    0x22EF: 0xBC,  # ⋯
    0x27E8: 0xE1,  # ⟨
    0x27E9: 0xF1,  # ⟩
}

_BMP_LETTERLIKE = {
    0x2102: (7, "C"),  # ℂ
    0x210D: (7, "H"),  # ℍ
    0x2115: (7, "N"),  # ℕ
    0x2119: (7, "P"),  # ℙ
    0x211A: (7, "Q"),  # ℚ
    0x211D: (7, "R"),  # ℝ
    0x2124: (7, "Z"),  # ℤ
    0x212C: (3, "B"),  # ℬ
    0x2130: (3, "E"),  # ℰ
    0x2131: (3, "F"),  # ℱ
    0x210B: (3, "H"),  # ℋ
    0x2110: (3, "I"),  # ℐ
    0x2112: (3, "L"),  # ℒ
    0x2133: (3, "M"),  # ℳ
    0x211B: (3, "R"),  # ℛ
    0x212F: (3, "e"),  # ℯ
    0x210A: (3, "g"),  # ℊ
    0x2134: (3, "o"),  # ℴ
    0x210F: (3, "h"),  # ℏ
    0x2113: (3, "l"),  # ℓ
    0x2118: (3, "p"),  # ℘
    0x211C: (2, "R"),  # ℜ
    0x2111: (2, "I"),  # ℑ
}

_KNOWN_FUNCS = frozenset({
    "sin", "cos", "tan", "sec", "csc", "cot",
    "sinh", "cosh", "tanh", "coth",
    "arcsin", "arccos", "arctan",
    "log", "ln", "exp", "lim", "limsup", "liminf",
    "max", "min", "sup", "inf", "arg", "det", "dim",
    "gcd", "hom", "ker", "deg", "Pr", "rank", "diag", "tr", "sgn", "mod",
})

_UPRIGHT_PUNCT = frozenset("()[],.:;!?/%")


def _is_cjk_char(ch: str) -> bool:
    cp = ord(ch)
    return (
        0x2E80 <= cp <= 0x9FFF
        or 0xF900 <= cp <= 0xFAFF
        or 0xFE30 <= cp <= 0xFE4F
        or 0xFF00 <= cp <= 0xFFEF
    )


def _decode_smp_alphanum(ch: str) -> tuple[int | None, str]:
    """Map Unicode Mathematical Alphanumerics (SMP U+1D400..U+1D7FF & BMP
    letterlike symbols) to ``(mtef_typeface, bmp_char)``."""
    cp = ord(ch)
    if cp in _BMP_LETTERLIKE:
        return _BMP_LETTERLIKE[cp]
    # Latin blocks (26 uppercase + 26 lowercase per 52-char block)
    for base, tf in (
        (0x1D400, 7),  # Mathematical Bold
        (0x1D434, 3),  # Mathematical Italic
        (0x1D468, 7),  # Mathematical Bold Italic
        (0x1D49C, 3),  # Mathematical Script (\mathcal)
        (0x1D4D0, 7),  # Mathematical Bold Script
        (0x1D504, 3),  # Mathematical Fraktur
        (0x1D538, 7),  # Mathematical Double-Struck (\mathbb)
        (0x1D56C, 7),  # Mathematical Bold Fraktur
        (0x1D5A0, 2),  # Mathematical Sans-Serif
        (0x1D5D4, 7),  # Mathematical Sans-Serif Bold
        (0x1D608, 3),  # Mathematical Sans-Serif Italic
        (0x1D63C, 7),  # Mathematical Sans-Serif Bold Italic
        (0x1D670, 2),  # Mathematical Monospace
    ):
        if base <= cp < base + 26:
            return tf, chr(ord("A") + cp - base)
        if base + 26 <= cp < base + 52:
            return tf, chr(ord("a") + cp - base - 26)
    # Greek SMP blocks (5 blocks of 58 codepoints starting at U+1D6A8)
    for gbase in (0x1D6A8, 0x1D6E2, 0x1D71C, 0x1D756, 0x1D790):
        if gbase <= cp < gbase + 25:
            return 5, chr(0x0391 + cp - gbase)  # TF_UCGREEK
        if gbase + 26 <= cp < gbase + 51:
            return 4, chr(0x03B1 + cp - gbase - 26)  # TF_LCGREEK
    # Digit SMP blocks (Bold, Double-Struck, Sans, Sans Bold, Monospace)
    for dbase, tf in (
        (0x1D7CE, 7),
        (0x1D7D8, 7),
        (0x1D7E2, 8),
        (0x1D7EC, 7),
        (0x1D7F6, 8),
    ):
        if dbase <= cp < dbase + 10:
            return tf, chr(ord("0") + cp - dbase)
    return None, ch


def _encode_mtef_size_record(font_size_pt: float) -> bytes:
    """Encode MTEF v5 explicit point-size record (``SIZE 0x09 0x65 lo hi``)."""
    raw = max(128, min(2304, int(round(font_size_pt * 32.0))))
    return bytes([0x09, 0x65, raw & 0xFF, (raw >> 8) & 0xFF])


def _estimate_omml_emu(omml_el: etree._Element, font_size_pt: float) -> tuple[int, int]:
    """Estimate realistic ``(width_emu, height_emu)`` for an offline ``<v:shape>``."""
    pt = max(6.0, float(font_size_pt or 12.0))
    txt = "".join(omml_el.itertext()).strip()
    n_chars = max(1, len(txt))

    max_rows = 0
    max_row_chars = 0
    for mat in omml_el.iter(f"{{{M_NS}}}m"):
        mrs = mat.findall(f"{{{M_NS}}}mr")
        max_rows = max(max_rows, len(mrs))
        for mr in mrs:
            cells = mr.findall(f"{{{M_NS}}}e")
            row_len = sum(max(2, len("".join(c.itertext()).strip())) for c in cells) + max(0, len(cells) - 1) * 2
            max_row_chars = max(max_row_chars, row_len)
    for eqarr in omml_el.iter(f"{{{M_NS}}}eqArr"):
        es = eqarr.findall(f"{{{M_NS}}}e")
        max_rows = max(max_rows, len(es))
        for e in es:
            max_row_chars = max(max_row_chars, len("".join(e.itertext()).strip()))

    has_frac = omml_el.find(f".//{{{M_NS}}}f") is not None
    has_nary = omml_el.find(f".//{{{M_NS}}}nary") is not None

    if max_rows >= 2:
        eff_chars = max(4, max_row_chars + 6)
        h_pt = max_rows * pt * 1.3 + 4.0
    elif has_frac or has_nary:
        eff_chars = max(3, int(n_chars * 0.85) + 2)
        h_pt = pt * 2.15
    else:
        eff_chars = n_chars
        h_pt = pt * 1.35

    w_pt = min(430.0, max(pt * 0.85, eff_chars * pt * 0.58 + 4.0))
    return int(round(w_pt * 12700)), int(round(h_pt * 12700))


@contextmanager
def _enhanced_omml_converter(
    font_size: float | None = 12.0,
    *,
    omit_explicit_size: bool = False,
):
    """Temporarily enhance ``omml_converter`` with ECMA-376 matrices, stretchy
    fences, MTEF v5 ``EMBELL`` accents, Symbol 8-bit glyph codes, CJK TextFE,
    centered big-op limits, proportional shape dimensions, and configurable size."""
    mt = importlib.import_module("omml_converter.mtef")
    m2m = importlib.import_module("omml_converter.mathml_to_mtef")
    o2m = importlib.import_module("omml_converter.omml_to_mathml")
    ole_mod = importlib.import_module("omml_converter.ole")
    conv_mod = importlib.import_module("omml_converter.converter")

    orig_size_display = mt._size_display
    orig_subscript = mt.subscript
    orig_m2m_subscript = m2m.subscript
    orig_superscript = mt.superscript
    orig_m2m_superscript = m2m.superscript
    orig_subsuperscript = mt.subsuperscript
    orig_m2m_subsuperscript = m2m.subsuperscript
    orig_make_ole = ole_mod.make_ole
    orig_conv_make_ole = getattr(conv_mod, "make_ole", None)
    orig_make_ole_xml = conv_mod._make_ole_xml

    orig_o2m_m = o2m.OmmlConverter._handle_m
    orig_o2m_d = o2m.OmmlConverter._handle_d
    orig_o2m_r = o2m.OmmlConverter._handle_r
    orig_o2m_acc = o2m.OmmlConverter._handle_acc
    orig_o2m_bar = o2m.OmmlConverter._handle_bar
    orig_o2m_nary = o2m.OmmlConverter._handle_nary

    orig_enc_mtext = m2m.MathmlEncoder._enc_mtext
    orig_enc_mi = m2m.MathmlEncoder._enc_mi
    orig_enc_mn = m2m.MathmlEncoder._enc_mn
    orig_enc_mo = m2m.MathmlEncoder._enc_mo
    orig_enc_msubsup = m2m.MathmlEncoder._enc_msubsup
    orig_enc_munderover = m2m.MathmlEncoder._enc_munderover
    orig_enc_munder = m2m.MathmlEncoder._enc_munder
    orig_enc_mover = m2m.MathmlEncoder._enc_mover
    orig_enc_mtable = m2m.MathmlEncoder._enc_mtable
    orig_enc_mfenced = getattr(m2m.MathmlEncoder, "_enc_mfenced", None)

    def _mtef_char(tf: int, cp: int, *, embell: int | None = None) -> bytes:
        enc8: int | None = None
        if tf in (mt.TF_LCGREEK, mt.TF_UCGREEK):
            enc8 = _GREEK_ENC8.get(cp)
        elif tf == mt.TF_SYMBOL:
            enc8 = _SYMBOL_ENC8.get(cp)
        opts = (0x01 if embell is not None else 0x00) | (0x04 if enc8 is not None else 0x00)
        out = bytearray([0x02, opts, tf + 128, cp & 0xFF, (cp >> 8) & 0xFF])
        if enc8 is not None:
            out.append(enc8)
        if embell is not None:
            out.extend([0x06, 0x00, embell, 0x00])
        return bytes(out)

    def _expand_char(cp: int) -> bytes:
        return bytes([0x02, 0x00, _TF_EXPAND + 128, cp & 0xFF, (cp >> 8) & 0xFF])

    def _fixed_subscript(sub_bytes: bytes) -> bytes:
        return orig_subscript(sub_bytes) + mt.FULL

    def _fixed_superscript(sup_bytes: bytes) -> bytes:
        # MTEF v5 tmSUP (0x1C): slot 1 = NULL (subscript), slot 2 = superscript
        return (
            mt.FULL
            + mt._tmpl_header(0x1C)
            + mt.SUB
            + mt._line(null=True)
            + mt._line()
            + sup_bytes
            + mt.END
            + mt.END
            + mt.FULL
        )

    def _fixed_subsuperscript(sub_bytes: bytes, sup_bytes: bytes) -> bytes:
        return orig_subsuperscript(sub_bytes, sup_bytes) + mt.FULL

    def _custom_size_display() -> bytes:
        if omit_explicit_size:
            return b""
        if font_size is not None:
            return _encode_mtef_size_record(font_size)
        return orig_size_display()

    def _encode_single_char(ch: str, *, variant: str | None = None, upright: bool = False) -> bytes:
        cp = ord(ch)
        if ch in ("\u2061", "\u2062", "\u2063", "\u200b"):
            return b""
        if ch in (" ", "\u00a0"):
            return _mtef_char(mt.TF_TEXT, 0x20) if upright else b""
        if _is_cjk_char(ch):
            return _mtef_char(_TF_TEXT_FE, cp)
        if cp == 0x22A4:  # ⊤ transpose: crisp upright T (avoid missing-glyph diamond)
            return _mtef_char(mt.TF_FUNCTION, ord("T"))
        if cp > 0xFFFF or cp in _BMP_LETTERLIKE:
            tf_smp, bmp = _decode_smp_alphanum(ch)
            if tf_smp is not None:
                return _mtef_char(tf_smp, ord(bmp))
            return b""
        if cp in _GREEK_ENC8:
            tf_g = mt.TF_LCGREEK if (0x03B1 <= cp <= 0x03FF) else mt.TF_UCGREEK
            return _mtef_char(tf_g, cp)
        if cp in _SYMBOL_ENC8:
            return _mtef_char(mt.TF_SYMBOL, cp)
        if ch.isdigit():
            tf_d = mt.TF_VECTOR if variant in ("bold", "bold-italic") else mt.TF_NUMBER
            return _mtef_char(tf_d, cp)
        if ch in _UPRIGHT_PUNCT:
            return _mtef_char(mt.TF_FUNCTION, cp)
        if ("a" <= ch <= "z") or ("A" <= ch <= "Z"):
            if variant in ("bold", "bold-italic"):
                return _mtef_char(mt.TF_VECTOR, cp)
            if upright or variant == "normal":
                return _mtef_char(mt.TF_FUNCTION, cp)
            return _mtef_char(mt.TF_VARIABLE, cp)
        return _mtef_char(mt.TF_TEXT, cp)

    def _encode_mixed_text(text: str, *, variant: str | None = None, upright: bool = False) -> bytes:
        stripped = text.strip()
        if not upright and variant not in ("bold", "bold-italic") and stripped in _KNOWN_FUNCS:
            return b"".join(_mtef_char(mt.TF_FUNCTION, ord(ch)) for ch in stripped)
        out = bytearray()
        for ch in text:
            out.extend(_encode_single_char(ch, variant=variant, upright=upright))
        return bytes(out)

    # ── OmmlConverter patches (ECMA-376 matrices, stretchy delimiters, styles) ──

    def _patched_o2m_m(self, node):
        mtable = etree.Element(f"{{{_MML_NS}}}mtable")
        col_aligns: list[str] = []
        mpr = node.find(o2m._m("mPr"))
        if mpr is not None:
            mcs = mpr.find(o2m._m("mcs"))
            if mcs is not None:
                for mc in mcs.findall(o2m._m("mc")):
                    mcpr = mc.find(o2m._m("mcPr"))
                    cnt = int(o2m._m_val(mcpr, "count", "1") or 1) if mcpr is not None else 1
                    jc = o2m._m_val(mcpr, "mcJc", "center") if mcpr is not None else "center"
                    col_aligns.extend([jc] * max(1, cnt))
        if col_aligns:
            mtable.set("columnalign", " ".join(col_aligns))

        for mr in node.findall(o2m._m("mr")):
            mtr = etree.SubElement(mtable, f"{{{_MML_NS}}}mtr")
            e_nodes = mr.findall(o2m._m("e"))
            if not e_nodes:
                # Legacy fallback if <m:mc><m:e> structure is encountered
                e_nodes = [
                    e for mc in mr.findall(o2m._m("mc"))
                    for e in mc.findall(o2m._m("e"))
                ]
            for ci, e_node in enumerate(e_nodes):
                mtd = etree.SubElement(mtr, f"{{{_MML_NS}}}mtd")
                if ci < len(col_aligns):
                    mtd.set("columnalign", col_aligns[ci])
                inner = o2m._children_to_mrow(e_node, self._dispatch)
                for ch in list(inner):
                    mtd.append(ch)
        return mtable

    def _patched_o2m_d(self, node):
        dpr = node.find(o2m._m("dPr"))
        beg = "("
        end = ")"
        sep = ""
        if dpr is not None:
            beg_el = dpr.find(o2m._m("begChr"))
            if beg_el is not None:
                beg = beg_el.get(o2m._m("val"), "(")
            end_el = dpr.find(o2m._m("endChr"))
            if end_el is not None:
                end = end_el.get(o2m._m("val"), ")")
            sep_el = dpr.find(o2m._m("sepChr"))
            if sep_el is not None:
                sep = sep_el.get(o2m._m("val"), "")
        mf = etree.Element(f"{{{_MML_NS}}}mfenced")
        mf.set("open", beg)
        mf.set("close", end)
        mf.set("separators", sep)
        for e_node in node.findall(o2m._m("e")):
            inner = o2m._children_to_mrow(e_node, self._dispatch)
            mf.append(o2m._unwrap_mrow(inner))
        return mf

    def _patched_o2m_r(self, node):
        text = o2m._get_text(node)
        if not text:
            return None
        rpr = node.find(o2m._m("rPr"))
        sty = o2m._m_val(rpr, "sty") if rpr is not None else None
        if sty == "p":
            return o2m._text_el("mtext", text)
        el = o2m._text_el("mi", text)
        if sty == "b":
            el.set("mathvariant", "bold")
        elif sty == "bi":
            el.set("mathvariant", "bold-italic")
        return el

    def _patched_o2m_acc(self, node):
        accpr = node.find(o2m._m("accPr"))
        acc_char = o2m._m_val(accpr, "chr", "\u0302") if accpr is not None else "\u0302"
        e_node = node.find(o2m._m("e"))
        base = (
            o2m._children_to_mrow(e_node, self._dispatch)
            if e_node is not None
            else etree.Element(f"{{{_MML_NS}}}mrow")
        )
        mover = o2m._math_el("mover", o2m._unwrap_mrow(base), o2m._text_el("mo", acc_char))
        mover.set("accent", "true")
        return mover

    def _patched_o2m_bar(self, node):
        barpr = node.find(o2m._m("barPr"))
        pos = o2m._m_val(barpr, "pos", "top") if barpr is not None else "top"
        e_node = node.find(o2m._m("e"))
        base = (
            o2m._children_to_mrow(e_node, self._dispatch)
            if e_node is not None
            else etree.Element(f"{{{_MML_NS}}}mrow")
        )
        if pos == "bot":
            return o2m._math_el("munder", o2m._unwrap_mrow(base), o2m._text_el("mo", "_"))
        mover = o2m._math_el("mover", o2m._unwrap_mrow(base), o2m._text_el("mo", "\u00af"))
        mover.set("accent", "true")
        return mover

    def _patched_o2m_nary(self, node):
        npr = node.find(o2m._m("naryPr"))
        op_char = o2m._m_val(npr, "chr", "\u222b") if npr is not None else "\u222b"
        lim_loc = o2m._m_val(npr, "limLoc", "") if npr is not None else ""
        sub_node = node.find(o2m._m("sub"))
        sup_node = node.find(o2m._m("sup"))
        e_node = node.find(o2m._m("e"))
        op_el = o2m._text_el("mo", op_char)
        lo = o2m._children_to_mrow(sub_node, self._dispatch) if sub_node is not None else None
        hi = o2m._children_to_mrow(sup_node, self._dispatch) if sup_node is not None else None
        has_lo = lo is not None and len(lo) > 0
        has_hi = hi is not None and len(hi) > 0
        if has_lo and has_hi:
            op_with_limits = o2m._math_el("munderover", op_el, o2m._unwrap_mrow(lo), o2m._unwrap_mrow(hi))
        elif has_lo:
            op_with_limits = o2m._math_el("munder", op_el, o2m._unwrap_mrow(lo))
        elif has_hi:
            op_with_limits = o2m._math_el("mover", op_el, o2m._unwrap_mrow(hi))
        else:
            op_with_limits = op_el
        if lim_loc and op_with_limits is not op_el:
            op_with_limits.set("data-limloc", lim_loc)
        mrow = etree.Element(f"{{{_MML_NS}}}mrow")
        mrow.append(op_with_limits)
        if e_node is not None:
            base = o2m._children_to_mrow(e_node, self._dispatch)
            for ch in list(base):
                mrow.append(ch)
        return mrow

    # ── MathmlEncoder patches (MTEF v5 MATRIX, FENCE, EMBELL, BIGOP, Symbol enc8) ──

    def _bigop_template(
        op_txt: str,
        lower: bytes = b"",
        upper: bytes = b"",
        *,
        lim_loc: str = "",
    ) -> bytes | None:
        spec = _BIGOP_SELECTORS.get(op_txt)
        if spec is None:
            return None
        selector, op_cp, default_centered, base_var = spec
        centered = (lim_loc == "undOvr") if lim_loc else default_centered
        var = base_var
        if lower:
            var |= 0x10  # tvBO_LOWER
        if upper:
            var |= 0x20  # tvBO_UPPER
        if centered:
            var |= 0x40  # tvBO_SUM (centered limits above/below)
        body = mt._tmpl_header(selector, var, 0)
        body += mt._line(null=True)  # operand follows outside in parent line
        if lower:
            body += mt.SUB + mt._line() + lower + mt.END
        if upper:
            body += mt.SUB + mt._line() + upper + mt.END
        body += _SYM_SIZE + _mtef_char(mt.TF_SYMBOL, op_cp)
        body += mt.END
        body += mt.FULL
        return body

    def _patched_enc_mtext(self, node) -> bytes:
        text = node.text or ""
        if not text:
            return b""
        return _encode_mixed_text(text, upright=True)

    def _patched_enc_mi(self, node) -> bytes:
        text = (node.text or "").strip()
        if not text:
            return b""
        variant = (node.get("mathvariant") or "").strip().lower() or None
        return _encode_mixed_text(text, variant=variant)

    def _patched_enc_mn(self, node) -> bytes:
        text = (node.text or "").strip()
        if not text:
            return b""
        variant = (node.get("mathvariant") or "").strip().lower() or None
        return _encode_mixed_text(text, variant=variant)

    def _patched_enc_mo(self, node) -> bytes:
        text = (node.text or "").strip()
        if not text:
            return b""
        if text in m2m._OP_MAP:
            return _mtef_char(mt.TF_SYMBOL, m2m._OP_MAP[text])
        return _encode_mixed_text(text)

    def _patched_enc_sub_sup(self, node) -> bytes:
        children = list(node)
        if len(children) >= 3:
            op_txt = "".join(children[0].itertext()).strip()
            if op_txt in _BIGOP_SELECTORS:
                sub = self._dispatch(children[1])
                sup = self._dispatch(children[2])
                tmpl = _bigop_template(
                    op_txt, lower=sub, upper=sup, lim_loc=node.get("data-limloc", "")
                )
                if tmpl is not None:
                    return tmpl
        return orig_enc_msubsup(self, node)

    def _patched_enc_munder(self, node) -> bytes:
        children = list(node)
        if len(children) >= 2:
            op_txt = "".join(children[0].itertext()).strip()
            if op_txt in _BIGOP_SELECTORS:
                sub = self._dispatch(children[1])
                tmpl = _bigop_template(
                    op_txt, lower=sub, lim_loc=node.get("data-limloc", "")
                )
                if tmpl is not None:
                    return tmpl
            under_txt = "".join(children[1].itertext()).strip()
            if under_txt in _UNDERBAR_CHARS:
                base = self._dispatch(children[0])
                return mt._tmpl_header(0x0C, 0, 0) + mt._line() + base + mt.END + mt.END
        return orig_enc_munder(self, node)

    def _patched_enc_mover(self, node) -> bytes:
        children = list(node)
        if len(children) >= 2:
            op_txt = "".join(children[0].itertext()).strip()
            if op_txt in _BIGOP_SELECTORS:
                sup = self._dispatch(children[1])
                tmpl = _bigop_template(
                    op_txt, upper=sup, lim_loc=node.get("data-limloc", "")
                )
                if tmpl is not None:
                    return tmpl
            over_txt = "".join(children[1].itertext()).strip()
            emb = _ACCENT_EMBELL.get(over_txt)
            if emb is not None:
                base = self._dispatch(children[0])
                # Single plain CHAR (5B without enc8, or 6B with enc8): attach EMBELL directly
                if (
                    (len(base) == 5 and base[0] == 0x02 and base[1] == 0x00)
                    or (len(base) == 6 and base[0] == 0x02 and base[1] == 0x04)
                ):
                    out = bytearray(base)
                    out[1] |= 0x01  # mtefOPT_CHAR_EMBELL
                    out.extend([0x06, 0x00, emb, 0x00])
                    return bytes(out)
                if over_txt in _OVERBAR_CHARS:
                    return mt._tmpl_header(0x0D, 0, 0) + mt._line() + base + mt.END + mt.END
                return base
        return orig_enc_mover(self, node)

    def _patched_enc_mtable(self, node) -> bytes:
        rows = [tr for tr in node if local_name(tr) == "mtr"]
        if not rows:
            return b""
        grid: list[list[etree._Element]] = []
        left_votes = 0
        total_cells = 0
        table_aligns = (node.get("columnalign") or "").split()
        for tr in rows:
            tds = [td for td in tr if local_name(td) == "mtd"]
            grid.append(tds)
            for ci, td in enumerate(tds):
                ca = td.get("columnalign") or (table_aligns[ci] if ci < len(table_aligns) else "")
                if ca == "left":
                    left_votes += 1
                total_cells += 1
        n_rows = min(255, len(grid))
        n_cols = min(255, max((len(r) for r in grid), default=0))
        if n_rows == 0 or n_cols == 0:
            return b""
        h_just = 0 if (total_cells > 0 and left_votes * 2 >= total_cells) else 1
        row_parts = bytes((n_rows + 4) // 4)
        col_parts = bytes((n_cols + 4) // 4)
        out = bytearray([0x05, 0x00, 0x01, h_just, 0x01, n_rows, n_cols])
        out.extend(row_parts)
        out.extend(col_parts)
        for r_idx in range(n_rows):
            row = grid[r_idx]
            for c_idx in range(n_cols):
                cell = self._encode_children(row[c_idx]) if c_idx < len(row) else b""
                out.extend(mt._line() + cell + mt.END)
        out.extend(mt.END)
        return bytes(out)

    def _patched_enc_mfenced(self, node) -> bytes:
        open_ch = (node.get("open") if "open" in node.attrib else "(").strip()
        close_ch = (node.get("close") if "close" in node.attrib else ")").strip()
        sep_str = node.get("separators", "")
        kids = list(node)
        # Left-only brace around a matrix is a cases block -> left-align rows
        if open_ch == "{" and not close_ch and len(kids) == 1 and local_name(kids[0]) == "mtable":
            kids[0].set("columnalign", "left")
            for td in kids[0].iter(f"{{{_MML_NS}}}mtd"):
                td.set("columnalign", "left")
        inner = bytearray()
        for i, ch in enumerate(kids):
            if i > 0 and sep_str:
                sep_ch = sep_str[min(i - 1, len(sep_str) - 1)]
                inner.extend(_encode_single_char(sep_ch))
            inner.extend(self._dispatch(ch))
        inner_bytes = bytes(inner)

        pair = _FENCE_SPECS.get((open_ch, close_ch))
        if pair is not None:
            sel, l_cp, r_cp = pair
            return (
                mt._tmpl_header(sel, 0x03, 0)
                + mt._line()
                + inner_bytes
                + mt.END
                + _expand_char(l_cp)
                + _expand_char(r_cp)
                + mt.END
            )
        if open_ch and not close_ch and open_ch in _LEFT_ONLY_FENCES:
            sel, l_cp = _LEFT_ONLY_FENCES[open_ch]
            return (
                mt._tmpl_header(sel, 0x01, 0)
                + mt._line()
                + inner_bytes
                + mt.END
                + _expand_char(l_cp)
                + mt.END
            )
        if close_ch and not open_ch and close_ch in _RIGHT_ONLY_FENCES:
            sel, r_cp = _RIGHT_ONLY_FENCES[close_ch]
            return (
                mt._tmpl_header(sel, 0x02, 0)
                + mt._line()
                + inner_bytes
                + mt.END
                + _expand_char(r_cp)
                + mt.END
            )
        return (
            (_encode_mixed_text(open_ch) if open_ch else b"")
            + inner_bytes
            + (_encode_mixed_text(close_ch) if close_ch else b"")
        )

    def _patched_make_ole_xml(
        rel_id: str,
        shape_id: str,
        obj_id: str,
        width_emu: int,
        height_emu: int,
        omml_fallback: etree._Element,
    ):
        est_w, est_h = _estimate_omml_emu(omml_fallback, font_size or 12.0)
        return orig_make_ole_xml(rel_id, shape_id, obj_id, est_w, est_h, omml_fallback)

    mt._size_display = _custom_size_display
    mt.subscript = _fixed_subscript
    m2m.subscript = _fixed_subscript
    mt.superscript = _fixed_superscript
    m2m.superscript = _fixed_superscript
    mt.subsuperscript = _fixed_subsuperscript
    m2m.subsuperscript = _fixed_subsuperscript
    ole_mod.make_ole = mt_prefs.make_dsmt4_ole
    if orig_conv_make_ole is not None:
        conv_mod.make_ole = mt_prefs.make_dsmt4_ole
    conv_mod._make_ole_xml = _patched_make_ole_xml

    o2m.OmmlConverter._handle_m = _patched_o2m_m
    o2m.OmmlConverter._handle_d = _patched_o2m_d
    o2m.OmmlConverter._handle_r = _patched_o2m_r
    o2m.OmmlConverter._handle_acc = _patched_o2m_acc
    o2m.OmmlConverter._handle_bar = _patched_o2m_bar
    o2m.OmmlConverter._handle_nary = _patched_o2m_nary

    m2m.MathmlEncoder._enc_mtext = _patched_enc_mtext
    m2m.MathmlEncoder._enc_mi = _patched_enc_mi
    m2m.MathmlEncoder._enc_mn = _patched_enc_mn
    m2m.MathmlEncoder._enc_mo = _patched_enc_mo
    m2m.MathmlEncoder._enc_msubsup = _patched_enc_sub_sup
    m2m.MathmlEncoder._enc_munderover = _patched_enc_sub_sup
    m2m.MathmlEncoder._enc_munder = _patched_enc_munder
    m2m.MathmlEncoder._enc_mover = _patched_enc_mover
    m2m.MathmlEncoder._enc_mtable = _patched_enc_mtable
    m2m.MathmlEncoder._enc_mfenced = _patched_enc_mfenced
    try:
        yield
    finally:
        mt._size_display = orig_size_display
        mt.subscript = orig_subscript
        m2m.subscript = orig_m2m_subscript
        mt.superscript = orig_superscript
        m2m.superscript = orig_m2m_superscript
        mt.subsuperscript = orig_subsuperscript
        m2m.subsuperscript = orig_m2m_subsuperscript
        ole_mod.make_ole = orig_make_ole
        if orig_conv_make_ole is not None:
            conv_mod.make_ole = orig_conv_make_ole
        conv_mod._make_ole_xml = orig_make_ole_xml

        o2m.OmmlConverter._handle_m = orig_o2m_m
        o2m.OmmlConverter._handle_d = orig_o2m_d
        o2m.OmmlConverter._handle_r = orig_o2m_r
        o2m.OmmlConverter._handle_acc = orig_o2m_acc
        o2m.OmmlConverter._handle_bar = orig_o2m_bar
        o2m.OmmlConverter._handle_nary = orig_o2m_nary

        m2m.MathmlEncoder._enc_mtext = orig_enc_mtext
        m2m.MathmlEncoder._enc_mi = orig_enc_mi
        m2m.MathmlEncoder._enc_mn = orig_enc_mn
        m2m.MathmlEncoder._enc_mo = orig_enc_mo
        m2m.MathmlEncoder._enc_msubsup = orig_enc_msubsup
        m2m.MathmlEncoder._enc_munderover = orig_enc_munderover
        m2m.MathmlEncoder._enc_munder = orig_enc_munder
        m2m.MathmlEncoder._enc_mover = orig_enc_mover
        m2m.MathmlEncoder._enc_mtable = orig_enc_mtable
        if orig_enc_mfenced is not None:
            m2m.MathmlEncoder._enc_mfenced = orig_enc_mfenced
        elif hasattr(m2m.MathmlEncoder, "_enc_mfenced"):
            delattr(m2m.MathmlEncoder, "_enc_mfenced")


def _stash_fallbacks(docx: str) -> dict[str, list[bytes]]:
    """Temporarily detach children of existing ``mc:Fallback`` elements."""
    items = read_docx_items(docx)
    root = etree.fromstring(items["word/document.xml"])
    stashed: dict[str, list[bytes]] = {}
    for el in root.iter():
        if local_name(el) == "Fallback" and len(el):
            key = str(len(stashed))
            stashed[key] = [etree.tostring(ch) for ch in list(el)]
            for ch in list(el):
                el.remove(ch)
            el.set(_STASH_ATTR, key)
    if stashed:
        items["word/document.xml"] = etree.tostring(
            root, xml_declaration=True, encoding="UTF-8", standalone=True
        )
        write_docx_atomic(docx, items)
    return stashed


def _restore_fallbacks(docx: str, stashed: dict[str, list[bytes]]) -> None:
    """Restore stashed ``mc:Fallback`` children after ``omml_converter`` runs."""
    if not stashed:
        return
    items = read_docx_items(docx)
    root = etree.fromstring(items["word/document.xml"])
    changed = False
    for el in root.iter():
        key = el.get(_STASH_ATTR)
        if key is not None and key in stashed:
            del el.attrib[_STASH_ATTR]
            for raw_child in stashed[key]:
                el.append(etree.fromstring(raw_child))
            changed = True
    if changed:
        items["word/document.xml"] = etree.tostring(
            root, xml_declaration=True, encoding="UTF-8", standalone=True
        )
        write_docx_atomic(docx, items)


def normalize_progid(docx: str, old: str = "Equation.DSMT6",
                     new: str = "Equation.DSMT4") -> int:
    items = read_docx_items(docx)
    xml = items["word/document.xml"].decode("utf-8")
    n = xml.count(old)
    if n:
        xml = xml.replace(old, new)
        items["word/document.xml"] = xml.encode("utf-8")
        write_docx_atomic(docx, items)
    return n


def offline_convert(
    docx: str,
    progid: str = "Equation.DSMT4",
    *,
    font_size: float | None = 12.0,
    omit_explicit_size: bool = False,
    omml_font_size: float | None = None,
) -> dict:
    step1 = fallback(docx, include_tables=True, font_size=omml_font_size)
    import omml_converter

    stashed = _stash_fallbacks(docx)
    try:
        with _enhanced_omml_converter(
            font_size=font_size,
            omit_explicit_size=omit_explicit_size,
        ):
            summary = omml_converter.convert(docx, docx)
    finally:
        _restore_fallbacks(docx, stashed)
    fixed = normalize_progid(docx, new=progid)
    return {
        "latex_to_omml_inline": step1["fallback_inline"],
        "latex_to_omml_display": step1["fallback_display"],
        "omml_found": summary.found,
        "omml_converted": summary.converted,
        "omml_skipped": summary.skipped,
        "progid_fixed": fixed,
        "progid": progid,
        "font_size_pt": None if omit_explicit_size else font_size,
    }


def main():
    ap = argparse.ArgumentParser(
        description="Offline LaTeX/OMML -> MathType OLE (no Word needed)")
    ap.add_argument("docx")
    ap.add_argument("--progid", default="Equation.DSMT4")
    ap.add_argument("--font-size", type=float, default=None,
                    help="equation full font size in pt (default: 12.0 for MTEF, inherit run size for OMML fallback)")
    args = ap.parse_args()
    mtef_sz = args.font_size if args.font_size is not None else 12.0
    print(json.dumps(
        offline_convert(
            args.docx,
            args.progid,
            font_size=mtef_sz,
            omml_font_size=args.font_size,
        ),
        ensure_ascii=False,
    ))


if __name__ == "__main__":
    main()
