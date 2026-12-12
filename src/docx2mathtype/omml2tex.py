"""Convert OMML equations inside a .docx into LaTeX text markers.

Word stores equations typed with its built-in editor as OMML (``m:oMath``).
MathType cannot consume OMML directly, but it can convert LaTeX.  This module
rewrites every OMML equation into a plain-text LaTeX marker (``$...$`` for
inline, ``\\[...\\]`` for display) inside a copy of the document.  The markers
are then converted to real MathType objects by ``convert.ps1`` (Word + the
MathType TeX toggle), so both OMML and pre-existing LaTeX text share one path.

OMML -> MathML : OMML2MML.XSL shipped with Microsoft Office (or pure-Python
                 ``omml_converter.omml_to_mathml`` fallback when unavailable)
MathML -> LaTeX: a small built-in converter (no extra dependency)
"""

from __future__ import annotations

import os
import re

from lxml import etree

from .io_utils import M_NS, W_NS, XML_SPACE, read_docx_items, write_docx_atomic

_MO = {
    "\u2212": "-", "\u00d7": r"\times", "\u00f7": r"\div",
    "\u2264": r"\le", "\u2265": r"\ge", "\u2260": r"\ne",
    "\u2211": r"\sum", "\u220f": r"\prod", "\u222b": r"\int",
    "\u221d": r"\propto", "\u00b1": r"\pm", "\u2213": r"\mp",
    "\u221e": r"\infty",
    "\u2192": r"\to", "\u2190": r"\leftarrow", "\u2194": r"\leftrightarrow",
    "\u21d2": r"\Rightarrow", "\u21d0": r"\Leftarrow", "\u21d4": r"\Leftrightarrow",
    "\u2208": r"\in", "\u2209": r"\notin",
    "\u2202": r"\partial", "\u2207": r"\nabla",
    "\u2248": r"\approx", "\u2261": r"\equiv", "\u223c": r"\sim",
    "\u2243": r"\simeq", "\u2245": r"\cong",
    "\u2282": r"\subset", "\u2286": r"\subseteq",
    "\u2283": r"\supset", "\u2287": r"\supseteq",
    "\u222a": r"\cup", "\u2229": r"\cap",
    "\u2200": r"\forall", "\u2203": r"\exists", "\u2205": r"\emptyset",
    "\u22c5": r"\cdot", "\u00b7": r"\cdot",
    "\u22ef": r"\cdots", "\u2026": r"\ldots",
    "\u27e8": r"\langle", "\u27e9": r"\rangle",
    "\u22a5": r"\perp", "\u2225": r"\parallel",
    "\u2218": r"\circ", "\u2297": r"\otimes", "\u2295": r"\oplus",
    "\u2227": r"\land", "\u2228": r"\lor", "\u00ac": r"\neg",
    "{": r"\{", "}": r"\}",
    "\u2016": r"\|", "\u22a4": r"\top",
    "\u27f6": r"\longrightarrow", "\u27f5": r"\longleftarrow",
    "\u27f7": r"\longleftrightarrow", "\u27f9": r"\Longrightarrow",
    "\u27fa": r"\Longleftrightarrow",
    "\u2223": "|", "\u29f5": r"\setminus", "\u2216": r"\setminus",
    "\u2113": r"\ell", "\u22ee": r"\vdots", "\u22f1": r"\ddots",
    "~": r"\sim",
}

_SCRIPT_BMP = {
    "\u212c": "B", "\u2130": "E", "\u2131": "F", "\u210b": "H",
    "\u2110": "I", "\u2112": "L", "\u2133": "M", "\u211b": "R",
}
_SCRIPT_BMP_INV = {v: k for k, v in _SCRIPT_BMP.items()}
_DOUBLE_STRUCK_BMP = {
    "\u2102": "C", "\u210d": "H", "\u2115": "N", "\u2119": "P",
    "\u211a": "Q", "\u211d": "R", "\u2124": "Z",
}
_DOUBLE_STRUCK_BMP_INV = {v: k for k, v in _DOUBLE_STRUCK_BMP.items()}
_BOLD_GREEK_UPPER = (
    "A", "B", r"\Gamma", r"\Delta", "E", "Z", "H", r"\Theta",
    "I", "K", r"\Lambda", "M", "N", r"\Xi", "O", r"\Pi",
    "P", r"\Theta", r"\Sigma", "T", r"\Upsilon", r"\Phi", "X", r"\Psi", r"\Omega",
)
_BOLD_GREEK_LOWER = (
    r"\alpha", r"\beta", r"\gamma", r"\delta", r"\varepsilon", r"\zeta", r"\eta",
    r"\theta", r"\iota", r"\kappa", r"\lambda", r"\mu", r"\nu", r"\xi", "o",
    r"\pi", r"\rho", r"\varsigma", r"\sigma", r"\tau", r"\upsilon", r"\varphi",
    r"\chi", r"\psi", r"\omega",
)
_GREEK_VARIANTS = (
    r"\epsilon", r"\vartheta", r"\kappa", r"\phi", r"\varrho", r"\varpi",
)
_GREEK_VARIANT_CHARS = ("\u03f5", "\u03d1", "\u03f0", "\u03d5", "\u03f1", "\u03d6")
_GREEK_UPPER_CHARS = (
    "\u0391\u0392\u0393\u0394\u0395\u0396\u0397\u0398"
    "\u0399\u039a\u039b\u039c\u039d\u039e\u039f\u03a0"
    "\u03a1\u03f4\u03a3\u03a4\u03a5\u03a6\u03a7\u03a8\u03a9"
)


def _style_char_to_unicode(ch: str, scr: str, sty: str) -> str:
    """Convert an OMML styled char to its true Unicode Mathematical Alphanumeric
    codepoint so ``OMML2MML.XSL`` under ``libxslt`` does not corrupt it via
    UTF-16 surrogate-pair ``translate()``."""
    if scr == "script" and "A" <= ch <= "Z":
        return _SCRIPT_BMP_INV.get(ch, chr(0x1D49C + ord(ch) - ord("A")))
    if scr == "double-struck" and "A" <= ch <= "Z":
        return _DOUBLE_STRUCK_BMP_INV.get(ch, chr(0x1D538 + ord(ch) - ord("A")))
    if sty in ("b", "bi"):
        bold_it = (sty == "bi")
        if "A" <= ch <= "Z":
            return chr((0x1D468 if bold_it else 0x1D400) + ord(ch) - ord("A"))
        if "a" <= ch <= "z":
            return chr((0x1D482 if bold_it else 0x1D41A) + ord(ch) - ord("a"))
        if "0" <= ch <= "9":
            return chr(0x1D7CE + ord(ch) - ord("0"))
        if "\u03b1" <= ch <= "\u03c9":
            return chr((0x1D736 if bold_it else 0x1D6C2) + ord(ch) - 0x03B1)
        idx = _GREEK_UPPER_CHARS.find(ch)
        if idx >= 0:
            return chr((0x1D71C if bold_it else 0x1D6A8) + idx)
        if ch in _GREEK_VARIANT_CHARS:
            vidx = _GREEK_VARIANT_CHARS.index(ch)
            return chr((0x1D750 if bold_it else 0x1D6DC) + vidx)
    return ch


_STD_TEX_OPS = {
    "arg", "min", "max", "sin", "cos", "tan", "cot", "sec", "csc",
    "arcsin", "arccos", "arctan", "sinh", "cosh", "tanh",
    "log", "ln", "exp", "lim", "sup", "inf", "det", "dim",
    "ker", "gcd", "deg", "hom", "Pr",
}


def _preconvert_omml_styled_runs(node) -> None:
    """Work around Microsoft ``OMML2MML.XSL`` bugs under ``libxslt`` before XSLT:
    1. Pre-convert ``<m:sty>`` / ``<m:scr>`` styled runs into Unicode math
       alphanumerics so ``OMML2MML.XSL`` never runs its broken UTF-16
       ``translate()`` tables (which drop/garble bold letters).
    2. Flatten multi-``<m:e>`` ``<m:d>`` delimiters into a single ``<m:e>``
       with explicit separator runs so ``OMML2MML.XSL`` never replaces
       ``sepChr`` (``,``, ``−``, ``≤``, ``‖``, ``>``, ``+``) with ``|``.
    3. Mark bare standard operator runs (``min``, ``max``, ``sin``, ``log``,
       etc.) upright (``sty="p"``) so they do not split into italic letters.
    """
    m_r = f"{{{M_NS}}}r"
    m_rpr = f"{{{M_NS}}}rPr"
    m_sty = f"{{{M_NS}}}sty"
    m_scr = f"{{{M_NS}}}scr"
    m_val = f"{{{M_NS}}}val"
    m_t = f"{{{M_NS}}}t"
    m_d = f"{{{M_NS}}}d"
    m_dpr = f"{{{M_NS}}}dPr"
    m_sep = f"{{{M_NS}}}sepChr"
    m_e = f"{{{M_NS}}}e"

    # 1. Flatten multi-<m:e> delimiters bottom-up to preserve true sepChr
    for d in reversed(node.findall(f".//{m_d}")):
        es = [c for c in d if c.tag == m_e]
        if len(es) <= 1:
            continue
        dpr = d.find(m_dpr)
        sep_el = dpr.find(m_sep) if dpr is not None else None
        # ECMA-376 default sepChr is "|" when <m:sepChr> is omitted
        sep_ch = "|" if sep_el is None else (sep_el.get(m_val) or "")
        first_e = es[0]
        for extra_e in es[1:]:
            if sep_ch:
                sep_r = etree.Element(m_r)
                sep_t = etree.SubElement(sep_r, m_t)
                sep_t.set(XML_SPACE, "preserve")
                sep_t.text = sep_ch
                first_e.append(sep_r)
            for child in list(extra_e):
                first_e.append(child)
            d.remove(extra_e)
        if dpr is None:
            dpr = etree.Element(m_dpr)
            d.insert(0, dpr)
        if sep_el is None:
            sep_el = etree.SubElement(dpr, m_sep)
        sep_el.set(m_val, "")

    # 2 & 3. Pre-convert styled runs & preserve upright standard math operators
    bad_scrs = {"script", "double-struck", "fraktur", "sans-serif", "monospace"}
    for r in node.findall(f".//{m_r}"):
        rpr = r.find(m_rpr)
        sty_el = rpr.find(m_sty) if rpr is not None else None
        scr_el = rpr.find(m_scr) if rpr is not None else None
        sty = sty_el.get(m_val, "") if sty_el is not None else ""
        scr = scr_el.get(m_val, "") if scr_el is not None else ""
        if sty in ("b", "bi") or scr in bad_scrs:
            for t in r.findall(m_t):
                if t.text:
                    t.text = "".join(_style_char_to_unicode(c, scr, sty) for c in t.text)
            if sty_el is not None:
                rpr.remove(sty_el)
            if scr_el is not None:
                rpr.remove(scr_el)
            if rpr is not None and len(rpr) == 0:
                r.remove(rpr)
        elif not sty and not scr:
            t_els = r.findall(m_t)
            full_txt = "".join(t.text or "" for t in t_els).strip()
            if full_txt in _STD_TEX_OPS:
                if rpr is None:
                    rpr = etree.Element(m_rpr)
                    r.insert(0, rpr)
                etree.SubElement(rpr, m_sty, {m_val: "p"})


def _map_math_alphanum(ch: str) -> str | None:
    """Map Unicode Mathematical Alphanumeric Symbols (U+1D400..U+1D7FF + BMP) to LaTeX."""
    if ch in _SCRIPT_BMP:
        return rf"\mathcal{{{_SCRIPT_BMP[ch]}}}"
    if ch in _DOUBLE_STRUCK_BMP:
        return rf"\mathbb{{{_DOUBLE_STRUCK_BMP[ch]}}}"
    if ch == "\u210e":  # italic h
        return "h"
    cp = ord(ch)
    # Bold A-Z, a-z
    if 0x1D400 <= cp <= 0x1D419:
        return rf"\mathbf{{{chr(ord('A') + cp - 0x1D400)}}}"
    if 0x1D41A <= cp <= 0x1D433:
        return rf"\mathbf{{{chr(ord('a') + cp - 0x1D41A)}}}"
    # Italic A-Z, a-z
    if 0x1D434 <= cp <= 0x1D44D:
        return chr(ord("A") + cp - 0x1D434)
    if 0x1D44E <= cp <= 0x1D467:
        return chr(ord("a") + cp - 0x1D44E)
    # Bold Italic A-Z, a-z
    if 0x1D468 <= cp <= 0x1D481:
        return rf"\boldsymbol{{{chr(ord('A') + cp - 0x1D468)}}}"
    if 0x1D482 <= cp <= 0x1D49B:
        return rf"\boldsymbol{{{chr(ord('a') + cp - 0x1D482)}}}"
    # Script / Calligraphic A-Z, a-z (and bold script)
    if 0x1D49C <= cp <= 0x1D4B5:
        return rf"\mathcal{{{chr(ord('A') + cp - 0x1D49C)}}}"
    if 0x1D4D0 <= cp <= 0x1D4E9:
        return rf"\mathcal{{{chr(ord('A') + cp - 0x1D4D0)}}}"
    # Double-struck A-Z
    if 0x1D538 <= cp <= 0x1D551:
        return rf"\mathbb{{{chr(ord('A') + cp - 0x1D538)}}}"
    # Bold digits 0-9
    if 0x1D7CE <= cp <= 0x1D7D7:
        return rf"\mathbf{{{chr(ord('0') + cp - 0x1D7CE)}}}"
    # Bold / Bold-Italic / Italic uppercase Greek
    if 0x1D6A8 <= cp <= 0x1D6C0:
        return rf"\boldsymbol{{{_BOLD_GREEK_UPPER[cp - 0x1D6A8]}}}"
    if 0x1D71C <= cp <= 0x1D734:
        return rf"\boldsymbol{{{_BOLD_GREEK_UPPER[cp - 0x1D71C]}}}"
    if 0x1D6E2 <= cp <= 0x1D6FA:
        return _BOLD_GREEK_UPPER[cp - 0x1D6E2]
    # Bold lowercase Greek (upright bold 1D6C2..1D6DA, bold italic 1D736..1D74E)
    if 0x1D6C2 <= cp <= 0x1D6DA:
        return rf"\boldsymbol{{{_BOLD_GREEK_LOWER[cp - 0x1D6C2]}}}"
    if 0x1D736 <= cp <= 0x1D74E:
        return rf"\boldsymbol{{{_BOLD_GREEK_LOWER[cp - 0x1D736]}}}"
    # Italic lowercase Greek (1D6FC..1D714)
    if 0x1D6FC <= cp <= 0x1D714:
        return _BOLD_GREEK_LOWER[cp - 0x1D6FC]
    # Bold / Bold-Italic / Italic Greek variant symbols (epsilon, vartheta, kappa, phi, varrho, varpi)
    if 0x1D6DC <= cp <= 0x1D6E1:
        return rf"\boldsymbol{{{_GREEK_VARIANTS[cp - 0x1D6DC]}}}"
    if 0x1D750 <= cp <= 0x1D755:
        return rf"\boldsymbol{{{_GREEK_VARIANTS[cp - 0x1D750]}}}"
    if 0x1D716 <= cp <= 0x1D71B:
        return _GREEK_VARIANTS[cp - 0x1D716]
    return None

_GREEK = {
    "\u03b1": r"\alpha", "\u03b2": r"\beta", "\u03b3": r"\gamma",
    "\u03b4": r"\delta", "\u03b5": r"\varepsilon", "\u03f5": r"\epsilon",
    "\u03b6": r"\zeta", "\u03b7": r"\eta", "\u03b8": r"\theta",
    "\u03d1": r"\vartheta", "\u03b9": r"\iota", "\u03ba": r"\kappa",
    "\u03bb": r"\lambda", "\u03bc": r"\mu", "\u03bd": r"\nu",
    "\u03be": r"\xi", "\u03c0": r"\pi", "\u03d6": r"\varpi",
    "\u03c1": r"\rho", "\u03f1": r"\varrho", "\u03c3": r"\sigma",
    "\u03c2": r"\varsigma", "\u03c4": r"\tau", "\u03c5": r"\upsilon",
    "\u03c6": r"\varphi", "\u03d5": r"\phi", "\u03c7": r"\chi",
    "\u03c8": r"\psi", "\u03c9": r"\omega",
    "\u0393": r"\Gamma", "\u0394": r"\Delta", "\u0398": r"\Theta",
    "\u039b": r"\Lambda", "\u039e": r"\Xi", "\u03a0": r"\Pi",
    "\u03a3": r"\Sigma", "\u03a5": r"\Upsilon", "\u03a6": r"\Phi",
    "\u03a8": r"\Psi", "\u03a9": r"\Omega",
}

_ACCENTS_OVER = {
    "^": "hat", "\u02c6": "hat", "\u0302": "hat",
    "~": "tilde", "\u02dc": "tilde", "\u0303": "tilde",
    "\u02d9": "dot", "\u0307": "dot",
    "\u00a8": "ddot", "\u0308": "ddot",
    "\u2192": "vec", "\u20d7": "vec", r"\to": "vec",
}
_BAR_OVER = {"\u00af", "\u02c9", "\u0304", "_"}
_BAR_UNDER = {"_", "\u00af", "\u0332"}


def find_omml2mml_xsl() -> str:
    env = os.environ.get("OMML2MML_XSL")
    if env and os.path.isfile(env):
        return env
    candidates = [
        r"C:\Program Files\Microsoft Office\root\Office16\OMML2MML.XSL",
        r"C:\Program Files\Microsoft Office\root\Office15\OMML2MML.XSL",
        r"C:\Program Files (x86)\Microsoft Office\root\Office16\OMML2MML.XSL",
    ]
    for path in candidates:
        if os.path.isfile(path):
            return path
    raise FileNotFoundError(
        "OMML2MML.XSL not found; set the OMML2MML_XSL environment variable"
    )


def _load_omml_to_mathml():
    try:
        xslt = etree.XSLT(etree.parse(find_omml2mml_xsl()))

        def _xsl_convert(eq):
            node = etree.fromstring(etree.tostring(eq))
            _preconvert_omml_styled_runs(node)
            return xslt(node).getroot()

        return _xsl_convert
    except FileNotFoundError:
        from omml_converter.omml_to_mathml import omml_to_mathml

        def _py_convert(eq):
            node = etree.fromstring(etree.tostring(eq))
            _preconvert_omml_styled_runs(node)
            return omml_to_mathml(node)

        return _py_convert


def _local(el) -> str:
    return etree.QName(el).localname


def _map_token(text: str) -> str:
    if not text:
        return ""
    if text in _GREEK:
        return _GREEK[text]
    if text in _MO:
        return _MO[text]
    if len(text) == 1:
        ma = _map_math_alphanum(text)
        if ma is not None:
            return ma
        return text
    if any(ord(c) >= 0x80 or c in "{}" for c in text):
        parts = []
        for ch in text:
            if ch in _GREEK:
                parts.append(_GREEK[ch])
            elif ch in _MO:
                parts.append(_MO[ch])
            else:
                ma = _map_math_alphanum(ch)
                parts.append(ma if ma is not None else ch)
        return _join_latex(parts)
    return text


_CTRL_WORD_RE = re.compile(r"\\[A-Za-z]+$")


def _join_latex(parts: list[str]) -> str:
    """Join LaTeX fragments, inserting a space when a control word would swallow
    the following letter (``a\\timesb`` -> ``a\\times b``)."""
    out = ""
    for part in parts:
        if out and part and _CTRL_WORD_RE.search(out) and part[0].isalpha():
            out += " "
        out += part
    return out


def _unwrap_outer_braces(s: str) -> str:
    if len(s) >= 2 and s[0] == "{" and s[-1] == "}":
        depth = 0
        for idx, ch in enumerate(s):
            if ch == "{":
                depth += 1
            elif ch == "}":
                depth -= 1
                if depth == 0 and idx < len(s) - 1:
                    return s
        if depth == 0:
            return s[1:-1]
    return s


def _is_normal_ascii_mi(el) -> str | None:
    """Return single ASCII letter if ``el`` is ``<mi mathvariant='normal'>x</mi>``."""
    if _local(el) != "mi":
        return None
    if (el.get("mathvariant") or "").strip().lower() != "normal":
        return None
    t = (el.text or "").strip()
    if len(t) == 1 and t.isascii() and t.isalpha():
        return t
    return None


def _render_seq(kids: list) -> str:
    """Render a sequence of MathML children, collapsing consecutive upright
    ``<mi mathvariant='normal'>`` ASCII letters emitted by ``OMML2MML.XSL``
    (e.g. ``a``+``r``+``g``) back into ``\\mathrm{arg}``."""
    parts: list[str] = []
    i = 0
    n = len(kids)
    while i < n:
        ch = _is_normal_ascii_mi(kids[i])
        if ch is not None:
            buf = [ch]
            j = i + 1
            while j < n:
                ch2 = _is_normal_ascii_mi(kids[j])
                if ch2 is None:
                    break
                buf.append(ch2)
                j += 1
            if len(buf) >= 2:
                word = "".join(buf)
                if word in _STD_TEX_OPS:
                    parts.append(f"\\{word}")
                else:
                    parts.append(r"\mathrm{%s}" % word)
                i = j
                continue
        parts.append(mathml_to_latex(kids[i]))
        i += 1
    return _join_latex(parts)


def mathml_to_latex(el) -> str:
    """Small MathML -> LaTeX converter covering the structures OMML emits."""
    tag = _local(el)
    kids = list(el)

    if tag in ("math", "mrow", "mpadded", "mstyle", "mphantom", "semantics"):
        return _render_seq(kids)

    if tag == "mi":
        text = (el.text or "").strip()
        if not text:
            return ""
        variant = (el.get("mathvariant") or "").strip().lower()
        if text in _GREEK:
            g = _GREEK[text]
            if variant in ("bold", "bold-italic"):
                return rf"\boldsymbol{{{g}}}"
            return g
        if text in _MO:
            return _MO[text]
        mapped = _map_token(text)
        if mapped != text:
            return mapped
        if variant in ("bold", "bold-italic"):
            return rf"\mathbf{{{text}}}"
        if variant == "script":
            return rf"\mathcal{{{text}}}"
        if variant == "double-struck":
            return rf"\mathbb{{{text}}}"
        if len(text) > 1 and text.isascii() and text.isalpha():
            return r"\mathrm{%s}" % text
        return text

    if tag == "mn":
        return _map_token((el.text or "").strip())

    if tag == "mo":
        text = (el.text or "").strip()
        if text == "\u2061":  # invisible function application
            return " "
        return _map_token(text)

    if tag == "mtext":
        return r"\text{%s}" % (el.text or "").strip()

    if tag == "mspace":
        return " "

    if tag == "mfrac" and len(kids) == 2:
        return r"\frac{%s}{%s}" % (mathml_to_latex(kids[0]),
                                   mathml_to_latex(kids[1]))

    if tag == "msqrt":
        return r"\sqrt{%s}" % _render_seq(kids)

    if tag == "mroot" and len(kids) == 2:
        return r"\sqrt[%s]{%s}" % (mathml_to_latex(kids[1]),
                                   mathml_to_latex(kids[0]))

    if tag == "msup" and len(kids) == 2:
        return "{%s}^{%s}" % (mathml_to_latex(kids[0]),
                              mathml_to_latex(kids[1]))

    if tag == "msub" and len(kids) == 2:
        return "{%s}_{%s}" % (mathml_to_latex(kids[0]),
                              mathml_to_latex(kids[1]))

    if tag == "msubsup" and len(kids) == 3:
        base = _unwrap_outer_braces(mathml_to_latex(kids[0]))
        sub = mathml_to_latex(kids[1])
        sup = mathml_to_latex(kids[2])
        if base in (r"\sum", r"\int", r"\prod", r"\lim"):
            return base + "_{%s}^{%s}" % (sub, sup)
        return "{%s}_{%s}^{%s}" % (base, sub, sup)

    if tag in ("munder", "mover", "munderover"):
        base_raw = mathml_to_latex(kids[0])
        base = _unwrap_outer_braces(base_raw)
        if tag == "mover" and len(kids) == 2:
            over_raw = (kids[1].text or "").strip() or mathml_to_latex(kids[1]).strip()
            if over_raw in _ACCENTS_OVER:
                return r"\%s{%s}" % (_ACCENTS_OVER[over_raw], base)
            if over_raw in _BAR_OVER:
                cmd = "bar" if len(base) <= 1 or base.startswith("\\") else "overline"
                return r"\%s{%s}" % (cmd, base)
            over_tex = mathml_to_latex(kids[1]).strip()
            if base in (r"\sum", r"\int", r"\prod", r"\lim"):
                return f"{base}^{{{over_tex}}}"
            return r"\overset{%s}{%s}" % (over_tex, base)
        if tag == "munder" and len(kids) == 2:
            under_raw = (kids[1].text or "").strip() or mathml_to_latex(kids[1]).strip()
            if under_raw in _BAR_UNDER:
                return r"\underline{%s}" % base
            under_tex = mathml_to_latex(kids[1]).strip()
            if base in (r"\sum", r"\int", r"\prod", r"\lim"):
                return f"{base}_{{{under_tex}}}"
            return r"\underset{%s}{%s}" % (under_tex, base)

        sub = mathml_to_latex(kids[1]) if len(kids) >= 2 else ""
        sup = mathml_to_latex(kids[2]) if len(kids) >= 3 else ""
        parts = ""
        if tag in ("munder", "munderover") and sub:
            parts += "_{%s}" % sub
        if tag in ("mover", "munderover") and sup:
            parts += "^{%s}" % sup
        if base in (r"\sum", r"\int", r"\prod", r"\lim"):
            return base + parts
        return "{%s}%s" % (base, parts)

    if tag == "mfenced":
        open_ch = el.get("open", "(")
        close_ch = el.get("close", ")")
        open_tex = _MO.get(open_ch, open_ch) if open_ch else "."
        close_tex = _MO.get(close_ch, close_ch) if close_ch else "."
        body = ",".join(mathml_to_latex(c) for c in kids)
        return r"\left%s%s\right%s" % (open_tex, body, close_tex)

    if tag == "mtable":
        rows = []
        for tr in kids:
            cells = [mathml_to_latex(td) for td in list(tr)]
            rows.append(" & ".join(cells))
        return r"\begin{matrix}%s\end{matrix}" % r" \\ ".join(rows)

    if tag in ("mtr", "mtd"):
        return _render_seq(kids)

    return _render_seq(kids) or (el.text or "")


def omml_to_latex(element, transform) -> str:
    """Convert one ``m:oMath`` element to a LaTeX string."""
    node = etree.fromstring(etree.tostring(element))
    _preconvert_omml_styled_runs(node)
    mathml = transform(node).getroot()
    return mathml_to_latex(mathml).strip()


def _is_display(element) -> bool:
    parent = element.getparent()
    return parent is not None and _local(parent) == "oMathPara"


def _text_run(text: str):
    r = etree.Element(f"{{{W_NS}}}r")
    t = etree.SubElement(r, f"{{{W_NS}}}t")
    t.set(XML_SPACE, "preserve")
    t.text = text
    return r


KNOWN_TAGS = {
    "math", "mrow", "mpadded", "mstyle", "mphantom", "semantics",
    "mi", "mn", "mo", "mtext", "mspace",
    "mfrac", "msqrt", "mroot", "msup", "msub", "msubsup",
    "munder", "mover", "munderover", "mfenced", "mtable", "mtr", "mtd",
}


def collect_unknown_tags(root) -> list[str]:
    """MathML elements the converter does not handle explicitly."""
    unknown = set()
    for el in root.iter():
        name = etree.QName(el).localname
        if name not in KNOWN_TAGS:
            unknown.add(name)
    return sorted(unknown)


def _in_fallback(el) -> bool:
    parent = el.getparent()
    while parent is not None:
        if _local(parent) == "Fallback":
            return True
        parent = parent.getparent()
    return False


def convert_docx(src: str, dst: str) -> dict:
    """Rewrite all OMML equations in ``src`` as LaTeX text, saving to ``dst``."""
    to_mathml = _load_omml_to_mathml()
    items = read_docx_items(src)

    root = etree.fromstring(items["word/document.xml"])
    equations = [eq for eq in root.findall(f".//{{{M_NS}}}oMath") if not _in_fallback(eq)]
    n_inline = n_display = n_fail = 0
    unknown_all = set()
    for eq in equations:
        try:
            node = etree.fromstring(etree.tostring(eq))
            mathml = to_mathml(node)
            unknown_all.update(collect_unknown_tags(mathml))
            latex = mathml_to_latex(mathml).strip()
        except Exception:
            n_fail += 1
            continue
        if not latex:
            n_fail += 1
            continue
        display = _is_display(eq)
        marker = "\\[%s\\]" % latex if display else "$%s$" % latex
        target = eq.getparent() if display else eq
        parent = target.getparent()
        if parent is None:
            n_fail += 1
            continue
        parent.replace(target, _text_run(marker))
        n_display += int(display)
        n_inline += int(not display)

    items["word/document.xml"] = etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True)
    write_docx_atomic(dst, items)

    return {
        "omml_total": len(equations),
        "converted_inline": n_inline,
        "converted_display": n_display,
        "failed": n_fail,
        "unknown_tags": sorted(unknown_all),
    }


def main():
    import argparse
    import json

    ap = argparse.ArgumentParser(
        description="Rewrite OMML equations in a docx as LaTeX text")
    ap.add_argument("input_docx")
    ap.add_argument("output_docx")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()
    report = convert_docx(args.input_docx, args.output_docx)
    print(json.dumps(report, ensure_ascii=False))


if __name__ == "__main__":
    main()
