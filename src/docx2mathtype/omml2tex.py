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
}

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
        return lambda eq: xslt(etree.fromstring(etree.tostring(eq))).getroot()
    except FileNotFoundError:
        from omml_converter.omml_to_mathml import omml_to_mathml
        return omml_to_mathml


def _local(el) -> str:
    return etree.QName(el).localname


def _map_token(text: str) -> str:
    if text in _GREEK:
        return _GREEK[text]
    if text in _MO:
        return _MO[text]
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


def mathml_to_latex(el) -> str:
    """Small MathML -> LaTeX converter covering the structures OMML emits."""
    tag = _local(el)
    kids = list(el)

    if tag in ("math", "mrow", "mpadded", "mstyle", "mphantom", "semantics"):
        return _join_latex([mathml_to_latex(c) for c in kids])

    if tag == "mi":
        text = (el.text or "").strip()
        if text in _GREEK:
            return _GREEK[text]
        if len(text) > 1 and text.isalpha():
            return r"\mathrm{%s}" % text
        return text

    if tag == "mn":
        return (el.text or "").strip()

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
        return r"\sqrt{%s}" % _join_latex([mathml_to_latex(c) for c in kids])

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
        body = ",".join(mathml_to_latex(c) for c in kids)
        return r"\left%s%s\right%s" % (open_ch, body, close_ch)

    if tag == "mtable":
        rows = []
        for tr in kids:
            cells = [mathml_to_latex(td) for td in list(tr)]
            rows.append(" & ".join(cells))
        return r"\begin{matrix}%s\end{matrix}" % r" \\ ".join(rows)

    if tag in ("mtr", "mtd"):
        return _join_latex([mathml_to_latex(c) for c in kids])

    return _join_latex([mathml_to_latex(c) for c in kids]) or (el.text or "")


def omml_to_latex(element, transform) -> str:
    """Convert one ``m:oMath`` element to a LaTeX string."""
    node = etree.fromstring(etree.tostring(element))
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
