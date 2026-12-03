"""Convert OMML equations inside a .docx into LaTeX text markers.

Word stores equations typed with its built-in editor as OMML (``m:oMath``).
MathType cannot consume OMML directly, but it can convert LaTeX.  This module
rewrites every OMML equation into a plain-text LaTeX marker (``$...$`` for
inline, ``\\[...\\]`` for display) inside a copy of the document.  The markers
are then converted to real MathType objects by ``convert.ps1`` (Word + the
MathType TeX toggle), so both OMML and pre-existing LaTeX text share one path.

OMML -> MathML : OMML2MML.XSL shipped with Microsoft Office
MathML -> LaTeX: a small built-in converter (no extra dependency)
"""

from __future__ import annotations

import os
import shutil
import tempfile
import zipfile

from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
MML_NS = "http://www.w3.org/1998/Math/MathML"

_MO = {
    "\u2212": "-", "\u00d7": r"\times", "\u00f7": r"\div",
    "\u2264": r"\le", "\u2265": r"\ge", "\u2260": r"\ne",
    "\u2211": r"\sum", "\u220f": r"\prod", "\u222b": r"\int",
    "\u221d": r"\propto", "\u00b1": r"\pm", "\u221e": r"\infty",
    "\u2192": r"\to", "\u2208": r"\in",
}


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


def _local(el) -> str:
    return etree.QName(el).localname


def mathml_to_latex(el) -> str:
    """Small MathML -> LaTeX converter covering the structures OMML emits."""
    tag = _local(el)
    kids = list(el)

    if tag in ("math", "mrow", "mpadded", "mstyle", "mphantom", "semantics"):
        return "".join(mathml_to_latex(c) for c in kids)

    if tag == "mi":
        text = (el.text or "").strip()
        if len(text) > 1 and text.isalpha():
            return r"\mathrm{%s}" % text
        return text

    if tag == "mn":
        return (el.text or "").strip()

    if tag == "mo":
        text = (el.text or "").strip()
        return _MO.get(text, text)

    if tag == "mtext":
        return r"\text{%s}" % (el.text or "").strip()

    if tag == "mspace":
        return " "

    if tag == "mfrac" and len(kids) == 2:
        return r"\frac{%s}{%s}" % (mathml_to_latex(kids[0]),
                                   mathml_to_latex(kids[1]))

    if tag == "msqrt":
        return r"\sqrt{%s}" % "".join(mathml_to_latex(c) for c in kids)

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
        base = mathml_to_latex(kids[0]).strip("{}")
        sub = mathml_to_latex(kids[1])
        sup = mathml_to_latex(kids[2])
        if base in (r"\sum", r"\int", r"\prod", r"\lim"):
            return base + "_{%s}^{%s}" % (sub, sup)
        return "{%s}_{%s}^{%s}" % (base, sub, sup)

    if tag in ("munder", "mover", "munderover"):
        kids = list(el)
        base = mathml_to_latex(kids[0]).strip("{}")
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
        return "".join(mathml_to_latex(c) for c in kids)

    return "".join(mathml_to_latex(c) for c in kids) or (el.text or "")


def omml_to_latex(element, transform) -> str:
    """Convert one ``m:oMath`` element to a LaTeX string."""
    node = etree.fromstring(etree.tostring(element))
    mathml = transform(node).getroot()
    return mathml_to_latex(mathml).strip()


def _is_display(element) -> bool:
    parent = element.getparent()
    return parent is not None and _local(parent) == "oMathPara"


def _text_run(text: str):
    r = etree.Element("{%s}r" % W_NS)
    t = etree.SubElement(r, "{%s}t" % W_NS)
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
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


def convert_docx(src: str, dst: str) -> dict:
    """Rewrite all OMML equations in ``src`` as LaTeX text, saving to ``dst``."""
    transform = etree.XSLT(etree.parse(find_omml2mml_xsl()))
    with zipfile.ZipFile(src) as zin:
        items = {n: zin.read(n) for n in zin.namelist()}

    root = etree.fromstring(items["word/document.xml"])
    equations = root.findall(".//{%s}oMath" % M_NS)
    n_inline = n_display = n_fail = 0
    unknown_all = set()
    for eq in equations:
        try:
            node = etree.fromstring(etree.tostring(eq))
            mathml = transform(node).getroot()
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

    tmp_dir = tempfile.mkdtemp(prefix="omml2tex_")
    try:
        tmp_path = os.path.join(tmp_dir, os.path.basename(dst))
        with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for name, data in items.items():
                zout.writestr(name, data)
        shutil.move(tmp_path, dst)
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)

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
