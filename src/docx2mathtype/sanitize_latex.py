"""Pre-sanitize LaTeX text in a docx before MathType conversion.

Operations:
  * ``\\begin{aligned}...\\end{aligned}`` -> ``matrix`` (MathType's TeX toggle
    cannot parse ``aligned``; alignment is lost but the formula renders);
  * full-width dollar signs -> ASCII ``$``;
  * ``\\text{中文}`` inside a formula -> the Chinese text is moved OUT of the
    formula (MathType mis-encodes CJK inside equations).  Example:
    ``$\\text{电压}=\\frac{U}{I}$`` -> ``电压 $=\\frac{U}{I}$``.  Formulas whose
    whole content is ``\\text{中文}`` are replaced by the plain text;
  * ``\\mid`` -> ``|`` inside formulas (MathType renders ``\\mid`` as a bar
    followed by an unbalanced space, e.g. ``P(A| B)``).

Usage:
    python -m docx2mathtype.sanitize_latex document.docx [--json]
"""

from __future__ import annotations

import argparse
import json
import re
import zipfile

from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

REPLACEMENTS = (
    (r"\begin{aligned}", r"\begin{matrix}"),
    (r"\end{aligned}", r"\end{matrix}"),
    ("\uff04", "$"),
    ("\uff3b", "["), ("\uff3d", "]"),
)

CJK_TEXT_RE = re.compile(r"\\text\{([^}]*[\u4e00-\u9fa5][^}]*)\}")
FORMULA_RE = re.compile(r"\$\$(.+?)\$\$|\\\[(.+?)\\\]|\$(?!\$)([^$]+?)\$")
MID_RE = re.compile(r"\\mid(?![A-Za-z])")


def _formula_parts(m):
    if m.group(1) is not None:
        return "$$", m.group(1), "$$", True
    if m.group(2) is not None:
        return "\\[", m.group(2), "\\]", True
    return "$", m.group(3), "$", False


def split_cjk_formulas(text: str) -> tuple[str, int]:
    """Move ``\\text{中文}`` out of formulas inside one text node.

    Display formulas are demoted to inline so the Chinese text and the
    remaining formula stay on one line (a display equation would occupy its
    own line and leave the text stranded above it).
    """
    n = 0

    def repl(m):
        nonlocal n
        open_, inner, close, display = _formula_parts(m)
        cjks = CJK_TEXT_RE.findall(inner)
        if not cjks:
            return m.group(0)
        cleaned = CJK_TEXT_RE.sub("", inner).strip()
        n += 1
        cjk_text = " ".join(c.strip() for c in cjks)
        if not cleaned:
            return cjk_text
        if display:
            return cjk_text + " $" + cleaned + "$"
        return cjk_text + " " + open_ + cleaned + close

    return FORMULA_RE.sub(repl, text), n


def normalize_mid(text: str) -> tuple[str, int]:
    """MathType renders ``\\mid`` as ``|`` plus an unbalanced trailing space.

    Replace it with a plain ``|`` inside formulas only (``\\|`` for norms and
    ``\\middle|`` are left alone because the regex requires a non-letter after
    ``\\mid``).
    """
    n = 0

    def repl(m):
        nonlocal n
        open_, inner, close, _display = _formula_parts(m)
        new_inner, k = MID_RE.subn("|", inner)
        if not k:
            return m.group(0)
        n += k
        return open_ + new_inner + close

    return FORMULA_RE.sub(repl, text), n


def sanitize(docx: str) -> dict:
    with zipfile.ZipFile(docx) as zin:
        items = {n: zin.read(n) for n in zin.namelist()}
    xml = items["word/document.xml"].decode("utf-8")

    counts = {}
    for old, new in REPLACEMENTS:
        n = xml.count(old)
        if n:
            xml = xml.replace(old, new)
            counts[old] = n

    root = etree.fromstring(xml.encode("utf-8"))
    cjk_moved = mid_replaced = 0
    for t in root.findall(".//{%s}t" % W):
        if not t.text:
            continue
        new_text, n_mid = normalize_mid(t.text)
        new_text, n_cjk = split_cjk_formulas(new_text)
        if n_mid or n_cjk:
            t.text = new_text
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            cjk_moved += n_cjk
            mid_replaced += n_mid

    items["word/document.xml"] = etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True)
    with zipfile.ZipFile(docx, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in items.items():
            zout.writestr(name, data)
    return {"replacements": counts, "cjk_out_of_formula": cjk_moved,
            "mid_normalized": mid_replaced,
            "total": sum(counts.values()) + cjk_moved + mid_replaced}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("docx")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()
    print(json.dumps(sanitize(args.docx), ensure_ascii=False))


if __name__ == "__main__":
    main()
