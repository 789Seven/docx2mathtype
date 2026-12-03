"""Fallback: turn remaining LaTeX text formulas into Word OMML equations.

When MathType conversion fails for a formula, the document still contains the
raw LaTeX text ``$...$`` / ``$$...$$`` / ``\\[...\\]``.  This script replaces
those leftovers with native Word equations (OMML) so the document at least
renders; it is a degraded fallback, not a MathType substitute.

Pipeline: latex2mathml -> MathML -> MML2OMML.XSL (Microsoft Office) -> oMath.

Usage:
    python -m docx2mathtype.fallback_omml document.docx [--json]

Limitations:
  * paragraphs are rebuilt from their text when needed, so character-level
    formatting inside such paragraphs may be lost;
  * equations inside table cells are left untouched.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import zipfile

from lxml import etree
from latex2mathml.converter import convert as latex2mathml

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"

EQ_RE = re.compile(r"\$\$(.+?)\$\$|\\\[(.+?)\\\]|\$(?!\$)([^$]+?)\$")


def find_mml2omml_xsl() -> str:
    env = os.environ.get("MML2OMML_XSL")
    if env and os.path.isfile(env):
        return env
    candidates = [
        r"C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL",
        r"C:\Program Files\Microsoft Office\root\Office15\MML2OMML.XSL",
        r"C:\Program Files (x86)\Microsoft Office\root\Office16\MML2OMML.XSL",
    ]
    for path in candidates:
        if os.path.isfile(path):
            return path
    raise FileNotFoundError(
        "MML2OMML.XSL not found; set the MML2OMML_XSL environment variable")


def latex_to_omml(latex: str, xsl) -> str:
    mml = latex2mathml(latex)
    result = xsl(etree.fromstring(mml.encode("utf-8")))
    return etree.tostring(result.getroot(), encoding="unicode")


class _Builder:
    def __init__(self, xsl, include_tables: bool = False):
        self.xsl = xsl
        self.include_tables = include_tables
        self.inline = 0
        self.display = 0
        self.rebuilt = 0

    def text_run(self, text: str):
        r = etree.Element("{%s}r" % W)
        t = etree.SubElement(r, "{%s}t" % W)
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t.text = text
        return r

    def build_paragraph(self, para) -> bool:
        anchor = para.getparent()
        if not self.include_tables:
            while anchor is not None:
                if anchor.tag == "{%s}tc" % W:
                    return False
                anchor = anchor.getparent()
        texts = para.findall(".//{%s}t" % W)
        if not texts:
            return False
        full = "".join(t.text or "" for t in texts)
        if "$" not in full and "\\[" not in full:
            return False
        matches = list(EQ_RE.finditer(full))
        if not matches:
            return False

        # remove existing runs, rebuild from plain text + OMML
        for child in list(para):
            if child.tag == "{%s}pPr" % W:
                continue
            para.remove(child)
        pos = 0
        for m in matches:
            before = full[pos:m.start()]
            if before:
                para.append(self.text_run(before))
            display = m.group(1) is not None or m.group(2) is not None
            tex = (m.group(1) or m.group(2) or m.group(3)).strip()
            try:
                omml = latex_to_omml(tex, self.xsl)
                eq = etree.fromstring(omml)
            except Exception:
                para.append(self.text_run(m.group(0)))
                pos = m.end()
                continue
            if display:
                wrapper = etree.Element("{%s}oMathPara" % M)
                wrapper.append(eq)
                para.append(wrapper)
                self.display += 1
            else:
                para.append(eq)
                self.inline += 1
            pos = m.end()
        tail = full[pos:]
        if tail:
            para.append(self.text_run(tail))
        self.rebuilt += 1
        return True


def fallback(docx: str, include_tables: bool = False) -> dict:
    xsl = etree.XSLT(etree.parse(find_mml2omml_xsl()))
    with zipfile.ZipFile(docx) as zin:
        items = {n: zin.read(n) for n in zin.namelist()}
    root = etree.fromstring(items["word/document.xml"])
    builder = _Builder(xsl, include_tables=include_tables)
    for para in root.findall(".//{%s}p" % W):
        builder.build_paragraph(para)
    items["word/document.xml"] = etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True)
    with zipfile.ZipFile(docx, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in items.items():
            zout.writestr(name, data)
    return {
        "fallback_inline": builder.inline,
        "fallback_display": builder.display,
        "paragraphs_rebuilt": builder.rebuilt,
    }


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("docx")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()
    report = fallback(args.docx)
    print(json.dumps(report, ensure_ascii=False))


if __name__ == "__main__":
    main()
