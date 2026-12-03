"""Create examples/sample.docx with mixed equation sources.

Contains:
  * LaTeX text inline equation  $E = mc^2$
  * LaTeX text display equation $$ ... $$  (with original number "(1)")
  * Word OMML inline equation  a/b
  * Word OMML display equation  sum k
  * plain text paragraphs

The sample is used to verify the Word-based conversion pipeline:
OMML -> LaTeX text -> MathType, while text LaTeX goes straight to MathType.
"""

from __future__ import annotations

import os

from docx import Document
from docx.shared import Pt
from lxml import etree
from latex2mathml.converter import convert as latex2mathml

OFFICE_XSL = r"C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL"


def omml_from_latex(latex: str):
    mml = latex2mathml(latex)
    xsl = etree.XSLT(etree.parse(OFFICE_XSL))
    result = xsl(etree.fromstring(mml.encode("utf-8")))
    return result.getroot()


def main():
    base = os.path.dirname(os.path.abspath(__file__))
    out = os.path.join(base, "sample.docx")
    doc = Document()

    p = doc.add_paragraph()
    run = p.add_run("公式转换示例文档")
    run.bold = True
    run.font.size = Pt(14)

    p = doc.add_paragraph("文本行内公式：$E = mc^2$ 与质能关系 $p = E/c$。")

    p = doc.add_paragraph("Word 自带公式行内示例：")
    p._p.append(omml_from_latex(r"\frac{a}{b}"))
    p.add_run("，其右侧为说明文字。")

    p = doc.add_paragraph()
    p.alignment = 1  # center
    p.add_run("$$\\int_{0}^{1} x^{2}\\,\\mathrm{d}x = \\frac{1}{3}$$")
    p.add_run("\t(1)")

    p = doc.add_paragraph("Word 自带显示公式（原编号 (2)）：")
    p2 = doc.add_paragraph()
    p2.alignment = 1
    p2._p.append(omml_from_latex(r"\sum_{k=1}^{n} k = \frac{n(n+1)}{2}"))
    p2.add_run("\t(2)")

    doc.save(out)
    print("wrote", out)


if __name__ == "__main__":
    main()
