"""Create edge-case documents for the test matrix.

case_table.docx          text formula outside a table + one inside a cell
case_omath_display.docx  an OMML display equation wrapped in m:oMathPara
case_empty.docx          no equations at all
"""

import os

from docx import Document
from lxml import etree
from latex2mathml.converter import convert as latex2mathml

BASE = os.path.dirname(os.path.abspath(__file__))
OFFICE_XSL = r"C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def omml_from_latex(latex):
    mml = latex2mathml(latex)
    xsl = etree.XSLT(etree.parse(OFFICE_XSL))
    return xsl(etree.fromstring(mml.encode("utf-8"))).getroot()


def case_table():
    doc = Document()
    doc.add_paragraph("表格外公式 $a+b=c$。")
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "单元格"
    table.cell(0, 1).text = "内容"
    table.cell(1, 0).text = "公式"
    table.cell(1, 1).text = "$x^2$"
    doc.save(os.path.join(BASE, "case_table.docx"))


def case_omath_display():
    doc = Document()
    p = doc.add_paragraph("显示公式：")
    para = etree.Element("{%s}oMathPara" % M)
    para.append(omml_from_latex(r"\int_{0}^{1} x\,\mathrm{d}x = \frac{1}{2}"))
    p._p.append(para)
    doc.save(os.path.join(BASE, "case_omath_display.docx"))


def case_empty():
    doc = Document()
    doc.add_paragraph("这是一段没有任何公式的正文。")
    doc.save(os.path.join(BASE, "case_empty.docx"))


if __name__ == "__main__":
    case_table()
    case_omath_display()
    case_empty()
    print("cases written")
