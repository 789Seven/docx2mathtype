"""Unit tests for MathML -> LaTeX conversion and pure-Python OMML fallback."""

import os
import tempfile
import unittest
import zipfile
from unittest import mock

from lxml import etree

from docx2mathtype.omml2tex import convert_docx, mathml_to_latex

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def mml(body: str):
    xml = ('<math xmlns="http://www.w3.org/1998/Math/MathML">'
           + body + "</math>")
    return etree.fromstring(xml.encode("utf-8"))


class TestMathmlToLatex(unittest.TestCase):
    def test_fraction(self):
        el = mml("<mfrac><mi>a</mi><mi>b</mi></mfrac>")
        self.assertEqual(mathml_to_latex(el), r"\frac{a}{b}")

    def test_superscript(self):
        el = mml("<msup><mi>x</mi><mn>2</mn></msup>")
        self.assertEqual(mathml_to_latex(el), "{x}^{2}")

    def test_subscript(self):
        el = mml("<msub><mi>Q</mi><mrow><mi>a</mi></mrow></msub>")
        self.assertEqual(mathml_to_latex(el), "{Q}_{a}")

    def test_sum_with_limits(self):
        el = mml("<msubsup><mo>\u2211</mo><mrow><mi>k</mi><mo>=</mo><mn>1</mn></mrow>"
                 "<mi>n</mi></msubsup>")
        self.assertEqual(mathml_to_latex(el), r"\sum_{k=1}^{n}")

    def test_sqrt(self):
        el = mml("<msqrt><mi>x</mi></msqrt>")
        self.assertEqual(mathml_to_latex(el), r"\sqrt{x}")

    def test_fenced(self):
        el = mml('<mfenced open="(" close=")"><mi>a</mi><mi>b</mi></mfenced>')
        self.assertEqual(mathml_to_latex(el), r"\left(a,b\right)")

    def test_multi_letter_mi_is_mathrm(self):
        el = mml("<mi>sin</mi>")
        self.assertEqual(mathml_to_latex(el), r"\mathrm{sin}")

    def test_accents_and_overline(self):
        self.assertEqual(mathml_to_latex(mml("<mover><mi>x</mi><mo>^</mo></mover>")), r"\hat{x}")
        self.assertEqual(mathml_to_latex(mml("<mover><mi>x</mi><mo>¯</mo></mover>")), r"\bar{x}")
        self.assertEqual(
            mathml_to_latex(mml("<mover><mrow><mi>A</mi><mi>B</mi></mrow><mo>¯</mo></mover>")),
            r"\overline{AB}",
        )
        self.assertEqual(mathml_to_latex(mml("<mover><mi>v</mi><mo>→</mo></mover>")), r"\vec{v}")
        self.assertEqual(mathml_to_latex(mml("<mover><mi>x</mi><mo>˙</mo></mover>")), r"\dot{x}")

    def test_extended_operators_and_greek(self):
        el = mml("<mrow><mo>\u2202</mo><mi>\u03b1</mi><mo>\u2248</mo><mi>\u03a9</mi></mrow>")
        self.assertEqual(mathml_to_latex(el), r"\partial\alpha\approx\Omega")

    def test_convert_docx_pure_python_fallback_without_xsl(self):
        xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <w:document xmlns:w="{W}" xmlns:m="{M}">
          <w:body><w:p>
            <m:oMath><m:f><m:num><m:r><m:t>x</m:t></m:r></m:num><m:den><m:r><m:t>y</m:t></m:r></m:den></m:f></m:oMath>
          </w:p></w:body>
        </w:document>"""
        fd, src = tempfile.mkstemp(suffix=".docx")
        os.close(fd)
        fd2, dst = tempfile.mkstemp(suffix=".docx")
        os.close(fd2)
        try:
            with zipfile.ZipFile(src, "w") as z:
                z.writestr("word/document.xml", xml)
            with mock.patch("docx2mathtype.omml2tex.find_omml2mml_xsl", side_effect=FileNotFoundError("no xsl")):
                rep = convert_docx(src, dst)
            self.assertEqual(rep["omml_total"], 1)
            self.assertEqual(rep["converted_inline"], 1)
            self.assertEqual(rep["failed"], 0)
            out_xml = zipfile.ZipFile(dst).read("word/document.xml").decode("utf-8")
            self.assertIn(r"$\frac{x}{y}$", out_xml)
        finally:
            for p in (src, dst):
                if os.path.exists(p):
                    os.remove(p)


if __name__ == "__main__":
    unittest.main()
