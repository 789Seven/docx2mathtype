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

    def test_subsup_multi_letter_function_not_truncated(self):
        el = mml("<msubsup><mi>min</mi><mi>x</mi><mn>2</mn></msubsup>")
        self.assertEqual(mathml_to_latex(el), r"{\mathrm{min}}_{x}^{2}")

    def test_control_words_do_not_swallow_following_letters(self):
        cases = (
            ("<mi>a</mi><mo>\u00d7</mo><mi>b</mi>", r"a\times b"),
            ("<mi>x</mi><mo>\u2208</mo><mi>A</mi>", r"x\in A"),
            ("<mo>\u2202</mo><mi>f</mi>", r"\partial f"),
            ("<mi>\u03b1</mi><mi>x</mi>", r"\alpha x"),
            ("<mo>\u2202</mo><mo>\u03b1</mo>", r"\partial\alpha"),
        )
        for body, expected in cases:
            self.assertEqual(mathml_to_latex(mml(body)), expected)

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

    def test_overset_underset_and_two_child_big_op(self):
        self.assertEqual(
            mathml_to_latex(mml("<mover><mo>=</mo><mi>def</mi></mover>")),
            r"\overset{\mathrm{def}}{=}",
        )
        self.assertEqual(
            mathml_to_latex(mml("<mover><mo>\u2211</mo><mi>n</mi></mover>")),
            r"\sum^{n}",
        )
        self.assertEqual(
            mathml_to_latex(mml("<munder><mi>min</mi><mi>i</mi></munder>")),
            r"\underset{i}{\mathrm{min}}",
        )

    def test_convert_docx_skips_mc_fallback_omath(self):
        xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <w:document xmlns:w="{W}" xmlns:m="{M}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
          <w:body>
            <w:p>
              <mc:AlternateContent>
                <mc:Choice Requires="v"><w:r><w:object/></w:r></mc:Choice>
                <mc:Fallback><m:oMath><m:r><m:t>a</m:t></m:r></m:oMath></mc:Fallback>
              </mc:AlternateContent>
            </w:p>
            <w:p>
              <m:oMath><m:f><m:num><m:r><m:t>x</m:t></m:r></m:num><m:den><m:r><m:t>y</m:t></m:r></m:den></m:f></m:oMath>
            </w:p>
          </w:body>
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
            out_xml = zipfile.ZipFile(dst).read("word/document.xml").decode("utf-8")
            self.assertIn("<mc:Fallback><m:oMath>", out_xml)
        finally:
            for p in (src, dst):
                if os.path.exists(p):
                    os.remove(p)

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


    def test_matrix_cell_control_word_not_swallowed(self):
        el = mml("<mtable><mtr><mtd><mo>\u2202</mo><mi>x</mi></mtd></mtr></mtable>")
        self.assertEqual(mathml_to_latex(el), r"\begin{matrix}\partial x\end{matrix}")


if __name__ == "__main__":
    unittest.main()
