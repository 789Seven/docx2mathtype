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

    def test_unicode_math_alphanum_operators_and_braces(self):
        # Bold Latin, Script (SMP + BMP), Double-Struck, Bold Greek, Greek variant, operators
        el = mml(
            "<mrow>"
            "<mi>\U0001d433</mi><mo>\u2208</mo><mi>\u211d</mi>"
            "<mo>,</mo><mi>\U0001d4ae</mi><mo>=</mo>"
            "<mo>{</mo><mi>\u2131</mi><mo>,</mo><mi>\u2130</mi><mo>}</mo>"
            "<mo>\u2216</mo><mo>\u2016</mo><mi>\U0001d6c9</mi><mo>\u2016</mo>"
            "<mo>\u22a4</mo><mo>\u27f6</mo><mi>\u2113</mi>"
            "<mi>\U0001d751</mi>"
            "</mrow>"
        )
        out = mathml_to_latex(el)
        for expected in (
            r"\mathbf{z}", r"\in", r"\mathbb{R}", r"\mathcal{S}",
            r"\{", r"\}", r"\mathcal{F}", r"\mathcal{E}", r"\setminus",
            r"\|", r"\boldsymbol{\theta}", r"\top", r"\longrightarrow", r"\ell",
            r"\boldsymbol{\vartheta}",
        ):
            self.assertIn(expected, out)

    def test_mfenced_escapes_curly_braces_and_norm(self):
        el = mml('<mfenced open="{" close="}"><mi>a</mi><mi>b</mi></mfenced>')
        self.assertEqual(mathml_to_latex(el), r"\left\{a,b\right\}")
        el2 = mml('<mfenced open="\u2016" close="\u2016"><mi>x</mi></mfenced>')
        self.assertEqual(mathml_to_latex(el2), r"\left\|x\right\|")

    def test_consecutive_normal_mi_collapsed_to_mathrm(self):
        el = mml(
            '<mrow><mi mathvariant="normal">s</mi><mi mathvariant="normal">g</mi>'
            '<mi mathvariant="normal">n</mi><mi>x</mi></mrow>'
        )
        self.assertEqual(mathml_to_latex(el), r"\mathrm{sgn}x")
        el_op = mml(
            '<mrow><mi mathvariant="normal">a</mi><mi mathvariant="normal">r</mi>'
            '<mi mathvariant="normal">g</mi><mi mathvariant="normal">m</mi>'
            '<mi mathvariant="normal">i</mi><mi mathvariant="normal">n</mi></mrow>'
        )
        # Adjacent normal letters form one token; separate runs map standard ops to \arg, \min
        self.assertEqual(mathml_to_latex(el_op), r"\mathrm{argmin}")
        el_arg = mml(
            '<mrow><mi mathvariant="normal">a</mi><mi mathvariant="normal">r</mi>'
            '<mi mathvariant="normal">g</mi><mo>~</mo><mi>x</mi></mrow>'
        )
        self.assertEqual(mathml_to_latex(el_arg), r"\arg\sim x")

    def test_multi_e_omml_delimiter_preserves_true_sepchr(self):
        xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <w:document xmlns:w="{W}" xmlns:m="{M}">
          <w:body><w:p>
            <m:oMath>
              <m:r><m:t>N</m:t></m:r>
              <m:d>
                <m:dPr><m:begChr m:val="("/><m:sepChr m:val=","/><m:endChr m:val=")"/></m:dPr>
                <m:e><m:r><m:t>0</m:t></m:r></m:e>
                <m:e><m:r><m:t>1</m:t></m:r></m:e>
              </m:d>
              <m:d>
                <m:dPr><m:begChr m:val="|"/><m:sepChr m:val="\u2212"/><m:endChr m:val="|"/></m:dPr>
                <m:e><m:r><m:t>x</m:t></m:r></m:e>
                <m:e><m:r><m:t>y</m:t></m:r></m:e>
              </m:d>
              <m:d>
                <m:dPr><m:begChr m:val="("/><m:sepChr m:val="\u2264"/><m:endChr m:val=")"/></m:dPr>
                <m:e><m:r><m:t>a</m:t></m:r></m:e>
                <m:e><m:r><m:t>b</m:t></m:r></m:e>
              </m:d>
            </m:oMath>
          </w:p></w:body>
        </w:document>"""
        fd, src = tempfile.mkstemp(suffix=".docx")
        os.close(fd)
        fd2, dst = tempfile.mkstemp(suffix=".docx")
        os.close(fd2)
        try:
            with zipfile.ZipFile(src, "w") as z:
                z.writestr("word/document.xml", xml)
            rep = convert_docx(src, dst)
            self.assertEqual(rep["omml_total"], 1)
            self.assertEqual(rep["failed"], 0)
            out_xml = zipfile.ZipFile(dst).read("word/document.xml").decode("utf-8")
            self.assertIn("(0,1)", out_xml)
            self.assertIn("|x-y|", out_xml)
            self.assertIn(r"(a\le b)", out_xml)
        finally:
            for p in (src, dst):
                if os.path.exists(p):
                    os.remove(p)

    def test_preconvert_omml_styled_runs_preserves_bold_and_bold_italic(self):
        xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <w:document xmlns:w="{W}" xmlns:m="{M}">
          <w:body><w:p>
            <m:oMath>
              <m:r><m:rPr><m:sty m:val="bi"/></m:rPr><m:t>w</m:t></m:r>
              <m:r><m:t>+</m:t></m:r>
              <m:r><m:rPr><m:sty m:val="b"/></m:rPr><m:t>W</m:t></m:r>
              <m:r><m:t>+</m:t></m:r>
              <m:r><m:rPr><m:sty m:val="bi"/></m:rPr><m:t>\u03b8\u03d1</m:t></m:r>
            </m:oMath>
          </w:p></w:body>
        </w:document>"""
        fd, src = tempfile.mkstemp(suffix=".docx")
        os.close(fd)
        fd2, dst = tempfile.mkstemp(suffix=".docx")
        os.close(fd2)
        try:
            with zipfile.ZipFile(src, "w") as z:
                z.writestr("word/document.xml", xml)
            rep = convert_docx(src, dst)
            self.assertEqual(rep["omml_total"], 1)
            self.assertEqual(rep["failed"], 0)
            out_xml = zipfile.ZipFile(dst).read("word/document.xml").decode("utf-8")
            self.assertIn(r"\boldsymbol{w}", out_xml)
            self.assertIn(r"\mathbf{W}", out_xml)
            self.assertIn(r"\boldsymbol{\theta}", out_xml)
            self.assertIn(r"\boldsymbol{\vartheta}", out_xml)
        finally:
            for p in (src, dst):
                if os.path.exists(p):
                    os.remove(p)


if __name__ == "__main__":
    unittest.main()
