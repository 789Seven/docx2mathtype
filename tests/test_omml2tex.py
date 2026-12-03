"""Unit tests for MathML -> LaTeX conversion (no Word needed)."""

import unittest

from lxml import etree

from docx2mathtype.omml2tex import mathml_to_latex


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


if __name__ == "__main__":
    unittest.main()
