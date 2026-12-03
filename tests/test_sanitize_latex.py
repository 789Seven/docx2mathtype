"""Unit tests for sanitize_latex helpers (no Word needed)."""

import unittest

from docx2mathtype.sanitize_latex import normalize_mid, split_cjk_formulas


class TestNormalizeMid(unittest.TestCase):
    def test_mid_in_formula_replaced(self):
        text, n = normalize_mid(r"$P(A \mid B)$")
        self.assertEqual(text, "$P(A | B)$")
        self.assertEqual(n, 1)

    def test_norm_bar_untouched(self):
        text = r"$\left\| x \right\|_{2}$"
        self.assertEqual(normalize_mid(text)[0], text)

    def test_middle_bar_untouched(self):
        text = r"$\left. x \middle| y \right.$"
        self.assertEqual(normalize_mid(text)[0], text)

    def test_text_outside_formula_untouched(self):
        text = r"literal \mid outside $a \mid b$"
        new, n = normalize_mid(text)
        self.assertEqual(new, r"literal \mid outside $a | b$")
        self.assertEqual(n, 1)

    def test_two_mids_in_one_formula(self):
        text, n = normalize_mid(r"$P(A \mid B) = \frac{P(B \mid A)P(A)}{P(B)}$")
        self.assertNotIn(r"\mid", text)
        self.assertEqual(n, 2)


class TestSplitCjk(unittest.TestCase):
    def test_inline_cjk_moved_out(self):
        text, n = split_cjk_formulas(r"$\text{电压}=\frac{U}{I}$")
        self.assertEqual(text, r"电压 $=\frac{U}{I}$")
        self.assertEqual(n, 1)

    def test_display_cjk_demoted_inline(self):
        text, n = split_cjk_formulas(r"$$\text{电压}=\frac{U}{I}$$")
        self.assertEqual(text, r"电压 $=\frac{U}{I}$")
        self.assertEqual(n, 1)

    def test_formula_without_cjk_untouched(self):
        text = r"$E = mc^2$"
        self.assertEqual(split_cjk_formulas(text), (text, 0))


if __name__ == "__main__":
    unittest.main()
