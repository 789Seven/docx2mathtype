"""Unit tests for sanitize_latex helpers and docx sanitization (no Word needed)."""

import os
import tempfile
import unittest
import zipfile

from lxml import etree

from docx2mathtype.sanitize_latex import (
    normalize_bold_accents,
    normalize_mid,
    sanitize,
    split_cjk_formulas,
)

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

DOC = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{w}">
  <w:body>{body}</w:body>
</w:document>"""


def _write_docx(body: str) -> str:
    fd, path = tempfile.mkstemp(suffix=".docx")
    os.close(fd)
    with zipfile.ZipFile(path, "w") as z:
        z.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
        )
        z.writestr("word/document.xml", DOC.format(w=W, body=body))
    return path


def _para_texts(path: str) -> list[str]:
    root = etree.fromstring(zipfile.ZipFile(path).read("word/document.xml"))
    return ["".join(t.text or "" for t in p.iter(f"{{{W}}}t")) for p in root.iter(f"{{{W}}}p")]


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

    def test_display_cjk_preserved_by_default_and_optional_demote(self):
        src = r"$$\text{电压}=\frac{U}{I}$$"
        # Default: display equations with top-level CJK remain intact display math
        self.assertEqual(split_cjk_formulas(src), (src, 0))
        # Opt-in split_display=True demotes to inline
        text, n = split_cjk_formulas(src, split_display=True)
        self.assertEqual(text, r"电压 $=\frac{U}{I}$")
        self.assertEqual(n, 1)
        # CJK-only display formula (no math tokens) still unwraps to plain text
        only_txt, n_only = split_cjk_formulas(r"$$\text{纯中文说明}$$")
        self.assertEqual(only_txt, "纯中文说明")
        self.assertEqual(n_only, 1)

    def test_formula_without_cjk_untouched(self):
        text = r"$E = mc^2$"
        self.assertEqual(split_cjk_formulas(text), (text, 0))

    def test_mid_formula_cjk_preserves_order(self):
        # Inline mid-formula CJK moves out in reading order
        text_in, n_in = split_cjk_formulas(r"$x = 1, \quad \text{当且仅当} \quad y = 0$")
        self.assertEqual(text_in, "$x = 1,$ 当且仅当 $y = 0$")
        self.assertEqual(n_in, 1)
        # Display mid-formula CJK splits only when split_display=True
        text_d, n_d = split_cjk_formulas(
            r"$$x = 1, \quad \text{当且仅当} \quad y = 0$$", split_display=True
        )
        self.assertEqual(text_d, "$x = 1,$ 当且仅当 $y = 0$")
        self.assertEqual(n_d, 1)

    def test_bold_accent_normalization_fixes_mathtype7_dropped_hats(self):
        cases = (
            (r"\hat{\boldsymbol{\theta}}", r"\boldsymbol{\hat{\theta}}", 1),
            (r"\widehat{\boldsymbol{\theta}}", r"\boldsymbol{\hat{\theta}}", 1),
            (r"\tilde{\boldsymbol{x}}", r"\boldsymbol{\tilde{x}}", 1),
            (r"\hat{\mathbf{w}}", r"\mathbf{\hat{w}}", 1),
            (r"\bar{\boldsymbol{x}} + \vec{\boldsymbol{y}} + \dot{\boldsymbol{z}} + \ddot{\boldsymbol{q}}",
             r"\boldsymbol{\bar{x}} + \boldsymbol{\vec{y}} + \boldsymbol{\dot{z}} + \boldsymbol{\ddot{q}}", 4),
            # Multi-term argument must not be swapped
            (r"\hat{\boldsymbol{a} + \boldsymbol{b}}", r"\hat{\boldsymbol{a} + \boldsymbol{b}}", 0),
        )
        for src, expected, count in cases:
            out, n = normalize_bold_accents(src)
            self.assertEqual(out, expected)
            self.assertEqual(n, count)

    def test_only_cjk_becomes_plain_text(self):
        text, n = split_cjk_formulas(r"$\text{仅中文}$")
        self.assertEqual(text, "仅中文")
        self.assertEqual(n, 1)

    def test_cjk_inside_cases_env_not_broken(self):
        text = r"$$f(x) = \begin{cases} 1, & \text{若 } x > 0 \\ 0, & \text{否则} \end{cases}$$"
        out, n = split_cjk_formulas(text)
        self.assertEqual(out, text)
        self.assertEqual(n, 0)


class TestSanitizeDocx(unittest.TestCase):
    def test_split_runs_and_prose_brackets_preserved(self):
        body = (
            '<w:p><w:r><w:t>参考文献［1］中的公式</w:t></w:r>'
            '<w:r><w:t>$P(A </w:t></w:r>'
            '<w:r><w:t>\\mid B)$</w:t></w:r>'
            '<w:r><w:t>以及</w:t></w:r>'
            '<w:r><w:t>＄\\text{速度}=v＄</w:t></w:r></w:p>'
        )
        path = _write_docx(body)
        try:
            rep = sanitize(path)
            texts = _para_texts(path)
            self.assertIn("［1］", texts[0])
            self.assertIn("$P(A | B)$", texts[0])
            self.assertIn("速度 $=v$", texts[0])
            self.assertEqual(rep["mid_normalized"], 1)
            self.assertEqual(rep["cjk_out_of_formula"], 1)
        finally:
            os.remove(path)

    def test_multiline_envs_strip_labels_unsupported_and_cjk_only_warning(self):
        body = (
            r'<w:p><w:r><w:t>$$\begin{split}a &amp;= b \\ &amp;= c\end{split}\label{eq:1}\nonumber$$</w:t></w:r></w:p>'
            r'<w:p><w:r><w:t>$$\begin{gather}x=1 \\ y=2\end{gather}$$</w:t></w:r></w:p>'
            r'<w:p><w:r><w:t>$\ce{H2O} + \SI{10}{\metre}$ $\newcommand{\R}{\mathbb{R}}$</w:t></w:r></w:p>'
            r'<w:p><w:r><w:t>$$\text{仅中文说明}$$</w:t></w:r></w:p>'
        )
        path = _write_docx(body)
        try:
            rep = sanitize(path)
            texts = _para_texts(path)
            self.assertEqual(texts[0], r"$$\begin{array}{rcl}a & = & b \\ & = & c\end{array}$$")
            self.assertEqual(texts[1], r"$$\begin{array}{c}x=1 \\ y=2\end{array}$$")
            self.assertEqual(rep["cjk_only_formula"], 1)
            cmds = {u["command"] for u in rep["unsupported_latex"]}
            self.assertEqual(cmds, {r"\ce{}", r"\SI{}", r"\newcommand"})
            self.assertTrue(any("unsupported LaTeX" in w for w in rep["warnings"]))
            self.assertTrue(any("plain text" in w for w in rep["warnings"]))
        finally:
            os.remove(path)


    def test_bare_display_env_wrapped_and_eqnarray_matrix(self):
        body = (
            r'<w:p><w:r><w:t>\begin{align}x&amp;=1 \\ y&amp;=2\end{align}</w:t></w:r>'
            r'<w:r><w:tab/><w:t>(1)</w:t></w:r></w:p>'
            r'<w:p><w:r><w:t>\begin{equation}z=3\end{equation}</w:t></w:r></w:p>'
            r'<w:p><w:r><w:t>$$\begin{eqnarray}a&amp;=&amp;b \\ c&amp;=&amp;d\end{eqnarray}$$</w:t></w:r></w:p>'
        )
        path = _write_docx(body)
        try:
            rep = sanitize(path)
            texts = _para_texts(path)
            self.assertEqual(rep["bare_env_wrapped"], 2)
            self.assertIn(r"$$\begin{array}{rcl}x & = & 1 \\ y & = & 2\end{array}$$", texts[0])
            self.assertIn("(1)", texts[0])
            self.assertIn(r"$$z=3$$", texts[1])
            self.assertIn(r"$$\begin{array}{rcl}a&=&b \\ c&=&d\end{array}$$", texts[2])
            cmds = {u["command"] for u in rep["unsupported_latex"]}
            self.assertNotIn("alignat/eqnarray", cmds)
            self.assertTrue(any("bare LaTeX environment" in w for w in rep["warnings"]))
        finally:
            os.remove(path)

    def test_mixed_inline_and_bare_env_and_delimited_equation_wrapper(self):
        body = (
            r'<w:p><w:r><w:t>设 $x$ 满足 \begin{align}x&amp;=1 \\ y&amp;=2\end{align}</w:t></w:r></w:p>'
            r'<w:p><w:r><w:t>$$\begin{equation}z=3\end{equation}$$</w:t></w:r></w:p>'
            r'<w:p><w:r><w:t>\begin{equation}\begin{split}a&amp;=b \\ &amp;=c\end{split}\end{equation}</w:t></w:r></w:p>'
        )
        path = _write_docx(body)
        try:
            rep = sanitize(path)
            texts = _para_texts(path)
            self.assertEqual(rep["bare_env_wrapped"], 2)
            self.assertGreaterEqual(rep["total"], 2)
            self.assertEqual(texts[0], r"设 $x$ 满足 $$\begin{array}{rcl}x & = & 1 \\ y & = & 2\end{array}$$")
            self.assertEqual(texts[1], r"$$z=3$$")
            self.assertEqual(texts[2], r"$$\begin{array}{rcl}a & = & b \\ & = & c\end{array}$$")
        finally:
            os.remove(path)

    def test_multiline_bare_env_across_paragraphs_merged_and_wrapped(self):
        body = (
            r'<w:p><w:r><w:t>\begin{align}</w:t></w:r></w:p>'
            r'<w:p><w:r><w:t>x &amp;= 1 \\</w:t></w:r></w:p>'
            r'<w:p><w:r><w:t>y &amp;= 2</w:t></w:r></w:p>'
            r'<w:p><w:r><w:t>\end{align} (1)</w:t></w:r></w:p>'
            r'<w:p><w:r><w:t>正文继续</w:t></w:r></w:p>'
        )
        path = _write_docx(body)
        try:
            rep = sanitize(path)
            texts = _para_texts(path)
            self.assertEqual(rep["multiline_bare_env_merged"], 1)
            self.assertEqual(rep["bare_env_wrapped"], 1)
            self.assertEqual(len(texts), 2)
            self.assertIn(r"$$\begin{array}{rcl}x & = & 1 \\ y & = & 2\end{array}$$", texts[0])
            self.assertIn("(1)", texts[0])
            xml = zipfile.ZipFile(path).read("word/document.xml").decode("utf-8")
            self.assertIn("<w:tab", xml)
            self.assertEqual(texts[1], "正文继续")
        finally:
            os.remove(path)


    def test_multiline_bare_env_restores_missing_line_breaks(self):
        body = (
            r'<w:p><w:r><w:t>\begin{align}</w:t></w:r></w:p>'
            r'<w:p><w:r><w:t>x &amp;= 1 % first eq</w:t></w:r></w:p>'
            r'<w:p><w:r><w:t>y &amp;= 2</w:t></w:r></w:p>'
            r'<w:p><w:r><w:t>\end{align}</w:t></w:r></w:p>'
        )
        path = _write_docx(body)
        try:
            rep = sanitize(path)
            texts = _para_texts(path)
            self.assertEqual(rep["multiline_bare_env_merged"], 1)
            self.assertIn(r"x & = & 1 \\ y & = & 2", texts[0])
            self.assertNotIn("first eq", texts[0])
        finally:
            os.remove(path)

    def test_paren_inline_unicode_macros_and_code_block_protection(self):
        body = (
            r'<w:p><w:r><w:t>行内 \( x + 1 \) 与温度 $T ≤ 85℃$、$αx + β = 30°$、$\bm{v} = \operatorname*{arg\,max} f$</w:t></w:r></w:p>'
            r'<w:p><w:r><w:t>\begin{subequations}\begin{flalign}a &amp;= b\end{flalign}\end{subequations}</w:t></w:r></w:p>'
            r'<w:p><w:pPr><w:pStyle w:val="SourceCode"/></w:pPr><w:r><w:t>echo $HOME and $PATH</w:t></w:r></w:p>'
        )
        path = _write_docx(body)
        try:
            rep = sanitize(path)
            texts = _para_texts(path)
            self.assertEqual(rep["paren_inline_normalized"], 1)
            self.assertGreaterEqual(rep["unicode_normalized"], 5)
            self.assertEqual(rep["macros_normalized"], 2)
            self.assertEqual(rep["code_paragraphs_skipped"], 1)
            self.assertIn("$x + 1$", texts[0])
            self.assertIn(r"$T \le 85^{\circ}\mathrm{C}$", texts[0])
            self.assertIn(r"$\alpha x + \beta = 30^{\circ}$", texts[0])
            self.assertIn(r"$\mathbf{v} = \mathrm{arg\,max} f$", texts[0])
            self.assertEqual(texts[1], r"$$\begin{array}{rcl}a & = & b\end{array}$$")
            self.assertEqual(texts[2], "echo $HOME and $PATH")
        finally:
            os.remove(path)

    def test_nested_cjk_in_subscript_and_fraction_is_never_broken(self):
        # Pure nested CJK stays intact (no broken braces)
        s1 = r"$P_{\text{总}} = 10$"
        out1, n1 = split_cjk_formulas(s1)
        self.assertEqual(out1, s1)
        self.assertEqual(n1, 0)

        s2 = r"$\frac{\text{输出}}{\text{输入}}$"
        out2, n2 = split_cjk_formulas(s2)
        self.assertEqual(out2, s2)
        self.assertEqual(n2, 0)

        # Mixed top-level + nested CJK moves ONLY top-level CJK out!
        s3 = r"$\text{效率} = \frac{\text{输出}}{\text{输入}}$"
        out3, n3 = split_cjk_formulas(s3)
        self.assertEqual(out3, r"效率 $= \frac{\text{输出}}{\text{输入}}$")
        self.assertEqual(n3, 1)

        body = (
            r'<w:p><w:r><w:t>$P_{\text{总}} = \frac{\text{输出}}{\text{输入}}$</w:t></w:r></w:p>'
            r'<w:p><w:r><w:t>$$\begin{multline}a + b \\ + c\end{multline}$$</w:t></w:r></w:p>'
            r'<w:p><w:r><w:t>$$\begin{aligned}x &amp;\le 1 \\ y + z &amp;\ge 200\end{aligned}$$</w:t></w:r></w:p>'
        )
        path = _write_docx(body)
        try:
            rep = sanitize(path)
            texts = _para_texts(path)
            self.assertEqual(rep["cjk_nested_preserved"], 1)
            self.assertEqual(texts[0], r"$P_{\text{总}} = \frac{\text{输出}}{\text{输入}}$")
            self.assertEqual(texts[1], r"$$\begin{array}{l}a + b \\ + c\end{array}$$")
            self.assertEqual(texts[2], r"$$\begin{array}{rcl}x & \le & 1 \\ y + z & \ge & 200\end{array}$$")
        finally:
            os.remove(path)


if __name__ == "__main__":
    unittest.main()
