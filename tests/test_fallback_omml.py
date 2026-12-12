"""Tests for fallback_omml (pure-Python MathML->OMML and object preservation)."""

import os
import tempfile
import unittest
import zipfile
from unittest import mock

from lxml import etree

from docx2mathtype.fallback_omml import fallback, latex_to_omml

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"

DOC = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{w}" xmlns:m="{m}" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:v="urn:schemas-microsoft-com:vml">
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
        z.writestr("word/document.xml", DOC.format(w=W, m=M, body=body))
    return path


class TestFallbackOmml(unittest.TestCase):
    def test_preserves_existing_mathtype_and_bold_formatting(self):
        body = (
            '<w:p>'
            '<w:r><w:object><v:shape/><o:OLEObject Type="Embed" ProgID="Equation.DSMT4"/></w:object></w:r>'
            '<w:r><w:rPr><w:b/></w:rPr><w:t>加粗说明 </w:t></w:r>'
            '<w:r><w:rPr><w:b/></w:rPr><w:t>$x^2 + 1$</w:t></w:r>'
            '</w:p>'
        )
        path = _write_docx(body)
        try:
            with mock.patch("docx2mathtype.fallback_omml._load_mml2omml_xsl", return_value=None):
                rep = fallback(path)
            self.assertEqual(rep["fallback_inline"], 1)
            root = etree.fromstring(zipfile.ZipFile(path).read("word/document.xml"))
            self.assertEqual(len(root.findall(f".//{{{W}}}object")), 1)
            self.assertEqual(len(root.findall(f".//{{{M}}}oMath")), 1)
            self.assertTrue(root.findall(f".//{{{W}}}rPr/{{{W}}}b"))
        finally:
            os.remove(path)

    def test_pure_python_omml_compatible_with_omml_converter(self):
        import omml_converter

        omml_str = latex_to_omml(r"\frac{a}{b} + \sqrt{x} + \sum_{k=1}^{n} k", xsl=None)
        omml_el = etree.fromstring(omml_str)
        self.assertEqual(omml_el.tag, f"{{{M}}}oMath")

        body = f'<w:p><w:r><w:t>$$\\frac{{a}}{{b}} + \\sqrt{{x}} + \\sum_{{k=1}}^{{n}} k$$</w:t></w:r></w:p>'
        path = _write_docx(body)
        try:
            with mock.patch("docx2mathtype.fallback_omml._load_mml2omml_xsl", return_value=None):
                fallback(path, include_tables=True)
            summary = omml_converter.convert(path, path)
            self.assertEqual(summary.found, 1)
            self.assertEqual(summary.converted, 1)
            self.assertEqual(summary.errors, 0)
        finally:
            os.remove(path)


    def test_display_formula_tab_number_in_same_run(self):
        body = '<w:p><w:r><w:t>$$x^2$$</w:t><w:tab/><w:t>(1)</w:t></w:r></w:p>'
        path = _write_docx(body)
        try:
            with mock.patch("docx2mathtype.fallback_omml._load_mml2omml_xsl", return_value=None):
                rep = fallback(path)
            self.assertEqual(rep["fallback_display"], 1)
            xml = zipfile.ZipFile(path).read("word/document.xml").decode("utf-8")
            self.assertIn("oMathPara", xml)
            self.assertEqual(xml.count("<w:tab"), 1)
            self.assertIn("(1)", xml)
        finally:
            os.remove(path)


    def test_upright_multi_letter_mi_in_pure_python_omml(self):
        omml_str = latex_to_omml(r"\sin x", xsl=None)
        omml_el = etree.fromstring(omml_str)
        first_run = omml_el.find(f".//{{{M}}}r")
        self.assertIsNotNone(first_run)
        sty = first_run.find(f"{{{M}}}rPr/{{{M}}}sty")
        self.assertIsNotNone(sty)
        self.assertEqual(sty.get(f"{{{M}}}val"), "p")


    def test_currency_prose_untouched(self):
        body = '<w:p><w:r><w:t>价格 $100 到 $200</w:t></w:r></w:p>'
        path = _write_docx(body)
        try:
            with mock.patch("docx2mathtype.fallback_omml._load_mml2omml_xsl", return_value=None):
                rep = fallback(path)
            self.assertEqual(rep["fallback_inline"], 0)
            self.assertEqual(rep["paragraphs_rebuilt"], 0)
            xml = zipfile.ZipFile(path).read("word/document.xml").decode("utf-8")
            self.assertNotIn("<m:oMath", xml)
        finally:
            os.remove(path)

    def test_proof_err_does_not_split_formula(self):
        body = ('<w:p><w:r><w:t>$x</w:t></w:r>'
                '<w:proofErr w:type="spellStart"/>'
                '<w:r><w:t>+1$</w:t></w:r></w:p>')
        path = _write_docx(body)
        try:
            with mock.patch("docx2mathtype.fallback_omml._load_mml2omml_xsl", return_value=None):
                rep = fallback(path)
            self.assertEqual(rep["fallback_inline"], 1)
        finally:
            os.remove(path)

    def test_formatting_does_not_bleed_to_plain_text(self):
        body = ('<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>标题</w:t></w:r>'
                '<w:r><w:t>普通文字 $x$ 结束</w:t></w:r></w:p>')
        path = _write_docx(body)
        try:
            with mock.patch("docx2mathtype.fallback_omml._load_mml2omml_xsl", return_value=None):
                rep = fallback(path)
            self.assertEqual(rep["fallback_inline"], 1)
            xml = zipfile.ZipFile(path).read("word/document.xml").decode("utf-8")
            self.assertEqual(xml.count("<w:b/>"), 1)
        finally:
            os.remove(path)

    def test_bookmark_wrapping_equation_is_preserved(self):
        body = (
            '<w:p><w:r><w:t>前缀 </w:t></w:r>'
            '<w:bookmarkStart w:id="0" w:name="b1"/>'
            '<w:r><w:t>$x+1$</w:t></w:r>'
            '<w:bookmarkEnd w:id="0"/></w:p>'
        )
        path = _write_docx(body)
        try:
            with mock.patch("docx2mathtype.fallback_omml._load_mml2omml_xsl", return_value=None):
                rep = fallback(path)
            self.assertEqual(rep["fallback_inline"], 1)
            root = etree.fromstring(zipfile.ZipFile(path).read("word/document.xml"))
            para = root.find(f".//{{{W}}}p")
            tags = [etree.QName(c).localname for c in para]
            self.assertLess(tags.index("bookmarkStart"), tags.index("oMath"))
            self.assertLess(tags.index("oMath"), tags.index("bookmarkEnd"))
        finally:
            os.remove(path)

    def test_pure_python_matrix_and_cases_emit_valid_ecma376_omml(self):
        omml_arr = etree.fromstring(
            latex_to_omml(r"\begin{array}{rcl} x & = & 1 \\ y+z & = & 200 \end{array}", xsl=None)
        )
        # ECMA-376: <m:mr> directly holds <m:e> (never <m:mc> inside <m:mr>)
        mrs = omml_arr.findall(f".//{{{M}}}mr")
        self.assertEqual(len(mrs), 2)
        for mr in mrs:
            self.assertEqual(mr.findall(f"{{{M}}}mc"), [])
            self.assertEqual(len(mr.findall(f"{{{M}}}e")), 3)
        jc_vals = [el.get(f"{{{M}}}val") for el in omml_arr.findall(f".//{{{M}}}mPr/{{{M}}}mcs/{{{M}}}mc/{{{M}}}mcPr/{{{M}}}mcJc")]
        self.assertEqual(jc_vals, ["right", "center", "left"])

        omml_cases = etree.fromstring(
            latex_to_omml(r"\begin{cases} x^2, & \text{若 } x \ge 0 \\ 0, & \text{其他} \end{cases}", xsl=None)
        )
        beg = omml_cases.find(f".//{{{M}}}d/{{{M}}}dPr/{{{M}}}begChr")
        self.assertIsNotNone(beg)
        self.assertEqual(beg.get(f"{{{M}}}val"), "{")
        self.assertIn("其他", "".join(omml_cases.itertext()))

    def test_normalize_arg_operatorname_big_delims_and_norm_body_preserved(self):
        # \arg, \operatorname, \big\{, \big\|, and norm with subscript must not lose body or emit raw \arg
        omml_arg = etree.fromstring(
            latex_to_omml(r"\arg\min_{\boldsymbol{\theta}} \operatorname{diag}(x)", xsl=None)
        )
        txt_arg = "".join(omml_arg.itertext())
        self.assertNotIn(r"\arg", txt_arg)
        self.assertIn("arg", txt_arg)
        self.assertIn("diag", txt_arg)
        self.assertIn("\u03b8", txt_arg)

        omml_big = etree.fromstring(
            latex_to_omml(r"\big\{\mathbf{U}(t), \boldsymbol{\vartheta}(t)\big\}", xsl=None)
        )
        txt_big = "".join(omml_big.itertext())
        self.assertNotIn("\\", txt_big)
        self.assertIn("{", txt_big)
        self.assertIn("}", txt_big)

        # Even if an XSLT returns an empty <m:d><m:e/></m:d> (MML2OMML.XSL norm bug), fallback keeps body
        class _BrokenNormXsl:
            def __call__(self, _mml_root):
                empty = etree.fromstring(
                    f'<m:oMath xmlns:m="{M}"><m:sSub><m:e><m:d><m:e/></m:d></m:e>'
                    f'<m:sub><m:r><m:t>2</m:t></m:r></m:sub></m:sSub></m:oMath>'
                )
                return etree.ElementTree(empty)

        omml_norm = etree.fromstring(
            latex_to_omml(r"\|z - H\theta\|_2^2", xsl=_BrokenNormXsl())
        )
        txt_norm = "".join(omml_norm.itertext())
        self.assertIn("z", txt_norm)
        self.assertIn("H", txt_norm)
        self.assertIn("\u03b8", txt_norm)


if __name__ == "__main__":
    unittest.main()
