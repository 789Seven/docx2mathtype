"""Regression tests for fix_numbering (no Word needed).

The 2026-12 bug: ``has_eq`` checked ``{w}oMath`` (wordprocessingml namespace)
instead of ``{m}oMath``, so a paragraph holding a Word built-in equation was
treated as a plain number paragraph and merged into the previous MathType
paragraph — three display equations ended up on one overflowing line.
"""

import os
import tempfile
import unittest
import zipfile

from lxml import etree

from docx2mathtype.fix_numbering import (
    ensure_number_tabs,
    fix,
    fix_exact_line_spacing,
    page_tab_stops,
    para_text,
)

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"

DOC_TEMPLATE = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{w}" xmlns:m="{m}">
  <w:body>{body}</w:body>
</w:document>"""


def _p(inner):
    return f"<w:p>{inner}</w:p>"


def _obj():
    return ('<w:r><w:object><v:shape xmlns:v="urn:schemas-microsoft-com:vml"/>'
            '<o:OLEObject xmlns:o="urn:schemas-microsoft-com:office:office" '
            'ProgID="Equation.DSMT4"/></w:object></w:r>')


def _num(text):
    return f'<w:r><w:tab/><w:t>{text}</w:t></w:r>'


def _omath(text):
    return f'<m:oMath><m:r><m:t>{text}</m:t></m:r></m:oMath>'


def _write_docx(body):
    fd, path = tempfile.mkstemp(suffix=".docx")
    os.close(fd)
    xml = DOC_TEMPLATE.format(w=W, m=M, body=body)
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("[Content_Types].xml",
                   '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
        z.writestr("word/document.xml", xml)
    return path


class TestFixNumbering(unittest.TestCase):
    def test_omml_paragraph_is_never_merged(self):
        body = (
            _p(_obj() + _num("(1)"))
            + _p(_omath("a") + _num("(2)"))
            + _p(_obj() + _num("(3)"))
        )
        path = _write_docx(body)
        try:
            fix(path)
            root = etree.fromstring(zipfile.ZipFile(path).read("word/document.xml"))
            paras = root.findall(".//{%s}p" % W)
            self.assertEqual(len(paras), 3)
            self.assertEqual(len(paras[1].findall(".//{%s}oMath" % M)), 1)
        finally:
            os.remove(path)

    def test_plain_number_paragraph_is_merged(self):
        body = _p(_obj()) + _p('<w:r><w:tab/><w:t>(1)</w:t></w:r>')
        path = _write_docx(body)
        try:
            report = fix(path)
            self.assertEqual(report["merged"], 1)
            root = etree.fromstring(zipfile.ZipFile(path).read("word/document.xml"))
            paras = root.findall(".//{%s}p" % W)
            self.assertEqual(len(paras), 1)
            self.assertIn("(1)", para_text(paras[0]))
        finally:
            os.remove(path)

    def test_dynamic_tab_stops_from_sectpr(self):
        body = (
            _p(_obj() + '<w:r><w:t>(1)</w:t></w:r>')
            + '<w:sectPr><w:pgSz w:w="12240"/><w:pgMar w:left="1440" w:right="1440"/>'
              '<w:cols w:num="2" w:space="720"/></w:sectPr>'
        )
        path = _write_docx(body)
        try:
            root = etree.fromstring(zipfile.ZipFile(path).read("word/document.xml"))
            self.assertEqual(page_tab_stops(root), (2160, 4320))
            rep = ensure_number_tabs(path)
            self.assertEqual(rep["tabs_added"], 1)
            out = etree.fromstring(zipfile.ZipFile(path).read("word/document.xml"))
            tabs = out.findall(f".//{{{W}}}tabs/{{{W}}}tab")
            self.assertEqual([(t.get(f"{{{W}}}val"), t.get(f"{{{W}}}pos")) for t in tabs],
                             [("center", "2160"), ("right", "4320")])
        finally:
            os.remove(path)

    def test_inline_prose_ending_with_paren_number_skipped(self):
        body = _p('<w:r><w:t>考虑条件 </w:t></w:r>' + _obj() + '<w:r><w:t> 见条目 (1)</w:t></w:r>')
        path = _write_docx(body)
        try:
            rep = ensure_number_tabs(path)
            self.assertEqual(rep["tabs_added"], 0)
            out = etree.fromstring(zipfile.ZipFile(path).read("word/document.xml"))
            self.assertEqual(len(out.findall(f".//{{{W}}}tabs")), 0)
        finally:
            os.remove(path)

    def test_multisection_tab_stops_and_split_run_number(self):
        body = (
            _p(_obj() + '<w:r><w:t>(</w:t></w:r><w:r><w:t>1</w:t></w:r><w:r><w:t>)</w:t></w:r>')
            + '<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906"/><w:pgMar w:left="1440" w:right="1440"/></w:sectPr></w:pPr></w:p>'
            + _p(_obj() + '<w:r><w:t>(2)</w:t></w:r>')
            + '<w:sectPr><w:pgSz w:w="12240"/><w:pgMar w:left="1440" w:right="1440"/>'
              '<w:cols w:num="2" w:space="720"/></w:sectPr>'
        )
        path = _write_docx(body)
        try:
            rep = ensure_number_tabs(path)
            self.assertEqual(rep["tabs_added"], 2)
            out = etree.fromstring(zipfile.ZipFile(path).read("word/document.xml"))
            tab_groups = out.findall(f".//{{{W}}}tabs")
            self.assertEqual(len(tab_groups), 2)
            pos0 = [t.get(f"{{{W}}}pos") for t in tab_groups[0].findall(f"{{{W}}}tab")]
            pos1 = [t.get(f"{{{W}}}pos") for t in tab_groups[1].findall(f"{{{W}}}tab")]
            self.assertEqual(pos0, ["4513", "9026"])
            self.assertEqual(pos1, ["2160", "4320"])
        finally:
            os.remove(path)

    def test_exact_line_spacing_relaxed_direct_and_style_inherited_only_on_equations(self):
        styles = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="{W}">
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:pPr><w:spacing w:line="440" w:lineRule="exact"/></w:pPr>
  </w:style>
</w:styles>"""
        body = (
            _p('<w:r><w:t>普通正文段落保持固定行距</w:t></w:r>')
            + _p('<w:r><w:t>含公式段落 </w:t></w:r>' + _obj())
            + '<w:p><w:pPr><w:spacing w:line="400" w:lineRule="exact"/></w:pPr>' + _obj() + '</w:p>'
        )
        fd, path = tempfile.mkstemp(suffix=".docx")
        os.close(fd)
        try:
            with zipfile.ZipFile(path, "w") as z:
                z.writestr(
                    "[Content_Types].xml",
                    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
                )
                z.writestr("word/styles.xml", styles)
                z.writestr("word/document.xml", DOC_TEMPLATE.format(w=W, m=M, body=body))

            rep = fix_exact_line_spacing(path)
            self.assertEqual(rep["exact_spacing_fixed"], 2)
            out = etree.fromstring(zipfile.ZipFile(path).read("word/document.xml"))
            paras = out.findall(f".//{{{W}}}p")
            # Plain paragraph untouched (no override spacing added)
            self.assertIsNone(paras[0].find(f"{{{W}}}pPr"))
            # Inherited exact spacing -> explicit atLeast with 440
            sp1 = paras[1].find(f"{{{W}}}pPr/{{{W}}}spacing")
            self.assertEqual(sp1.get(f"{{{W}}}lineRule"), "atLeast")
            self.assertEqual(sp1.get(f"{{{W}}}line"), "440")
            # Direct exact spacing -> atLeast keeping 400
            sp2 = paras[2].find(f"{{{W}}}pPr/{{{W}}}spacing")
            self.assertEqual(sp2.get(f"{{{W}}}lineRule"), "atLeast")
            self.assertEqual(sp2.get(f"{{{W}}}line"), "400")
        finally:
            os.remove(path)

    def test_embedded_drawing_is_never_merged_with_following_number(self):
        body = _p('<w:r><w:drawing/></w:r>') + _p('<w:r><w:t>(1)</w:t></w:r>')
        path = _write_docx(body)
        try:
            rep = fix(path)
            self.assertEqual(rep["merged"], 0)
            out = etree.fromstring(zipfile.ZipFile(path).read("word/document.xml"))
            self.assertEqual(len(out.findall(f".//{{{W}}}p")), 2)
        finally:
            os.remove(path)

    def test_offline_mc_fallback_omath_does_not_block_display_number_tabs(self):
        mc = "http://schemas.openxmlformats.org/markup-compatibility/2006"
        body = (
            f'<w:p xmlns:mc="{mc}"><mc:AlternateContent>'
            f'<mc:Choice Requires="mtype">{_obj()}</mc:Choice>'
            f'<mc:Fallback>{_omath("x^2")}</mc:Fallback>'
            f'</mc:AlternateContent><w:r><w:t> (3)</w:t></w:r></w:p>'
        )
        path = _write_docx(body)
        try:
            rep = ensure_number_tabs(path)
            self.assertEqual(rep["tabs_added"], 1)
            out = etree.fromstring(zipfile.ZipFile(path).read("word/document.xml"))
            self.assertEqual(len(out.findall(f".//{{{W}}}tabs")), 1)
        finally:
            os.remove(path)


if __name__ == "__main__":
    unittest.main()
