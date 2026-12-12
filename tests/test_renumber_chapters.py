"""Tests for chapter-based equation renumbering (no Word needed)."""

import os
import tempfile
import unittest
import zipfile

from lxml import etree

from docx2mathtype.renumber_chapters import renumber

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"

DOC = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{w}" xmlns:m="{m}">
  <w:body>{body}</w:body>
</w:document>"""


def _obj():
    return ('<w:r><w:object><v:shape xmlns:v="urn:schemas-microsoft-com:vml"/>'
            '<o:OLEObject xmlns:o="urn:schemas-microsoft-com:office:office" '
            'ProgID="Equation.DSMT4"/></w:object></w:r>')


def _eq(num):
    return (f'<w:p><w:r><w:tab/></w:r>{_obj()}'
            f'<w:r><w:tab/><w:t>({num})</w:t></w:r></w:p>')


def _heading(text):
    return f'<w:p><w:r><w:t>{text}</w:t></w:r></w:p>'


def _h1_style(text):
    return f'<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>'


def _ref(text):
    # split across runs on purpose: "式" and the number are separate runs
    return (f'<w:p><w:r><w:t>式</w:t></w:r>'
            f'<w:r><w:t>{text}</w:t></w:r></w:p>')


def _write(body):
    fd, path = tempfile.mkstemp(suffix=".docx")
    os.close(fd)
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("[Content_Types].xml",
                   '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
        z.writestr("word/document.xml",
                   DOC.format(w=W, m=M, body=body))
    return path


def _texts(path):
    root = etree.fromstring(zipfile.ZipFile(path).read("word/document.xml"))
    out = []
    for p in root.iter("{%s}p" % W):
        out.append("".join(t.text or "" for t in p.iter("{%s}t" % W)))
    return out


class TestRenumberChapters(unittest.TestCase):
    def test_numbers_follow_chapters(self):
        body = (_heading("1  引言") + _eq(1)
                + _heading("2  系统建模") + _eq(2) + _eq(3)
                + _heading("3  控制器设计") + _eq(4))
        path = _write(body)
        try:
            report = renumber(path)
            self.assertEqual(report["numbers"], ["1-1", "2-1", "2-2", "3-1"])
            self.assertEqual(report["chapters"], {"1": 1, "2": 2, "3": 1})
            texts = _texts(path)
            self.assertIn("(1-1)", texts[1])
            self.assertIn("(2-1)", texts[3])
            self.assertIn("(3-1)", texts[-1])
        finally:
            os.remove(path)

    def test_reference_updated_across_runs(self):
        body = (_heading("1  引言") + _eq(1)
                + _ref(" (1)") + _heading("2  方法") + _eq(2))
        path = _write(body)
        try:
            report = renumber(path)
            self.assertEqual(report["references_updated"], 1)
            texts = _texts(path)
            self.assertIn("式 (1-1)", texts)
        finally:
            os.remove(path)

    def test_decimal_heading_is_not_a_chapter(self):
        body = (_heading("2  系统建模") + _eq(1)
                + _heading("2.1  物理模型") + _eq(2))
        path = _write(body)
        try:
            report = renumber(path)
            self.assertEqual(report["numbers"], ["2-1", "2-2"])
        finally:
            os.remove(path)

    def test_unknown_ref_does_not_abort_later_refs_and_variants(self):
        body = (
            _heading("第1章 绪论")
            + _eq(1)
            + _h1_style("2. 方法")
            + _eq(2)
            + '<w:p><w:r><w:t>由式 (99) 与式（1）、公式 (2)、Eq. (2) 可知</w:t></w:r></w:p>'
        )
        path = _write(body)
        try:
            report = renumber(path)
            self.assertEqual(report["numbers"], ["1-1", "2-1"])
            self.assertEqual(report["references_updated"], 3)
            texts = _texts(path)
            self.assertIn("式 (99) 与式（1-1）、公式 (2-1)、Eq. (2-1)", texts[-1])
        finally:
            os.remove(path)

    def test_toc_and_prose_ignored_plus_appendix_dot_autonumber_and_range_refs(self):
        styles = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="{W}">
  <w:style w:type="paragraph" w:styleId="ChapTitle">
    <w:name w:val="Chapter Title"/>
    <w:pPr><w:outlineLvl w:val="0"/></w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="TOC1">
    <w:name w:val="toc 1"/>
  </w:style>
</w:styles>"""
        body = (
            # TOC inside sdt and TOC1 style must not advance chapter counter
            '<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Table of Contents"/></w:docPartObj></w:sdtPr>'
            '<w:sdtContent><w:p><w:r><w:t>第5章 结论</w:t></w:r></w:p></w:sdtContent></w:sdt>'
            '<w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr><w:r><w:t>第6章 展望\t12</w:t></w:r></w:p>'
            # Custom outlineLvl=0 heading
            '<w:p><w:pPr><w:pStyle w:val="ChapTitle"/></w:pPr><w:r><w:t>第1章 引言</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>第5章将详细讨论系统稳定性。</w:t></w:r></w:p>'
            + _eq(1)
            + f'<w:p>{_obj()}</w:p>'  # unnumbered display equation -> auto-numbered
            + '<w:p><w:r><w:drawing/></w:r></w:p>'  # embedded image -> must NOT be numbered
            + _heading("附录 A 补充推导")
            + _eq(2)
            + '<w:p><w:r><w:t>由方程 (1)-(2) 和 Eqs. (1) and (2) 可知。</w:t></w:r></w:p>'
            + '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>表内引用式 (1)~(2)</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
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
                z.writestr("word/document.xml", DOC.format(w=W, m=M, body=body))

            rep = renumber(path, style="dot", auto_number=True)
            self.assertEqual(rep["numbers"], ["1.1", "1.2", "A.1"])
            self.assertEqual(rep["auto_numbered"], 1)
            self.assertEqual(rep["chapters"], {"1": 2, "A": 1})
            self.assertEqual(rep["references_updated"], 6)
            texts = _texts(path)
            self.assertIn("由方程 (1.1)-(A.1) 和 Eqs. (1.1) and (A.1) 可知。", texts)
            self.assertIn("表内引用式 (1.1)~(A.1)", texts)
        finally:
            os.remove(path)

    def test_idempotent_incremental_renumber_swaps_references_cleanly(self):
        body = (
            _heading("第2章 系统建模")
            + _eq("2-1")
            + _eq(99)  # newly inserted equation in Ch 2
            + _eq("2-2")
            + '<w:p><w:r><w:t>见式 (2-1)、(2-2) 以及新增式 (99)。</w:t></w:r></w:p>'
        )
        path = _write(body)
        try:
            rep = renumber(path, style="dash")
            self.assertEqual(rep["numbers"], ["2-1", "2-2", "2-3"])
            self.assertEqual(rep["references_updated"], 2)  # 2-2->2-3 and 99->2-2 (2-1 unchanged)
            texts = _texts(path)
            self.assertIn("见式 (2-1)、(2-3) 以及新增式 (2-2)。", texts)
        finally:
            os.remove(path)

    def test_native_ref_and_gotobutton_fields_preserve_bookmarks_and_sync_cached_text(self):
        from docx2mathtype.validate import cross_reference_report

        body = (
            _heading("第2章 模型")
            + '<w:p><w:r><w:tab/></w:r><w:r><w:object/></w:r><w:r><w:tab/></w:r>'
            + '<w:bookmarkStart w:id="10" w:name="EQ_ONE"/>'
            + '<w:r><w:t>(1)</w:t></w:r>'
            + '<w:bookmarkEnd w:id="10"/></w:p>'
            + '<w:p><w:r><w:t>简单域见式 </w:t></w:r>'
            + '<w:fldSimple w:instr=" REF EQ_ONE \\h "><w:r><w:t>(1)</w:t></w:r></w:fldSimple>'
            + '<w:r><w:t>，复杂域见式 </w:t></w:r>'
            + '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            + '<w:r><w:instrText xml:space="preserve"> REF EQ_ONE \\h </w:instrText></w:r>'
            + '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
            + '<w:r><w:t>(1)</w:t></w:r>'
            + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
            + '<w:r><w:t>，MathType 引用 </w:t></w:r>'
            + '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            + '<w:r><w:instrText xml:space="preserve"> GOTOBUTTON EQ_ONE </w:instrText></w:r>'
            + '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
            + '<w:r><w:t>(1)</w:t></w:r>'
            + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
            + '<w:r><w:t>。</w:t></w:r></w:p>'
        )
        path = _write(body)
        try:
            rep = renumber(path, style="dash")
            self.assertEqual(rep["numbers"], ["2-1"])
            self.assertEqual(rep["ref_fields_updated"], 3)
            self.assertEqual(rep["references_updated"], 0)  # native fields protected from double rewrite
            xml = zipfile.ZipFile(path).read("word/document.xml").decode("utf-8")
            self.assertIn('w:name="EQ_ONE"', xml)
            self.assertEqual(xml.count("(2-1)"), 4)  # 1 eq + 3 synced native fields
            xref = cross_reference_report(xml)
            self.assertEqual(xref["broken"], 0)
            self.assertEqual(xref["resolved"], 2)
            self.assertEqual(xref["gotobutton"], 1)
        finally:
            os.remove(path)

    def test_link_refs_creates_bookmarks_and_word_ref_fields(self):
        from docx2mathtype.validate import cross_reference_report

        body = (
            _heading("第3章 验证")
            + _eq(1)
            + _eq(2)
            + '<w:p><w:r><w:t>结合式 (1) 与式 (2) 推导结果。</w:t></w:r></w:p>'
        )
        path = _write(body)
        try:
            rep = renumber(path, style="dash", link_refs=True)
            self.assertEqual(rep["numbers"], ["3-1", "3-2"])
            self.assertEqual(rep["bookmarks_created"], 2)
            self.assertEqual(rep["linked_refs_created"], 2)
            xml = zipfile.ZipFile(path).read("word/document.xml").decode("utf-8")
            self.assertIn("_docx2mt_eq_3_1", xml)
            self.assertIn("_docx2mt_eq_3_2", xml)
            self.assertIn("REF _docx2mt_eq_3_1 \\h", xml)
            self.assertIn("REF _docx2mt_eq_3_2 \\h", xml)
            xref = cross_reference_report(xml)
            self.assertEqual(xref["word_ref_fields"], 2)
            self.assertEqual(xref["resolved"], 2)
            self.assertEqual(xref["broken"], 0)
        finally:
            os.remove(path)

    def test_bookmark_wrapping_whole_equation_para_is_tightened_to_number_only(self):
        # Bookmark starts BEFORE the MathType object and tab -> must tighten around (2-1) only
        body = (
            _heading("第2章 测试")
            + '<w:p><w:bookmarkStart w:id="5" w:name="EQ_WHOLE"/>'
            + '<w:r><w:tab/></w:r><w:r><w:object/></w:r><w:r><w:tab/></w:r>'
            + '<w:r><w:t>(1)</w:t></w:r><w:bookmarkEnd w:id="5"/></w:p>'
        )
        path = _write(body)
        try:
            rep = renumber(path, style="dash")
            self.assertEqual(rep["numbers"], ["2-1"])
            root = etree.fromstring(zipfile.ZipFile(path).read("word/document.xml"))
            p = root.findall(f".//{{{W}}}p")[1]
            kids = list(p)
            tags = [etree.QName(c).localname for c in kids]
            bs_i = tags.index("bookmarkStart")
            be_i = tags.index("bookmarkEnd")
            between = kids[bs_i + 1:be_i]
            # Only the (2-1) run should remain inside EQ_WHOLE (no object, no tab)
            self.assertEqual(len(between), 1)
            self.assertEqual("".join(between[0].itertext()), "(2-1)")
        finally:
            os.remove(path)


if __name__ == "__main__":
    unittest.main()
