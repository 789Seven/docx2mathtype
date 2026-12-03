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


if __name__ == "__main__":
    unittest.main()
