"""Tests for cross-reference field inspection (no Word needed)."""

import unittest

from docx2mathtype.validate import cross_reference_report

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

DOC = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{w}">
  <w:body>
    <w:p><w:bookmarkStart w:id="0" w:name="ZEqnNum123"/></w:p>
    <w:p><w:fldSimple w:instr=" REF ZEqnNum123 \\h ">
      <w:r><w:t>式 (1)</w:t></w:r></w:fldSimple></w:p>
    <w:p><w:fldSimple w:instr=" REF MissingBookmark \\h "/></w:p>
    <w:p><w:r><w:instrText> REF ZEqnNum123 </w:instrText></w:r></w:p>
  </w:body>
</w:document>""".format(w=W)


class TestCrossReferences(unittest.TestCase):
    def test_ref_fields_resolved_and_broken(self):
        report = cross_reference_report(DOC)
        self.assertEqual(report["word_ref_fields"], 3)
        self.assertEqual(report["bookmarks"], 1)
        self.assertEqual(report["resolved"], 2)
        self.assertEqual(report["broken"], 1)
        self.assertEqual(report["broken_targets"], ["MissingBookmark"])
        self.assertEqual(report["mathtype_refs"], 0)
        self.assertEqual(report["gotobutton"], 0)

    def test_mathtype_reference_counted(self):
        xml = DOC + (
            '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            '<w:r><w:instrText> GOTOBUTTON ZEqnNum123 </w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
            '<w:r><w:t>MTReference</w:t></w:r></w:p>'
        )
        report = cross_reference_report(xml)
        self.assertEqual(report["mathtype_refs"], 1)
        self.assertEqual(report["gotobutton"], 1)


if __name__ == "__main__":
    unittest.main()
