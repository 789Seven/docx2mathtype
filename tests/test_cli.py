"""End-to-end tests for unified docx2mt CLI in offline mode (no Word needed)."""

import os
import tempfile
import unittest
import zipfile
from unittest import mock

from lxml import etree

from docx2mathtype.cli import run_pipeline

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

DOC = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{w}">
  <w:body>
    <w:p><w:r><w:t>1  引言</w:t></w:r></w:p>
    <w:p><w:r><w:t>\\[E = mc^2\\] (1)</w:t></w:r></w:p>
    <w:p><w:r><w:t>由式 (1) 得结论。</w:t></w:r></w:p>
    <w:tbl><w:tr><w:td><w:p><w:r><w:t>$a + b$</w:t></w:r></w:p></w:td></w:tr></w:tbl>
  </w:body>
</w:document>""".format(w=W)


class TestCliPipeline(unittest.TestCase):
    def test_offline_chapters_pipeline_without_office_xsl(self):
        fd, src = tempfile.mkstemp(suffix=".docx")
        os.close(fd)
        fd2, dst = tempfile.mkstemp(suffix=".docx")
        os.close(fd2)
        try:
            with zipfile.ZipFile(src, "w") as z:
                z.writestr(
                    "[Content_Types].xml",
                    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
                )
                z.writestr("word/document.xml", DOC)

            with mock.patch("docx2mathtype.fallback_omml._load_mml2omml_xsl", return_value=None):
                rep = run_pipeline(src, dst, use_offline=True, chapters=True)

            self.assertTrue(rep["ok"], rep)
            self.assertEqual(rep["validation"]["mathtype_objects"], 2)
            self.assertEqual(rep["validation"]["text_numbers"], ["1-1"])
            root = etree.fromstring(zipfile.ZipFile(dst).read("word/document.xml"))
            texts = ["".join(t.text or "" for t in p.iter(f"{{{W}}}t")) for p in root.iter(f"{{{W}}}p")]
            self.assertIn("由式 (1-1) 得结论。", texts)
        finally:
            for p in (src, dst):
                if os.path.exists(p):
                    os.remove(p)

    def test_mutually_exclusive_numbering_and_offline_guards(self):
        import contextlib
        import io
        from docx2mathtype.cli import main as cli_main

        fd, src = tempfile.mkstemp(suffix=".docx")
        os.close(fd)
        fd2, dst = tempfile.mkstemp(suffix=".docx")
        os.close(fd2)
        try:
            with zipfile.ZipFile(src, "w") as z:
                z.writestr(
                    "[Content_Types].xml",
                    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
                )
                z.writestr("word/document.xml", DOC)

            for argv in (
                ["convert", src, "-o", dst, "--chapters", "--renumber-chapter", "2"],
                ["convert", src, "-o", dst, "--chapters", "--strip-numbering"],
                ["convert", src, "-o", dst, "--offline", "--renumber-chapter", "2"],
                ["convert", src, "-o", dst, "--offline", "--strip-numbering"],
                ["convert", src, "-o", dst, "--offline", "--resume"],
                ["convert", src, "-o", dst, "--resume"],
            ):
                with contextlib.redirect_stderr(io.StringIO()):
                    with self.assertRaises(SystemExit) as ctx:
                        cli_main(argv)
                self.assertEqual(ctx.exception.code, 2, argv)
        finally:
            for p in (src, dst):
                if os.path.exists(p):
                    os.remove(p)


if __name__ == "__main__":
    unittest.main()
