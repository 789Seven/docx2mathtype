"""Tests for docx2mt doctor and --dry-run preflight scanning (no Word needed)."""

import contextlib
import io
import json
import os
import tempfile
import unittest
import zipfile

from docx2mathtype.cli import main as cli_main
from docx2mathtype.doctor import inspect_docx, run_doctor

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"

DOC = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{W}" xmlns:m="{M}">
  <w:body>
    <w:p><w:r><w:t>行内公式 $x+1$ 与价格 $100 到 $200，以及 $50, and $60</w:t></w:r></w:p>
    <w:p><w:r><w:t>$$\\ce{{H2O}} = \\text{{水}}$$</w:t></w:r></w:p>
    <w:p><w:r><w:t>\\begin{{align}}</w:t></w:r></w:p>
    <w:p><w:r><w:t>a &amp;= 1 \\\\</w:t></w:r></w:p>
    <w:p><w:r><w:t>\\end{{align}}</w:t></w:r></w:p>
    <w:p><m:oMath><m:r><m:t>y</m:t></m:r></m:oMath></w:p>
    <w:tbl><w:tr><w:tc><w:p><w:r><w:t>$k$</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
  </w:body>
</w:document>"""

FOOTNOTES = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:footnotes xmlns:w="{W}" xmlns:m="{M}">
  <w:footnote w:id="1"><w:p><w:r><w:t>见 $z=0$</w:t></w:r></w:p></w:footnote>
</w:footnotes>"""


class TestDoctorAndDryRun(unittest.TestCase):
    def test_run_doctor_reports_core_fields(self):
        rep = run_doctor()
        self.assertTrue(rep["ok"], rep)
        self.assertTrue(rep["offline_path_ready"])
        self.assertTrue(rep["scripts_packaged"]["ok"])
        self.assertIn(rep["recommended_mode"], ("word", "offline"))
        self.assertIn("lxml", rep["packages"])

    def test_inspect_docx_and_cli_dry_run(self):
        fd, path = tempfile.mkstemp(suffix=".docx")
        os.close(fd)
        try:
            with zipfile.ZipFile(path, "w") as z:
                z.writestr(
                    "[Content_Types].xml",
                    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
                )
                z.writestr("word/document.xml", DOC)
                z.writestr("word/footnotes.xml", FOOTNOTES)

            rep = inspect_docx(path)
            self.assertTrue(rep["dry_run"])
            self.assertEqual(rep["body_latex_inline"], 1)
            self.assertEqual(rep["body_latex_display"], 1)
            self.assertEqual(rep["table_latex"], 1)
            self.assertEqual(rep["word_omath"], 1)
            self.assertEqual(rep["multiline_bare_envs"], 1)
            self.assertEqual(rep["cjk_in_formulas"], 1)
            self.assertEqual(rep["notes_equations"]["footnotes_latex"], 1)
            self.assertEqual(rep["unsupported_latex"][0]["command"], r"\ce{}")
            self.assertTrue(any("footnotes/endnotes" in w for w in rep["warnings"]))

            buf = io.StringIO()
            with contextlib.redirect_stdout(buf):
                with self.assertRaises(SystemExit) as ctx:
                    cli_main(["convert", path, "--dry-run", "--json"])
            self.assertEqual(ctx.exception.code, 0)
            cli_rep = json.loads(buf.getvalue())
            self.assertTrue(cli_rep["dry_run"])
            self.assertEqual(cli_rep["total_to_convert"], 5)
        finally:
            os.remove(path)

    def test_cli_doctor_command(self):
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            with self.assertRaises(SystemExit) as ctx:
                cli_main(["doctor", "--json"])
        self.assertEqual(ctx.exception.code, 0)
        rep = json.loads(buf.getvalue())
        self.assertTrue(rep["ok"])


if __name__ == "__main__":
    unittest.main()
