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
                ["convert", src, "-o", dst, "--auto-number"],
                ["convert", src, "-o", dst, "--link-refs"],
                ["convert", src, "-o", dst, "--font-size", "2"],
                ["convert", src, "-o", dst, "--eqp", "nonexistent_style.eqp"],
            ):
                with contextlib.redirect_stderr(io.StringIO()):
                    with self.assertRaises(SystemExit) as ctx:
                        cli_main(argv)
                self.assertEqual(ctx.exception.code, 2, argv)
        finally:
            for p in (src, dst):
                if os.path.exists(p):
                    os.remove(p)

    def test_complex_project_report_e2e_and_incremental_revision(self):
        from docx2mathtype.doctor import inspect_docx

        styles = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="{W}">
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:pPr><w:spacing w:line="440" w:lineRule="exact"/></w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="ChapTitle">
    <w:name w:val="Chapter Title"/>
    <w:pPr><w:outlineLvl w:val="0"/></w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="TOC1"><w:name w:val="toc 1"/></w:style>
  <w:style w:type="paragraph" w:styleId="SourceCode"><w:name w:val="Source Code"/></w:style>
</w:styles>"""

        complex_doc = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{W}">
  <w:body>
    <w:sdt>
      <w:sdtPr><w:docPartObj><w:docPartGallery w:val="Table of Contents"/></w:docPartObj></w:sdtPr>
      <w:sdtContent>
        <w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr><w:r><w:t>第1章 概述\t1</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr><w:r><w:t>第5章 结论\t20</w:t></w:r></w:p>
      </w:sdtContent>
    </w:sdt>
    <w:p><w:pPr><w:pStyle w:val="ChapTitle"/></w:pPr><w:r><w:t>第1章 概述</w:t></w:r></w:p>
    <w:p><w:r><w:t>第5章将总结全文，价格 $100 到 $200。</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="SourceCode"/></w:pPr><w:r><w:t>export PATH=$HOME/bin:$PATH</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="ChapTitle"/></w:pPr><w:r><w:t>第2章 系统建模</w:t></w:r></w:p>
    <w:p><w:r><w:drawing/></w:r></w:p>
    <w:p><w:r><w:t>行内参数 \\( x_1 \\) 满足 $T ≤ 85℃$ 与 $\\bm{{u}} = \\operatorname{{diag}}(a)$。</w:t></w:r></w:p>
    <w:p><w:r><w:t>$$E = mc^2$$</w:t></w:r></w:p>
    <w:p><w:r><w:t>$$F = ma$$ (1)</w:t></w:r></w:p>
    <w:p><w:r><w:t>\\[P = UI\\] (2)</w:t></w:r></w:p>
    <w:tbl><w:tr><w:tc><w:p><w:r><w:t>表格公式 $k^2$ 依据式 (1)-(2)</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
    <w:p><w:pPr><w:pStyle w:val="ChapTitle"/></w:pPr><w:r><w:t>附录 A 补充公式</w:t></w:r></w:p>
    <w:p><w:r><w:t>$$y = ax + b$$ (3)</w:t></w:r></w:p>
    <w:p><w:r><w:t>由方程 (1)-(3) 得最终结论。</w:t></w:r></w:p>
    <w:p><w:r><w:drawing><w:txbxContent><w:p><w:r><w:t>图框 $z=0$</w:t></w:r></w:p></w:txbxContent></w:drawing></w:r></w:p>
  </w:body>
</w:document>"""

        fd, src = tempfile.mkstemp(suffix=".docx")
        os.close(fd)
        fd2, dst = tempfile.mkstemp(suffix=".docx")
        os.close(fd2)
        fd3, dst2 = tempfile.mkstemp(suffix=".docx")
        os.close(fd3)
        try:
            with zipfile.ZipFile(src, "w") as z:
                z.writestr(
                    "[Content_Types].xml",
                    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
                )
                z.writestr("word/styles.xml", styles)
                z.writestr("word/document.xml", complex_doc)
                z.writestr(
                    "word/header1.xml",
                    f'<?xml version="1.0"?><w:hdr xmlns:w="{W}"><w:p><w:r><w:t>页眉 $h$</w:t></w:r></w:p></w:hdr>',
                )
                z.writestr(
                    "word/footnotes.xml",
                    f'<?xml version="1.0"?><w:footnotes xmlns:w="{W}"><w:footnote w:id="1">'
                    f'<w:p><w:r><w:t>脚注 $f$</w:t></w:r></w:p></w:footnote></w:footnotes>',
                )

            pre = inspect_docx(src)
            self.assertEqual(pre["chapters_detected"], ["1", "2", "A"])
            self.assertEqual(pre["code_paragraphs_skipped"], 1)
            self.assertEqual(pre["textbox_equations"]["latex"], 1)
            self.assertEqual(pre["header_footer_equations"]["headers_latex"], 1)
            self.assertEqual(pre["notes_equations"]["footnotes_latex"], 1)
            self.assertGreaterEqual(pre["exact_spacing_equations"], 4)

            with mock.patch("docx2mathtype.fallback_omml._load_mml2omml_xsl", return_value=None):
                rep = run_pipeline(
                    src,
                    dst,
                    use_offline=True,
                    chapters=True,
                    number_style="dot",
                    auto_number=True,
                )
            self.assertTrue(rep["ok"], rep)
            self.assertEqual(rep["validation"]["exact_spacing_equations"], 0)
            self.assertEqual(rep["validation"]["text_numbers"], ["2.1", "2.2", "2.3", "A.1"])
            with zipfile.ZipFile(dst) as z:
                out_xml = z.read("word/document.xml").decode("utf-8")
            self.assertIn("export PATH=$HOME/bin:$PATH", out_xml)
            self.assertIn("依据式 (2.2)-(2.3)", out_xml)
            self.assertIn("由方程 (2.2)-(A.1) 得最终结论。", out_xml)

            # Simulate Agent incremental revision: insert a new numbered equation in Chapter 2
            with zipfile.ZipFile(dst) as zin:
                items = {n: zin.read(n) for n in zin.namelist()}
            root = etree.fromstring(items["word/document.xml"])
            body = root.find(f"{{{W}}}body")
            # Insert right before Appendix A heading
            for idx, el in enumerate(list(body)):
                txt = "".join(t.text or "" for t in el.iter(f"{{{W}}}t"))
                if "附录 A" in txt:
                    new_p = etree.fromstring(
                        f'<w:p xmlns:w="{W}"><w:r><w:t>$$Q = I^2 R$$ (99)</w:t></w:r></w:p>'
                    )
                    body.insert(idx, new_p)
                    break
            items["word/document.xml"] = etree.tostring(
                root, xml_declaration=True, encoding="UTF-8", standalone=True
            )
            with zipfile.ZipFile(dst, "w") as zout:
                for k, v in items.items():
                    zout.writestr(k, v)

            with mock.patch("docx2mathtype.fallback_omml._load_mml2omml_xsl", return_value=None):
                rep2 = run_pipeline(
                    dst,
                    dst2,
                    use_offline=True,
                    chapters=True,
                    number_style="dot",
                )
            self.assertTrue(rep2["ok"], rep2)
            self.assertEqual(rep2["validation"]["text_numbers"], ["2.1", "2.2", "2.3", "2.4", "A.1"])
        finally:
            for p in (src, dst, dst2):
                if os.path.exists(p):
                    os.remove(p)

    def test_word_mode_table_transplant_routing(self):
        from test_table_transplant import _fake_word_render, _make_target_docx

        src = _make_target_docx()
        fd, dst = tempfile.mkstemp(suffix=".docx")
        os.close(fd)
        calls = []

        def fake_ps(in_docx, out_docx, **_kw):
            calls.append((in_docx, out_docx))
            if len(calls) == 1:
                import shutil

                shutil.copy2(in_docx, out_docx)
                return {"ok": True, "converted": 0, "failed": 0, "skipped_in_table": 2}
            return _fake_word_render(in_docx, out_docx)

        try:
            with (
                mock.patch("docx2mathtype.cli.sys.platform", "win32"),
                mock.patch("docx2mathtype.cli._run_ps_convert", side_effect=fake_ps),
            ):
                rep = run_pipeline(src, dst, use_offline=False, table_mode="transplant")

            self.assertTrue(rep["ok"], rep)
            self.assertEqual(len(calls), 2)
            self.assertEqual(rep["steps"]["table_transplant"]["transplanted"], 2)
            self.assertNotIn("offline_tables", rep["steps"])
            self.assertEqual(rep["validation"]["mathtype_objects"], 3)
            self.assertEqual(rep["validation"]["missing_previews"], 0)
        finally:
            for p in (src, dst):
                if os.path.exists(p):
                    os.remove(p)

    def test_word_mode_nested_cjk_routes_to_offline_without_mojibake(self):
        fd, src = tempfile.mkstemp(suffix=".docx")
        os.close(fd)
        fd2, dst = tempfile.mkstemp(suffix=".docx")
        os.close(fd2)
        cjk_doc = (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<w:document xmlns:w="{W}"><w:body>'
            r'<w:p><w:r><w:t>$P_{\text{总}} = \frac{\text{输出}}{\text{输入}}$</w:t></w:r></w:p>'
            r'<w:p><w:r><w:t>$$\begin{cases} x^2, &amp; \text{若 } x \ge 0 \\ 0, &amp; \text{其他} \end{cases}$$</w:t></w:r></w:p>'
            '</w:body></w:document>'
        )
        seen_skip_cjk = []

        def fake_ps(in_docx, out_docx, **kw):
            import shutil

            seen_skip_cjk.append(kw.get("skip_cjk"))
            shutil.copy2(in_docx, out_docx)
            return {"ok": True, "converted": 0, "failed": 0, "skipped_in_table": 0, "skipped_cjk": 2}

        try:
            with zipfile.ZipFile(src, "w") as z:
                z.writestr(
                    "[Content_Types].xml",
                    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
                )
                z.writestr("word/document.xml", cjk_doc)

            with (
                mock.patch("docx2mathtype.cli.sys.platform", "win32"),
                mock.patch("docx2mathtype.cli._run_ps_convert", side_effect=fake_ps),
                mock.patch("docx2mathtype.fallback_omml._load_mml2omml_xsl", return_value=None),
            ):
                rep = run_pipeline(src, dst, use_offline=False, nested_cjk="offline")

            self.assertEqual(seen_skip_cjk, [True])
            self.assertTrue(rep["ok"], rep)
            self.assertIn("nested_cjk_offline", rep["steps"])
            self.assertEqual(rep["validation"]["mathtype_objects"], 2)
            self.assertEqual(rep["validation"]["word_omath"], 0)
            self.assertEqual(rep["validation"]["suspected_mojibake_objects"], 0)
        finally:
            for p in (src, dst):
                if os.path.exists(p):
                    os.remove(p)


if __name__ == "__main__":
    unittest.main()
