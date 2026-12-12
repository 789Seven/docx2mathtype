"""Unit tests for mt_prefs (.eqp, docProps/custom.xml, MTEF) and enhanced offline CJK/bigop encoding."""

import os
import struct
import tempfile
import unittest
import zipfile
from unittest import mock

from docx2mathtype import mt_prefs, offline

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"

MIN_DOC = (
    f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    f'<w:document xmlns:w="{W}" xmlns:m="{M}"><w:body>{{body}}</w:body></w:document>'
)
MIN_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
    '</Relationships>'
)
MIN_CT = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    '</Types>'
)


def _make_docx(body: str) -> str:
    fd, path = tempfile.mkstemp(suffix=".docx")
    os.close(fd)
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("[Content_Types].xml", MIN_CT)
        z.writestr("_rels/.rels", MIN_RELS)
        z.writestr("word/document.xml", MIN_DOC.format(body=body))
    return path


class TestMtPrefsAndOfflineMtef(unittest.TestCase):
    def test_apply_font_size_to_eqp_scales_absolute_sub_sizes_and_ensures_textfe(self):
        ini = (
            "[Styles]\nText=Times New Roman\nTextFE=\n\n"
            "[Sizes]\nFull=10.5 pt\nScript=7 pt\nScriptScript=5 pt\nSymbol=18 pt\nSubSymbol=12 pt\n"
        )
        out = mt_prefs.apply_font_size_to_eqp(ini, 14.0)
        cp = mt_prefs.parse_eqp(out)
        self.assertEqual(cp.get("Sizes", "Full"), "14 pt")
        self.assertEqual(cp.get("Sizes", "Script"), "58 %")
        self.assertEqual(cp.get("Sizes", "ScriptScript"), "42 %")
        self.assertEqual(cp.get("Sizes", "Symbol"), "150 %")
        self.assertEqual(cp.get("Sizes", "SubSymbol"), "100 %")
        self.assertEqual(cp.get("Styles", "TextFE"), "宋体")

    def test_docx_mt_prefs_chunked_roundtrip_and_donor_copy(self):
        src = _make_docx("<w:p><w:r><w:t>doc</w:t></w:r></w:p>")
        dst = _make_docx("<w:p><w:r><w:t>donor</w:t></w:r></w:p>")
        try:
            long_prefs = mt_prefs.apply_font_size_to_eqp(mt_prefs._FALLBACK_BASE_EQP, 11.5)
            self.assertGreater(len(long_prefs), 300)
            mt_prefs.write_docx_mt_prefs(src, long_prefs, source_label="custom11.5.eqp")

            has_doc, extracted = mt_prefs.extract_docx_mt_prefs(src)
            self.assertTrue(has_doc)
            self.assertEqual(extracted, long_prefs)

            # Copy into donor docx
            copied = mt_prefs.copy_docx_mt_prefs(src, dst)
            self.assertTrue(copied)
            has_dst, dst_extracted = mt_prefs.extract_docx_mt_prefs(dst)
            self.assertTrue(has_dst)
            self.assertEqual(dst_extracted, long_prefs)
        finally:
            for p in (src, dst):
                if os.path.exists(p):
                    os.remove(p)

    def test_offline_enhanced_mtef_cjk_textfe_centered_sum_and_custom_font_size(self):
        body = (
            r'<w:p><w:r><w:t>$$\text{效率} = \sum_{i=1}^{n} \frac{\text{输出}_i}{\text{输入}_i}$$</w:t></w:r></w:p>'
        )
        path = _make_docx(body)
        try:
            with mock.patch("docx2mathtype.fallback_omml._load_mml2omml_xsl", return_value=None):
                rep = offline.offline_convert(path, font_size=14.0)
            self.assertEqual(rep["omml_converted"], 1)
            self.assertEqual(rep["font_size_pt"], 14.0)

            with zipfile.ZipFile(path) as z:
                bins = [n for n in z.namelist() if n.startswith("word/embeddings/")]
                self.assertEqual(len(bins), 1)
                cfb = z.read(bins[0])

            mtef = mt_prefs.extract_mtef_from_ole(cfb)
            self.assertIsNotNone(mtef)
            # 14.0 pt * 32 = 448 = 0x01C0 -> SIZE record 0x09 0x65 0xC0 0x01
            self.assertIn(bytes([0x09, 0x65, 0xC0, 0x01]), mtef)
            # Centered tmSUM template header: TMPL(0x03) opts(0x00) tmSUM(0x10) var(0x70) tmpl_opts(0x00)
            self.assertIn(bytes([0x03, 0x00, 0x10, 0x70, 0x00]), mtef)
            # Chinese '效' (U+6548) encoded with TF_TEXT_FE=12 -> typeface byte 12+128 = 0x8C
            self.assertIn(bytes([0x02, 0x00, 12 + 128]) + struct.pack("<H", ord("效")), mtef)
            # Stripping explicit size record removes 0x09 0x65 C0 01 cleanly
            stripped = mt_prefs._strip_explicit_mtef_size(mtef)
            self.assertNotIn(bytes([0x09, 0x65, 0xC0, 0x01]), stripped)
            # Genuine Equation.DSMT4 CLSID & CompObj must be inside OLE CFB (never Equation.3)
            self.assertIn(mt_prefs._DSMT4_CLSID, cfb)
            self.assertIn(b"Equation.DSMT4", cfb)
        finally:
            os.remove(path)

    def test_offline_tmsup_slot_order_and_subscript_full_size_reset(self):
        body = r'<w:p><w:r><w:t>$P_{\text{总}} = \frac{U^2}{R}$</w:t></w:r></w:p>'
        path = _make_docx(body)
        try:
            with mock.patch("docx2mathtype.fallback_omml._load_mml2omml_xsl", return_value=None):
                rep = offline.offline_convert(path, font_size=12.0)
            self.assertEqual(rep["omml_converted"], 1)
            with zipfile.ZipFile(path) as z:
                cfb = z.read([n for n in z.namelist() if n.startswith("word/embeddings/")][0])
            mtef = mt_prefs.extract_mtef_from_ole(cfb)
            self.assertIsNotNone(mtef)
            # tmSUP (0x1C) must put NULL line (0x01 0x01) in slot 1 before superscript line (0x01 0x00)
            self.assertIn(bytes([0x03, 0x00, 0x1C, 0x00, 0x00, 0x0B, 0x01, 0x01, 0x01, 0x00]), mtef)
            # tmSUB (0x1B) must be followed by FULL (0x0A) after END so '=' stays full size
            sub_idx = mtef.find(bytes([0x03, 0x00, 0x1B, 0x00, 0x00]))
            self.assertGreater(sub_idx, 0)
            eq_idx = mtef.find(bytes([0x02, 0x04, 6 + 128, ord("="), 0x00, 0x3D]), sub_idx)
            self.assertGreater(eq_idx, sub_idx)
            self.assertEqual(mtef[eq_idx - 1], 0x0A)  # FULL reset right before '='
        finally:
            os.remove(path)

    def test_ensure_wmf_window_ext_injects_missing_org_and_ext(self):
        # Minimal placeable WMF lacking META_SETWINDOWORG / META_SETWINDOWEXT
        rec_bk = struct.pack("<IHH", 5, 0x0102, 1) + b"\x00\x00"
        rec_eof = struct.pack("<IH", 3, 0)
        body = rec_bk + rec_eof
        std_hdr = struct.pack("<HHHIHIH", 1, 9, 0x0300, 9 + len(body) // 2, 0, 5, 0)
        aldus = struct.pack("<IhhhhHHIH", 0x9AC6CDD7, 0, 0, 0, 640, 320, 2304, 0, 0)
        raw_wmf = aldus + std_hdr + body

        fixed = mt_prefs._ensure_wmf_window_ext(raw_wmf)
        self.assertEqual(len(fixed), len(raw_wmf) + 20)
        # Idempotent on second call
        self.assertEqual(mt_prefs._ensure_wmf_window_ext(fixed), fixed)
        # Standard header fileSize increased by 10 words
        old_words = struct.unpack_from("<I", raw_wmf, 22 + 6)[0]
        new_words = struct.unpack_from("<I", fixed, 22 + 6)[0]
        self.assertEqual(new_words, old_words + 10)
        # Contains META_SETWINDOWORG (0x020b) and META_SETWINDOWEXT (0x020c)
        self.assertIn(struct.pack("<IHhh", 5, 0x020B, 0, 0), fixed)
        self.assertIn(struct.pack("<IHhh", 5, 0x020C, 320, 640), fixed)

    def test_offline_mtef_embell_accents_matrix_fences_symbol_enc8_and_integral(self):
        body = (
            r'<w:p><w:r><w:t>$x$</w:t></w:r></w:p>'
            r'<w:p><w:r><w:t>$$(M+m)\ddot{x} + ml\ddot{\theta}\cos\theta - b\dot{x} = F$$</w:t></w:r></w:p>'
            r'<w:p><w:r><w:t>$$\mathbf{A} = \begin{bmatrix} 0 &amp; 1 \\ -2 &amp; 3 \end{bmatrix}$$</w:t></w:r></w:p>'
            r'<w:p><w:r><w:t>$$u = \begin{cases} a, &amp; x \ge 0 \\ -b, &amp; x &lt; 0 \end{cases}$$</w:t></w:r></w:p>'
            r'<w:p><w:r><w:t>$$J = \int_0^\infty x^{\top} \mathcal{C} dt$$</w:t></w:r></w:p>'
        )
        path = _make_docx(body)
        try:
            with mock.patch("docx2mathtype.fallback_omml._load_mml2omml_xsl", return_value=None):
                rep = offline.offline_convert(path, font_size=10.0, omml_font_size=10.0)
            self.assertEqual(rep["omml_converted"], 5)

            with zipfile.ZipFile(path) as z:
                doc_xml = z.read("word/document.xml").decode("utf-8")
                mtefs = [
                    mt_prefs.extract_mtef_from_ole(z.read(f"word/embeddings/oleObject{i}.bin"))
                    for i in range(1, 6)
                ]

            # 1. Proportional <v:shape>: inline $x$ is compact (not hardcoded 72.0pt x 36.0pt)
            self.assertNotIn("width:72.0pt;height:36.0pt", doc_xml)
            # Explicit omml_font_size=10.0 stamps w:sz="20" into mc:Fallback OMML
            self.assertIn('w:sz w:val="20"', doc_xml)

            # 2. Accents use MTEF EMBELL (0x06): \ddot{x} -> 02 01 83 78 00 06 00 03 00
            m_acc = mtefs[1]
            self.assertIn(bytes([0x02, 0x01, 3 + 128, ord("x"), 0x00, 0x06, 0x00, 3, 0x00]), m_acc)
            # \ddot{\theta} with Symbol enc8 (0x71) + EMBELL emb2DOT (3)
            self.assertIn(bytes([0x02, 0x05, 4 + 128, 0xB8, 0x03, 0x71, 0x06, 0x00, 3, 0x00]), m_acc)
            # Minus sign U+2212 includes Symbol enc8 = 0x2D (no missing-glyph diamond)
            self.assertIn(bytes([0x02, 0x04, 6 + 128, 0x12, 0x22, 0x2D]), m_acc)

            # 3. 2x2 bmatrix uses tmBRACK (0x03, var=0x03) + MATRIX (0x05, 2x2) + expanding '['/']'
            m_mat = mtefs[2]
            self.assertIn(bytes([0x03, 0x00, 0x03, 0x03, 0x00]), m_mat)
            self.assertIn(bytes([0x05, 0x00, 0x01, 0x01, 0x01, 2, 2, 0x00, 0x00]), m_mat)
            self.assertIn(bytes([0x02, 0x00, 22 + 128, ord("["), 0x00]), m_mat)
            self.assertIn(bytes([0x02, 0x00, 22 + 128, ord("]"), 0x00]), m_mat)
            # Matrix cell '3' must be preserved (not dropped by <m:mc> bug)
            self.assertIn(bytes([0x02, 0x00, 8 + 128, ord("3"), 0x00]), m_mat)

            # 4. cases uses left-only tmBRACE (0x02, var=0x01) + left-aligned MATRIX (h_just=0) + >= (enc8 0xB3)
            m_cases = mtefs[3]
            self.assertIn(bytes([0x03, 0x00, 0x02, 0x01, 0x00]), m_cases)
            self.assertIn(bytes([0x05, 0x00, 0x01, 0x00, 0x01, 2, 2, 0x00, 0x00]), m_cases)
            self.assertIn(bytes([0x02, 0x04, 6 + 128, 0x65, 0x22, 0xB3]), m_cases)

            # 5. Integral uses tmINTEG (0x0F, var=0x31 = tvINT_1|LOWER|UPPER) + ∞ (enc8 0xA5) + \mathcal{C} preserved
            m_int = mtefs[4]
            self.assertIn(bytes([0x03, 0x00, 0x0F, 0x31, 0x00]), m_int)
            self.assertIn(bytes([0x02, 0x04, 6 + 128, 0x1E, 0x22, 0xA5]), m_int)
            self.assertIn(bytes([0x02, 0x00, 3 + 128, ord("C"), 0x00]), m_int)
        finally:
            os.remove(path)


if __name__ == "__main__":
    unittest.main()
