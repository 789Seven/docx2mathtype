"""Unit tests for OMML fallback counting, cross-run LaTeX detection, and WMF red errors."""

import os
import struct
import tempfile
import unittest
import zipfile

from docx2mathtype.validate import (
    count_latex_markers,
    count_latex_residue,
    count_omath_outside_fallback,
    validate,
)

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
O = "urn:schemas-microsoft-com:office:office"
V = "urn:schemas-microsoft-com:vml"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _build_wmf(rgb: tuple[int, int, int], text: str) -> bytes:
    """Build a minimal Aldus placeable WMF containing SetTextColor + ExtTextOut."""
    records = []
    # META_SETTEXTCOLOR (0x0209): size = 5 words (header 3 + 2 words RGB)
    records.append(struct.pack("<IHBBBB", 5, 0x0209, rgb[0], rgb[1], rgb[2], 2))
    # META_EXTTEXTOUT (0x0a32): y, x, count, opts, then padded text bytes
    raw_txt = text.encode("cp1252")
    if len(raw_txt) % 2:
        raw_txt_padded = raw_txt + b"\x00"
    else:
        raw_txt_padded = raw_txt
    rsize = 3 + 4 + (len(raw_txt_padded) // 2)
    records.append(
        struct.pack("<IHhhHH", rsize, 0x0A32, 0, 0, len(raw_txt), 0) + raw_txt_padded
    )
    records.append(struct.pack("<IH", 3, 0))  # META_EOF
    body = b"".join(records)
    # Standard WMF header: type(H), hdr_size(H=9 words=18B), ver(H), fileSize(I), numObj(H), maxRec(I), numParams(H)
    std_hdr = struct.pack("<HHHIHIH", 1, 9, 0x0300, 9 + len(body) // 2, 0, 64, 0)
    # Aldus placeable header (22 bytes)
    placeable = struct.pack("<IHHHHHHIH", 0x9AC6CDD7, 0, 0, 0, 100, 100, 1440, 0, 0)
    return placeable + std_hdr + body


def _write_wmf_docx(wmf_bytes: bytes) -> str:
    doc_xml = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W}" xmlns:o="{O}" xmlns:v="{V}" xmlns:r="{R}">'
        f'<w:body><w:p><w:r><w:object>'
        f'<v:shape id="s1"><v:imagedata r:id="rIdImg1"/></v:shape>'
        f'<o:OLEObject Type="Embed" ProgID="Equation.DSMT4"/>'
        f'</w:object></w:r></w:p></w:body></w:document>'
    )
    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rIdImg1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
        'Target="media/image1.wmf"/>'
        '</Relationships>'
    )
    fd, path = tempfile.mkstemp(suffix=".docx")
    os.close(fd)
    with zipfile.ZipFile(path, "w") as z:
        z.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
        )
        z.writestr("word/document.xml", doc_xml)
        z.writestr("word/_rels/document.xml.rels", rels_xml)
        z.writestr("word/media/image1.wmf", wmf_bytes)
    return path


class TestOmathCounting(unittest.TestCase):
    def test_body_omath_counted(self):
        xml = '<w:body><m:oMath><w:r/></m:oMath></w:body>'
        body, fallback = count_omath_outside_fallback(xml)
        self.assertEqual(body, 1)
        self.assertEqual(fallback, 0)

    def test_fallback_omath_not_counted_as_body(self):
        xml = ('<w:body><mc:Fallback><m:oMath/></mc:Fallback>'
               '<m:oMath/></w:body>')
        body, fallback = count_omath_outside_fallback(xml)
        self.assertEqual(body, 1)
        self.assertEqual(fallback, 1)

    def test_prefixed_ns0_fallback_omath_not_counted_as_body(self):
        xml = ('<w:body><ns0:Fallback><ns1:oMath/></ns0:Fallback>'
               '<ns1:oMath/></w:body>')
        body, fallback = count_omath_outside_fallback(xml)
        self.assertEqual(body, 1)
        self.assertEqual(fallback, 1)


class TestLatexDetection(unittest.TestCase):
    def test_split_run_markers_and_bracket_with_nested_root(self):
        xml = f"""<w:document xmlns:w="{W}">
          <w:body>
            <w:p><w:r><w:t>$E=</w:t></w:r><w:r><w:t>mc^2$</w:t></w:r></w:p>
            <w:p><w:r><w:t>\\[\\sqrt[3]{{x}}\\]</w:t></w:r></w:p>
            <w:p><w:r><w:t>\\fr</w:t></w:r><w:r><w:t>ac{{a}}{{b}}</w:t></w:r></w:p>
          </w:body>
        </w:document>"""
        self.assertEqual(count_latex_markers(xml), 2)
        self.assertEqual(count_latex_residue(xml), 1)

    def test_escaped_dollar_ignored(self):
        xml = f'<w:document xmlns:w="{W}"><w:body><w:p><w:r><w:t>price \\$100 to \\$200</w:t></w:r></w:p></w:body></w:document>'
        self.assertEqual(count_latex_markers(xml), 0)


class TestWmfRedErrorDetection(unittest.TestCase):
    def test_black_wmf_passes_validation(self):
        path = _write_wmf_docx(_build_wmf((0, 0, 0), "x+1"))
        try:
            rep = validate(path)
            self.assertTrue(rep["ok"], rep)
            self.assertEqual(rep["red_error_objects"], 0)
        finally:
            os.remove(path)

    def test_red_wmf_fails_validation(self):
        path = _write_wmf_docx(_build_wmf((255, 0, 0), r"\ce"))
        try:
            rep = validate(path)
            self.assertFalse(rep["ok"])
            self.assertEqual(rep["red_error_objects"], 1)
            self.assertEqual(rep["red_error_details"][0]["text"], r"\ce")
            self.assertTrue(any("red error text" in e for e in rep["errors"]))
        finally:
            os.remove(path)


if __name__ == "__main__":
    unittest.main()
