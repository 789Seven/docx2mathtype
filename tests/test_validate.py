"""Unit tests for OMML fallback counting, cross-run LaTeX detection, and WMF red errors."""

import os
import struct
import tempfile
import unittest
import zipfile
import zlib

from docx2mathtype.validate import (
    count_latex_markers,
    count_latex_residue,
    count_omath_outside_fallback,
    inspect_png_red,
    text_equation_numbers,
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


def _build_png(rgb: tuple[int, int, int]) -> bytes:
    """Build a minimal 2x2 8-bit RGB PNG with the given pixel color."""
    def chunk(ctype: bytes, data: bytes) -> bytes:
        crc = zlib.crc32(ctype + data) & 0xFFFFFFFF
        return struct.pack(">I", len(data)) + ctype + data + struct.pack(">I", crc)

    ihdr = struct.pack(">IIBBBBB", 2, 2, 8, 2, 0, 0, 0)
    row = b"\x00" + bytes(rgb) * 2
    idat = zlib.compress(row * 2)
    return b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr) + chunk(b"IDAT", idat) + chunk(b"IEND", b"")


def _write_media_docx(media_name: str, media_bytes: bytes) -> str:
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
        f'<Relationship Id="rIdImg1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
        f'Target="media/{media_name}"/>'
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
        z.writestr(f"word/media/{media_name}", media_bytes)
    return path


def _write_wmf_docx(wmf_bytes: bytes) -> str:
    return _write_media_docx("image1.wmf", wmf_bytes)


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

    def test_currency_prose_not_counted(self):
        xml = (f'<w:document xmlns:w="{W}"><w:body><w:p><w:r>'
               '<w:t>价格 $100 到 $200</w:t></w:r></w:p></w:body></w:document>')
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

    def test_intentional_red_math_warns_without_failing(self):
        path = _write_wmf_docx(_build_wmf((255, 0, 0), "x+1"))
        try:
            rep = validate(path)
            self.assertTrue(rep["ok"], rep)
            self.assertEqual(rep["red_error_objects"], 0)
            self.assertEqual(rep["red_colored_objects"], 1)
            self.assertTrue(any("red-colored" in w for w in rep["warnings"]))
        finally:
            os.remove(path)

    def test_png_preview_red_pixels_detected(self):
        black_path = _write_media_docx("image1.png", _build_png((0, 0, 0)))
        red_path = _write_media_docx("image1.png", _build_png((240, 10, 10)))
        try:
            self.assertTrue(validate(black_path)["ok"])
            rep = validate(red_path)
            self.assertFalse(rep["ok"])
            self.assertEqual(rep["red_error_objects"], 1)
        finally:
            for p in (black_path, red_path):
                if os.path.exists(p):
                    os.remove(p)

    def test_palette_png_is_unchecked_not_clean(self):
        def chunk(ctype: bytes, data: bytes) -> bytes:
            crc = zlib.crc32(ctype + data) & 0xFFFFFFFF
            return struct.pack(">I", len(data)) + ctype + data + struct.pack(">I", crc)

        ihdr = struct.pack(">IIBBBBB", 1, 1, 8, 3, 0, 0, 0)  # palette
        data = b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr) + chunk(b"IEND", b"")
        self.assertIsNone(inspect_png_red(data))
        path = _write_media_docx("image1.png", data)
        try:
            rep = validate(path)
            self.assertTrue(rep["ok"])
            self.assertEqual(rep["missing_previews"], 0)
            self.assertEqual(rep["unsupported_previews"], 1)
            self.assertEqual(rep["unchecked_previews"], 1)
        finally:
            os.remove(path)

    def test_emf_red_text_decoding_separates_error_and_colored(self):
        def build_emf(rgb: tuple[int, int, int], text: str) -> bytes:
            # Minimal valid EMF header (88 bytes) with " EMF" signature at offset 40
            hdr = bytearray(88)
            struct.pack_into("<II", hdr, 0, 1, 88)
            hdr[40:44] = b" EMF"
            # EMR_SETTEXTCOLOR (type=24, size=12)
            set_col = struct.pack("<IIBBBB", 24, 12, rgb[0], rgb[1], rgb[2], 0)
            # EMR_EXTTEXTOUTW (type=84): 52-byte prefix + padded UTF-16LE string at offString=52
            raw_u16 = text.encode("utf-16-le")
            pad = (-len(raw_u16)) % 4
            rec_size = 52 + len(raw_u16) + pad
            eto = bytearray(rec_size)
            struct.pack_into("<II", eto, 0, 84, rec_size)
            struct.pack_into("<II", eto, 44, len(text), 52)
            eto[52:52 + len(raw_u16)] = raw_u16
            eof = struct.pack("<II", 14, 20) + b"\x00" * 12
            return bytes(hdr) + set_col + bytes(eto) + eof

        err_path = _write_media_docx("image1.emf", build_emf((255, 0, 0), r"\ce"))
        col_path = _write_media_docx("image1.emf", build_emf((255, 0, 0), "x+1"))
        try:
            rep_err = validate(err_path)
            self.assertFalse(rep_err["ok"])
            self.assertEqual(rep_err["red_error_objects"], 1)
            self.assertEqual(rep_err["red_error_details"][0]["text"], r"\ce")

            rep_col = validate(col_path)
            self.assertTrue(rep_col["ok"], rep_col)
            self.assertEqual(rep_col["red_error_objects"], 0)
            self.assertEqual(rep_col["red_colored_objects"], 1)
        finally:
            for p in (err_path, col_path):
                if os.path.exists(p):
                    os.remove(p)

    def test_footnotes_unconverted_equations_emit_warning(self):
        path = _write_wmf_docx(_build_wmf((0, 0, 0), "x"))
        try:
            with zipfile.ZipFile(path, "a") as z:
                z.writestr(
                    "word/footnotes.xml",
                    f'<?xml version="1.0" encoding="UTF-8"?>'
                    f'<w:footnotes xmlns:w="{W}"><w:footnote w:id="1">'
                    f'<w:p><w:r><w:t>附注 $a+b$</w:t></w:r></w:p></w:footnote></w:footnotes>',
                )
            rep = validate(path)
            self.assertTrue(rep["ok"], rep)
            self.assertEqual(rep["notes_equations"]["footnotes_latex"], 1)
            self.assertTrue(any("footnotes/endnotes" in w for w in rep["warnings"]))
        finally:
            os.remove(path)

    def test_text_equation_numbers_ignores_inline_prose(self):
        xml = (
            f'<w:document xmlns:w="{W}"><w:body>'
            '<w:p><w:r><w:object/></w:r><w:r><w:tab/><w:t>(1)</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>说明 </w:t></w:r><w:r><w:object/></w:r><w:r><w:t> 见条目 (1)</w:t></w:r></w:p>'
            '</w:body></w:document>'
        )
        self.assertEqual(text_equation_numbers(xml), ["1"])

    def test_dot_and_appendix_numbers_plus_textbox_header_exact_spacing_and_code_block(self):
        from docx2mathtype.validate import check_text_numbers, count_latex_markers

        self.assertEqual(check_text_numbers(["1.1", "2.1", "2.2", "A.1", "B.1"]), [])
        self.assertTrue(check_text_numbers(["1-1", "2.1"]))
        self.assertTrue(check_text_numbers(["A-1", "1-1"]))

        code_xml = (
            f'<w:document xmlns:w="{W}"><w:body>'
            '<w:p><w:pPr><w:pStyle w:val="SourceCode"/></w:pPr><w:r><w:t>$HOME $PATH</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>残留 \\(x+1\\)</w:t></w:r></w:p>'
            '</w:body></w:document>'
        )
        self.assertEqual(count_latex_markers(code_xml), 1)

        path = _write_wmf_docx(_build_wmf((0, 0, 0), "x"))
        try:
            with zipfile.ZipFile(path) as zin:
                items = {n: zin.read(n) for n in zin.namelist()}
            doc = items["word/document.xml"].decode("utf-8")
            doc = doc.replace(
                "<w:p><w:r><w:object>",
                '<w:p><w:pPr><w:spacing w:line="400" w:lineRule="exact"/></w:pPr><w:r><w:object>',
            )
            doc = doc.replace(
                "</w:body>",
                '<w:p><w:r><w:drawing><w:txbxContent><w:p><w:r><w:t>框内 $z=1$</w:t></w:r></w:p></w:txbxContent></w:drawing></w:r></w:p></w:body>',
            )
            items["word/document.xml"] = doc.encode("utf-8")
            items["word/header1.xml"] = (
                f'<?xml version="1.0" encoding="UTF-8"?>'
                f'<w:hdr xmlns:w="{W}"><w:p><w:r><w:t>页眉 \\(h=0\\)</w:t></w:r></w:p></w:hdr>'
            ).encode("utf-8")
            with zipfile.ZipFile(path, "w") as zout:
                for k, v in items.items():
                    zout.writestr(k, v)

            rep = validate(path)
            self.assertTrue(rep["ok"], rep)
            self.assertEqual(rep["exact_spacing_equations"], 1)
            self.assertEqual(rep["textbox_equations"]["latex"], 1)
            self.assertEqual(rep["header_footer_equations"]["headers_latex"], 1)
            self.assertTrue(any("exact line spacing" in w for w in rep["warnings"]))
            self.assertTrue(any("text boxes" in w for w in rep["warnings"]))
            self.assertTrue(any("headers/footers" in w for w in rep["warnings"]))
        finally:
            os.remove(path)

    def test_wmf_mojibake_detector_distinguishes_text_font_from_symbol_font(self):
        from docx2mathtype.validate import inspect_wmf_mojibake

        def build_font_wmf(face: str, raw_bytes: bytes) -> bytes:
            header = struct.pack("<HHHIHHI", 1, 9, 0x0300, 0, 0, 0, 0)
            face_b = face.encode("cp1252") + b"\x00"
            if len(face_b) % 2:
                face_b += b"\x00"
            create_font = struct.pack("<IH", 3 + 9 + len(face_b) // 2, 0x02fb) + (b"\x00" * 18) + face_b
            select_font = struct.pack("<IHH", 4, 0x012d, 0)
            padded = raw_bytes + (b"\x00" if len(raw_bytes) % 2 else b"")
            textout = struct.pack("<IHhhHH", 7 + len(padded) // 2, 0x0a32, 0, 0, len(raw_bytes), 0) + padded
            eof = struct.pack("<IH", 3, 0)
            return header + create_font + select_font + textout + eof

        # GBK bytes of "输出" in Times New Roman -> detected as mojibake
        gbk_bytes = "总输出".encode("gbk")
        self.assertIsNotNone(inspect_wmf_mojibake(build_font_wmf("Times New Roman", gbk_bytes)))
        # Same high-bit bytes in Symbol font (extensible brackets) -> NOT mojibake
        self.assertIsNone(inspect_wmf_mojibake(build_font_wmf("Symbol", b"\xe9\xf9\xea\xfa\xeb\xfb")))
        # CJK system font name encoded in GBK ("宋体") drawing math fence glyphs -> NOT mojibake
        header = struct.pack("<HHHIHHI", 1, 9, 0x0300, 0, 0, 0, 0)
        face_gbk = "宋体".encode("gbk") + b"\x00"
        if len(face_gbk) % 2:
            face_gbk += b"\x00"
        create_cjk = struct.pack("<IH", 3 + 9 + len(face_gbk) // 2, 0x02fb) + (b"\x00" * 18) + face_gbk
        select_0 = struct.pack("<IHH", 4, 0x012d, 0)
        raw_fence = b"\xa1\xac\xa1\xac"
        textout_cjk = struct.pack("<IHhhHH", 7 + len(raw_fence) // 2, 0x0a32, 0, 0, len(raw_fence), 0) + raw_fence
        eof = struct.pack("<IH", 3, 0)
        self.assertIsNone(inspect_wmf_mojibake(header + create_cjk + select_0 + textout_cjk + eof))
        # Repeated single accented glyph (e.g. repeated symbol glyph) -> NOT mojibake
        self.assertIsNone(inspect_wmf_mojibake(build_font_wmf("Times New Roman", b"\xe8\xe8\xe8\xe8")))


if __name__ == "__main__":
    unittest.main()
