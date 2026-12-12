"""Tests for table_transplant (Word donor render -> table-cell OLE transplant)."""

import os
import struct
import tempfile
import unittest
import zipfile

from lxml import etree

from docx2mathtype.table_transplant import (
    build_donor_docx,
    extract_table_formulas,
    transplant_from_donor,
    transplant_table_formulas,
)
from docx2mathtype.validate import validate

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
V = "urn:schemas-microsoft-com:vml"
O = "urn:schemas-microsoft-com:office:office"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"


def _build_black_wmf(text: str = "x") -> bytes:
    header = struct.pack("<HHHIHHI", 1, 9, 0x0300, 0, 0, 0, 0)
    set_color = struct.pack("<IHBBBB", 5, 0x0209, 0, 0, 0, 0)
    raw = text.encode("cp1252")
    padded = raw + (b"\x00" if len(raw) % 2 else b"")
    textout = struct.pack("<IHhhHH", 7 + len(padded) // 2, 0x0a32, 0, 0, len(raw), 0) + padded
    eof = struct.pack("<IH", 3, 0)
    return header + set_color + textout + eof


def _make_target_docx() -> str:
    doc = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{W}" xmlns:r="{R}" xmlns:v="{V}" xmlns:o="{O}" xmlns:mc="{MC}">
  <w:body>
    <w:p>
      <w:r><w:object>
        <v:shape id="_x0000_i1025"><v:imagedata r:id="rId1"/></v:shape>
        <o:OLEObject Type="Embed" ProgID="Equation.DSMT4" ShapeID="_x0000_i1025" ObjectID="_100001" r:id="rId2"/>
      </w:object></w:r>
    </w:p>
    <w:tbl>
      <w:tr>
        <w:tc>
          <w:p>
            <w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">模型 </w:t></w:r>
            <w:r><w:t>$x^2 + 1$</w:t></w:r>
            <w:r><w:t xml:space="preserve"> 价格 $100 到 $200</w:t></w:r>
          </w:p>
        </w:tc>
        <w:tc>
          <w:p>
            <w:r><w:t>\\(\\frac{{a}}{{b}}\\)</w:t></w:r>
          </w:p>
          <w:p>
            <w:pPr><w:pStyle w:val="SourceCode"/></w:pPr>
            <w:r><w:t>echo $HOME $PATH</w:t></w:r>
          </w:p>
        </w:tc>
      </w:tr>
    </w:tbl>
  </w:body>
</w:document>"""

    rels = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="{REL}">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.wmf"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="embeddings/oleObject1.bin"/>
</Relationships>"""

    ct = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        "</Types>"
    )

    fd, path = tempfile.mkstemp(suffix=".docx")
    os.close(fd)
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("[Content_Types].xml", ct)
        z.writestr("word/document.xml", doc)
        z.writestr("word/_rels/document.xml.rels", rels)
        z.writestr("word/media/image1.wmf", _build_black_wmf("body"))
        z.writestr("word/embeddings/oleObject1.bin", b"BODY_OLE")
    return path


def _fake_word_render(donor_in: str, donor_out: str, fail_slots: set[int] | None = None) -> dict:
    """Simulate convert.ps1 turning donor paragraphs into MathType OLE objects with WMF previews."""
    fail_slots = fail_slots or set()
    with zipfile.ZipFile(donor_in) as zin:
        doc_root = etree.fromstring(zin.read("word/document.xml"))
    body = doc_root.find(f"{{{W}}}body")

    out_doc = etree.Element(
        f"{{{W}}}document",
        nsmap={"w": W, "r": R, "v": V, "o": O},
    )
    out_body = etree.SubElement(out_doc, f"{{{W}}}body")
    rels = etree.Element(f"{{{REL}}}Relationships", nsmap={None: REL})

    media_blobs: dict[str, bytes] = {}
    ole_blobs: dict[str, bytes] = {}
    rid_no = 1
    slot = None
    converted = 0
    for p in body.findall(f"{{{W}}}p"):
        txt = "".join(t.text or "" for t in p.iter(f"{{{W}}}t")).strip()
        if txt.startswith("DOCX2MT_SLOT_"):
            slot = int(txt.split("_")[-1])
            p_copy = etree.SubElement(out_body, f"{{{W}}}p")
            r_copy = etree.SubElement(p_copy, f"{{{W}}}r")
            t_copy = etree.SubElement(r_copy, f"{{{W}}}t")
            t_copy.text = txt
            continue
        p_eq = etree.SubElement(out_body, f"{{{W}}}p")
        if slot in fail_slots:
            r_raw = etree.SubElement(p_eq, f"{{{W}}}r")
            t_raw = etree.SubElement(r_raw, f"{{{W}}}t")
            t_raw.text = txt
            continue

        img_rid = f"rId{rid_no}"
        rid_no += 1
        ole_rid = f"rId{rid_no}"
        rid_no += 1
        img_target = f"media/image{slot + 1}.wmf"
        ole_target = f"embeddings/oleObject{slot + 1}.bin"
        media_blobs[f"word/{img_target}"] = _build_black_wmf(f"s{slot}")
        ole_blobs[f"word/{ole_target}"] = f"OLE_SLOT_{slot}".encode("ascii")

        rel1 = etree.SubElement(rels, f"{{{REL}}}Relationship")
        rel1.set("Id", img_rid)
        rel1.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image")
        rel1.set("Target", img_target)

        rel2 = etree.SubElement(rels, f"{{{REL}}}Relationship")
        rel2.set("Id", ole_rid)
        rel2.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject")
        rel2.set("Target", ole_target)

        r_obj = etree.SubElement(p_eq, f"{{{W}}}r")
        rpr = etree.SubElement(r_obj, f"{{{W}}}rPr")
        etree.SubElement(rpr, f"{{{W}}}position", {f"{{{W}}}val": "-6"})
        obj = etree.SubElement(r_obj, f"{{{W}}}object")
        shape = etree.SubElement(obj, f"{{{V}}}shape", {"id": f"_x0000_i{1025 + slot}"})
        etree.SubElement(shape, f"{{{V}}}imagedata", {f"{{{R}}}id": img_rid})
        etree.SubElement(
            obj,
            f"{{{O}}}OLEObject",
            {
                "Type": "Embed",
                "ProgID": "Equation.DSMT4",
                "ShapeID": f"_x0000_i{1025 + slot}",
                "ObjectID": f"_{200000 + slot}",
                f"{{{R}}}id": ole_rid,
            },
        )
        converted += 1

    with zipfile.ZipFile(donor_out, "w") as zout:
        zout.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
        )
        zout.writestr(
            "word/document.xml",
            etree.tostring(out_doc, xml_declaration=True, encoding="UTF-8", standalone=True),
        )
        zout.writestr(
            "word/_rels/document.xml.rels",
            etree.tostring(rels, xml_declaration=True, encoding="UTF-8", standalone=True),
        )
        for k, v in media_blobs.items():
            zout.writestr(k, v)
        for k, v in ole_blobs.items():
            zout.writestr(k, v)
    return {"ok": True, "converted": converted, "failed": len(fail_slots)}


class TestTableTransplant(unittest.TestCase):
    def test_extract_and_full_transplant_preserves_formatting_and_passes_validate(self):
        target = _make_target_docx()
        try:
            formulas = extract_table_formulas(target)
            self.assertEqual(len(formulas), 2)
            self.assertEqual(formulas[0]["tex"], "x^2 + 1")
            self.assertEqual(formulas[1]["tex"], r"\frac{a}{b}")

            rep = transplant_table_formulas(target, _fake_word_render)
            self.assertEqual(rep["found"], 2)
            self.assertEqual(rep["transplanted"], 2)
            self.assertEqual(rep["failed"], 0)
            self.assertEqual(rep["ole_files_copied"], 2)
            self.assertEqual(rep["media_files_copied"], 2)

            with zipfile.ZipFile(target) as z:
                names = set(z.namelist())
                self.assertIn("word/embeddings/oleObject_mt1.bin", names)
                self.assertIn("word/embeddings/oleObject_mt2.bin", names)
                self.assertIn("word/media/image_mt1.wmf", names)
                self.assertIn("word/media/image_mt2.wmf", names)
                ct = z.read("[Content_Types].xml").decode("utf-8")
                self.assertIn('Extension="bin"', ct)
                self.assertIn('Extension="wmf"', ct)
                doc_xml = z.read("word/document.xml").decode("utf-8")
                root = etree.fromstring(doc_xml.encode("utf-8"))

            # Baseline <w:position w:val="-6"/> preserved on transplanted runs
            self.assertEqual(len(root.findall(f".//{{{W}}}position")), 2)
            # Bold formatting and currency prose preserved; code block untouched
            self.assertTrue(root.findall(f".//{{{W}}}rPr/{{{W}}}b"))
            self.assertIn("$100 到 $200", doc_xml)
            self.assertIn("echo $HOME $PATH", doc_xml)
            # Unique ShapeIDs and ObjectIDs (no collisions with body _x0000_i1025)
            shape_ids = [el.get("id") for el in root.iter(f"{{{V}}}shape") if el.get("id")]
            self.assertEqual(len(shape_ids), len(set(shape_ids)))

            # Full validation passes with 0 missing previews and 0 red errors!
            val = validate(target)
            self.assertTrue(val["ok"], val)
            self.assertEqual(val["mathtype_objects"], 3)
            self.assertEqual(val["missing_previews"], 0)
            self.assertEqual(val["red_error_objects"], 0)
        finally:
            if os.path.exists(target):
                os.remove(target)

    def test_partial_donor_failure_leaves_failed_formula_intact(self):
        target = _make_target_docx()
        try:
            rep = transplant_table_formulas(
                target, lambda d_in, d_out: _fake_word_render(d_in, d_out, fail_slots={1})
            )
            self.assertEqual(rep["found"], 2)
            self.assertEqual(rep["transplanted"], 1)
            self.assertEqual(rep["failed"], 1)
            with zipfile.ZipFile(target) as z:
                doc_xml = z.read("word/document.xml").decode("utf-8")
            self.assertNotIn("$x^2 + 1$", doc_xml)
            self.assertIn(r"\(\frac{a}{b}\)", doc_xml)
        finally:
            if os.path.exists(target):
                os.remove(target)


if __name__ == "__main__":
    unittest.main()
