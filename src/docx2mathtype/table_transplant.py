"""Render table-cell formulas via Word + MathType in a donor docx and transplant OLE objects.

MathType's ``MTCommand_TeXToggle`` often throws "Value out of range" when
invoked directly inside Word table cells (``<w:tc>``).  Instead of degrading
every table formula to linearized offline OMML->OLE without a WMF preview,
this module:

  1. extracts all LaTeX formulas from table cells (preserving surrounding text,
     run formatting, bookmarks, and existing objects);
  2. writes them into normal body paragraphs of a temporary donor ``.docx``
     separated by unique slot markers (``DOCX2MT_SLOT_<k>``);
  3. runs ``convert.ps1`` (Word + real MathType) on the donor document so every
     table formula gets genuine MathType typesetting and a WMF preview;
  4. transplants each rendered ``<w:r>`` (including its ``<w:rPr>`` baseline
     position and ``<w:object>``), along with its ``embeddings/*.bin``,
     ``media/*`` preview, relationship entries, and content types, back into
     the exact table-cell positions in the target document with collision-free
     IDs.

Any individual formula that fails to render in the donor document is left
intact so the offline converter can seamlessly fill leftovers.
"""

from __future__ import annotations

import copy
import os
import posixpath
import re
import shutil
import tempfile
import zipfile
from typing import Callable

from lxml import etree

from . import mt_prefs
from .io_utils import (
    FORMULA_RE,
    O_NS,
    R_NS,
    REL_NS,
    V_NS,
    W_NS,
    XML_SPACE,
    collect_style_metadata,
    in_mc_fallback,
    is_code_paragraph,
    is_in_table,
    is_likely_currency,
    is_mathtype_object,
    local_name,
    para_w_text,
    read_docx_items,
    write_docx_atomic,
)

W = W_NS
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
SLOT_PREFIX = "DOCX2MT_SLOT_"
_SLOT_RE = re.compile(r"^DOCX2MT_SLOT_(\d+)$")
_CJK_CHAR_RE = re.compile(r"[\u4e00-\u9fa5]")

_CONTENT_TYPES_BY_EXT = {
    "bin": "application/vnd.openxmlformats-officedocument.oleObject",
    "wmf": "image/x-wmf",
    "emf": "image/x-emf",
    "png": "image/png",
    "jpg": "image/jpeg",
    "jpeg": "image/jpeg",
}

_MINIMAL_CONTENT_TYPES = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/word/document.xml" '
    'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    "</Types>"
)

_MINIMAL_ROOT_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" '
    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
    'Target="word/document.xml"/>'
    "</Relationships>"
)

_MINIMAL_DOC_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>'
)


def _is_pure_text_run(el) -> bool:
    if el.tag != f"{{{W}}}r":
        return False
    allowed = {f"{{{W}}}rPr", f"{{{W}}}t", f"{{{W}}}tab"}
    for child in el:
        if child.tag not in allowed:
            return False
    return el.find(f"{{{W}}}t") is not None


def _run_text(r) -> str:
    parts = []
    for child in r:
        if child.tag == f"{{{W}}}t":
            parts.append(child.text or "")
        elif child.tag == f"{{{W}}}tab":
            parts.append("\t")
    return "".join(parts)


def _run_spans(runs):
    spans = []
    pos = 0
    for r in runs:
        rt = _run_text(r)
        spans.append((r, pos, pos + len(rt)))
        pos += len(rt)
    return spans


def _make_text_run(text: str, rpr=None):
    r = etree.Element(f"{{{W}}}r")
    if rpr is not None:
        r.append(copy.deepcopy(rpr))
    parts = text.split("\t")
    for idx, part in enumerate(parts):
        if idx:
            etree.SubElement(r, f"{{{W}}}tab")
        if part:
            t = etree.SubElement(r, f"{{{W}}}t")
            t.set(XML_SPACE, "preserve")
            t.text = part
    return r


def _text_nodes_for_slice(runs, spans, start: int, end: int):
    nodes = []
    for r, r_start, r_end in spans:
        a = max(start, r_start)
        b = min(end, r_end)
        if a < b:
            txt = _run_text(r)[a - r_start:b - r_start]
            if txt:
                nodes.append(_make_text_run(txt, r.find(f"{{{W}}}rPr")))
    return nodes


def _iter_table_formula_groups(root, style_meta: dict, *, skip_cjk: bool = False):
    """Yield ``(para, runs, full, valid, skipped_cjk)`` deterministically for table formulas."""
    ignorable = {f"{{{W}}}proofErr"}
    for para in root.iter(f"{{{W}}}p"):
        if in_mc_fallback(para) or not is_in_table(para):
            continue
        if is_code_paragraph(para, style_meta):
            continue
        groups: list[list[etree._Element]] = []
        current: list[etree._Element] = []
        for child in list(para):
            if child.tag in ignorable:
                continue
            if _is_pure_text_run(child):
                current.append(child)
            else:
                if current:
                    groups.append(current)
                    current = []
        if current:
            groups.append(current)

        for runs in groups:
            full = "".join(_run_text(r) for r in runs)
            if "$" not in full and "\\[" not in full and "\\(" not in full:
                continue
            valid = []
            skipped_cjk = 0
            for m in FORMULA_RE.finditer(full):
                display = m.group(1) is not None or m.group(2) is not None
                is_paren_inline = m.group(3) is not None
                raw_tex = m.group(1) or m.group(2) or m.group(3) or m.group(4) or ""
                if not display and not is_paren_inline and is_likely_currency(raw_tex):
                    continue
                tex = raw_tex.strip()
                if not tex:
                    continue
                if skip_cjk and _CJK_CHAR_RE.search(tex):
                    skipped_cjk += 1
                    continue
                valid.append((m, display, tex))
            if valid or skipped_cjk:
                yield para, runs, full, valid, skipped_cjk


def extract_table_formulas(docx: str, *, skip_cjk: bool = False) -> list[dict]:
    """Return ordered descriptors of all LaTeX formulas inside table cells."""
    items = read_docx_items(docx)
    style_meta = collect_style_metadata(items)
    root = etree.fromstring(items["word/document.xml"])
    out: list[dict] = []
    for _para, _runs, _full, valid, _skip in _iter_table_formula_groups(
        root, style_meta, skip_cjk=skip_cjk
    ):
        for _m, display, tex in valid:
            out.append({"slot": len(out), "display": display, "tex": tex})
    return out


def build_donor_docx(formulas: list[dict], dst: str) -> str:
    """Write a minimal .docx with each table formula placed in its own body paragraph."""
    doc_el = etree.Element(f"{{{W}}}document", nsmap={"w": W})
    body = etree.SubElement(doc_el, f"{{{W}}}body")
    for idx, item in enumerate(formulas):
        p_mark = etree.SubElement(body, f"{{{W}}}p")
        r_mark = etree.SubElement(p_mark, f"{{{W}}}r")
        t_mark = etree.SubElement(r_mark, f"{{{W}}}t")
        t_mark.text = f"{SLOT_PREFIX}{idx}"

        marker = f"\\[{item['tex']}\\]" if item["display"] else f"${item['tex']}$"
        p_eq = etree.SubElement(body, f"{{{W}}}p")
        r_eq = etree.SubElement(p_eq, f"{{{W}}}r")
        t_eq = etree.SubElement(r_eq, f"{{{W}}}t")
        t_eq.set(XML_SPACE, "preserve")
        t_eq.text = marker

    etree.SubElement(body, f"{{{W}}}sectPr")
    doc_xml = etree.tostring(doc_el, xml_declaration=True, encoding="UTF-8", standalone=True)

    abs_dst = os.path.abspath(dst)
    os.makedirs(os.path.dirname(abs_dst) or ".", exist_ok=True)
    with zipfile.ZipFile(abs_dst, "w", zipfile.ZIP_DEFLATED) as zout:
        zout.writestr("[Content_Types].xml", _MINIMAL_CONTENT_TYPES.encode("utf-8"))
        zout.writestr("_rels/.rels", _MINIMAL_ROOT_RELS.encode("utf-8"))
        zout.writestr("word/_rels/document.xml.rels", _MINIMAL_DOC_RELS.encode("utf-8"))
        zout.writestr("word/document.xml", doc_xml)
    return abs_dst


def _parse_rels(rels_bytes: bytes | None) -> tuple[etree._Element, dict[str, dict]]:
    if rels_bytes:
        rels_root = etree.fromstring(rels_bytes)
    else:
        rels_root = etree.Element(f"{{{REL_NS}}}Relationships", nsmap={None: REL_NS})
    rel_map: dict[str, dict] = {}
    for rel in rels_root.findall(f"{{{REL_NS}}}Relationship"):
        rid = rel.get("Id")
        if rid:
            rel_map[rid] = {
                "type": rel.get("Type") or "",
                "target": rel.get("Target") or "",
                "target_mode": rel.get("TargetMode"),
            }
    return rels_root, rel_map


def _next_rid_counter(rel_map: dict[str, dict]) -> int:
    hi = 0
    for rid in rel_map:
        m = re.match(r"^rId(\d+)$", rid)
        if m:
            hi = max(hi, int(m.group(1)))
    return hi + 1


def _next_shape_and_object_ids(root) -> tuple[int, int]:
    max_shape = 1024
    max_obj = 100000000
    for el in root.iter():
        sid = el.get("id") or el.get("ShapeID") or ""
        ms = re.search(r"_x0000_i(\d+)", sid)
        if ms:
            max_shape = max(max_shape, int(ms.group(1)))
        oid = el.get("ObjectID") or ""
        mo = re.match(r"^_(\d+)$", oid)
        if mo:
            max_obj = max(max_obj, int(mo.group(1)))
    return max_shape + 1, max_obj + 1


def _extract_donor_runs_by_slot(donor_root) -> dict[int, etree._Element]:
    """Map slot index -> rendered <w:r> holding a MathType <w:object> in donor."""
    body = donor_root.find(f"{{{W}}}body")
    if body is None:
        return {}
    slots: dict[int, etree._Element] = {}
    current_slot: int | None = None
    for child in body:
        if child.tag != f"{{{W}}}p":
            continue
        txt = para_w_text(child).strip()
        sm = _SLOT_RE.match(txt)
        if sm:
            current_slot = int(sm.group(1))
            continue
        if current_slot is None or current_slot in slots:
            continue
        for r in child.findall(f"{{{W}}}r"):
            objs = [o for o in r.findall(f"{{{W}}}object") if is_mathtype_object(o)]
            if objs:
                slots[current_slot] = r
                break
    return slots


def _ensure_content_type(ct_root, ext: str) -> None:
    ext_low = ext.lstrip(".").lower()
    ctype = _CONTENT_TYPES_BY_EXT.get(ext_low)
    if not ctype:
        return
    for d in ct_root.findall(f"{{{CT_NS}}}Default"):
        if (d.get("Extension") or "").lower() == ext_low:
            return
    el = etree.SubElement(ct_root, f"{{{CT_NS}}}Default")
    el.set("Extension", ext_low)
    el.set("ContentType", ctype)


def _clone_and_rebind_run(
    donor_run: etree._Element,
    donor_items: dict[str, bytes],
    donor_rels: dict[str, dict],
    target_items: dict[str, bytes],
    target_rels_root: etree._Element,
    ct_root: etree._Element,
    counters: dict[str, int],
) -> etree._Element | None:
    """Deep-copy donor <w:r> and copy/rebind its OLE binary and preview image into target."""
    run_copy = copy.deepcopy(donor_run)

    # Check that all referenced parts exist in donor
    rid_attr = f"{{{R_NS}}}id"
    ref_nodes = [el for el in run_copy.iter() if rid_attr in el.attrib]
    if not ref_nodes:
        return None

    # Validate all referenced parts exist in donor before mutating target
    resolved_refs: list[tuple[etree._Element, dict, str]] = []
    for el in ref_nodes:
        old_rid = el.get(rid_attr)
        rel_info = donor_rels.get(old_rid or "")
        if not rel_info or not rel_info["target"]:
            return None
        target_rel = rel_info["target"].lstrip("/")
        donor_zip_path = (
            target_rel if target_rel.startswith("word/") else posixpath.normpath("word/" + target_rel)
        )
        if donor_zip_path not in donor_items:
            return None
        resolved_refs.append((el, rel_info, donor_zip_path))

    new_shape_id = f"_x0000_i{counters['shape']}"
    counters["shape"] += 1
    new_obj_id = f"_{counters['obj']}"
    counters["obj"] += 1

    # Rewrite shape/object identifiers for collision-free embedding
    for el in run_copy.iter():
        ln = local_name(el)
        if ln == "shape" and el.get("id"):
            el.set("id", new_shape_id)
        elif ln == "OLEObject":
            if el.get("ShapeID") is not None:
                el.set("ShapeID", new_shape_id)
            if el.get("ObjectID") is not None:
                el.set("ObjectID", new_obj_id)

    for el, rel_info, donor_zip_path in resolved_refs:
        ext = posixpath.splitext(donor_zip_path)[1].lower() or ".bin"
        if "embeddings" in donor_zip_path or ext == ".bin":
            subdir = "embeddings"
            prefix = "oleObject_mt"
            key = "ole_seq"
            count_key = "ole"
        else:
            subdir = "media"
            prefix = "image_mt"
            key = "media_seq"
            count_key = "media"

        seq_no = counters[key] + 1
        while True:
            new_rel_target = f"{subdir}/{prefix}{seq_no}{ext}"
            new_zip_path = f"word/{new_rel_target}"
            if new_zip_path not in target_items:
                break
            seq_no += 1
        counters[key] = seq_no
        counters[count_key] += 1

        target_items[new_zip_path] = donor_items[donor_zip_path]
        _ensure_content_type(ct_root, ext)

        new_rid = f"rId{counters['rid']}"
        counters["rid"] += 1
        rel_el = etree.SubElement(target_rels_root, f"{{{REL_NS}}}Relationship")
        rel_el.set("Id", new_rid)
        rel_el.set("Type", rel_info["type"])
        rel_el.set("Target", new_rel_target)
        if rel_info["target_mode"]:
            rel_el.set("TargetMode", rel_info["target_mode"])

        el.set(rid_attr, new_rid)

    return run_copy


def transplant_from_donor(
    target_docx: str,
    donor_docx: str,
    *,
    skip_cjk: bool = False,
) -> dict:
    """Transplant rendered MathType OLE objects from ``donor_docx`` back into ``target_docx`` tables."""
    target_items = read_docx_items(target_docx)
    donor_items = read_docx_items(donor_docx)
    style_meta = collect_style_metadata(target_items)

    target_root = etree.fromstring(target_items["word/document.xml"])
    donor_root = etree.fromstring(donor_items["word/document.xml"])

    target_rels_root, target_rels = _parse_rels(target_items.get("word/_rels/document.xml.rels"))
    _donor_rels_root, donor_rels = _parse_rels(donor_items.get("word/_rels/document.xml.rels"))

    ct_bytes = target_items.get("[Content_Types].xml")
    ct_root = etree.fromstring(ct_bytes) if ct_bytes else etree.fromstring(_MINIMAL_CONTENT_TYPES.encode("utf-8"))

    donor_slots = _extract_donor_runs_by_slot(donor_root)
    next_shape, next_obj = _next_shape_and_object_ids(target_root)
    counters = {
        "rid": _next_rid_counter(target_rels),
        "shape": next_shape,
        "obj": next_obj,
        "ole": 0,
        "ole_seq": 0,
        "media": 0,
        "media_seq": 0,
    }

    slot_idx = 0
    transplanted = 0
    failed = 0
    skipped_cjk_total = 0

    for para, runs, full, valid, sk_cjk in _iter_table_formula_groups(
        target_root, style_meta, skip_cjk=skip_cjk
    ):
        skipped_cjk_total += sk_cjk
        if not valid:
            continue
        anchor = runs[0]
        spans = _run_spans(runs)
        new_nodes: list[etree._Element] = []
        group_changed = False
        pos = 0
        for m, _display, _tex in valid:
            cur_slot = slot_idx
            slot_idx += 1
            new_nodes.extend(_text_nodes_for_slice(runs, spans, pos, m.start()))
            donor_run = donor_slots.get(cur_slot)
            rebound = None
            if donor_run is not None:
                rebound = _clone_and_rebind_run(
                    donor_run,
                    donor_items,
                    donor_rels,
                    target_items,
                    target_rels_root,
                    ct_root,
                    counters,
                )
            if rebound is not None:
                new_nodes.append(rebound)
                group_changed = True
                transplanted += 1
            else:
                new_nodes.extend(_text_nodes_for_slice(runs, spans, m.start(), m.end()))
                failed += 1
            pos = m.end()

        if not group_changed:
            continue
        new_nodes.extend(_text_nodes_for_slice(runs, spans, pos, len(full)))
        for node in new_nodes:
            anchor.addprevious(node)
        for r in runs:
            para.remove(r)

    if transplanted > 0:
        target_items["word/document.xml"] = etree.tostring(
            target_root, xml_declaration=True, encoding="UTF-8", standalone=True
        )
        target_items["word/_rels/document.xml.rels"] = etree.tostring(
            target_rels_root, xml_declaration=True, encoding="UTF-8", standalone=True
        )
        target_items["[Content_Types].xml"] = etree.tostring(
            ct_root, xml_declaration=True, encoding="UTF-8", standalone=True
        )
        write_docx_atomic(target_docx, target_items)

    return {
        "found": slot_idx,
        "transplanted": transplanted,
        "failed": failed,
        "skipped_cjk": skipped_cjk_total,
        "ole_files_copied": counters["ole"],
        "media_files_copied": counters["media"],
    }


def transplant_table_formulas(
    target_docx: str,
    render_fn: Callable[[str, str], dict],
    *,
    skip_cjk: bool = False,
) -> dict:
    """Extract table formulas, render via ``render_fn(in_docx, out_docx)``, and transplant back."""
    items = read_docx_items(target_docx)
    style_meta = collect_style_metadata(items)
    root = etree.fromstring(items["word/document.xml"])
    formulas: list[dict] = []
    skipped_cjk_total = 0
    for _para, _runs, _full, valid, sk_cjk in _iter_table_formula_groups(
        root, style_meta, skip_cjk=skip_cjk
    ):
        skipped_cjk_total += sk_cjk
        for _m, display, tex in valid:
            formulas.append({"slot": len(formulas), "display": display, "tex": tex})
    if not formulas:
        return {
            "found": 0,
            "transplanted": 0,
            "failed": 0,
            "skipped_cjk": skipped_cjk_total,
            "ole_files_copied": 0,
            "media_files_copied": 0,
        }
    tmp_dir = tempfile.mkdtemp(prefix="docx2mt_tbl_")
    try:
        donor_in = os.path.join(tmp_dir, "donor_in.docx")
        donor_out = os.path.join(tmp_dir, "donor_out.docx")
        build_donor_docx(formulas, donor_in)
        inherited_prefs = mt_prefs.copy_docx_mt_prefs(target_docx, donor_in)
        render_rep = render_fn(donor_in, donor_out)
        if not os.path.isfile(donor_out):
            return {
                "found": len(formulas),
                "transplanted": 0,
                "failed": len(formulas),
                "skipped_cjk": skipped_cjk_total,
                "ole_files_copied": 0,
                "media_files_copied": 0,
                "inherited_doc_prefs": inherited_prefs,
                "render_report": render_rep,
            }
        rep = transplant_from_donor(target_docx, donor_out, skip_cjk=skip_cjk)
        rep["inherited_doc_prefs"] = inherited_prefs
        rep["render_report"] = render_rep
        return rep
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)
