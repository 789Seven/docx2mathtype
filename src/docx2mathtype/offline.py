"""Offline conversion: LaTeX text / OMML -> MathType OLE without Word.

This is the no-Word, no-MathType path (e.g. CI, Linux via Wine-free pipeline,
or machines without MathType installed):

1. LaTeX text formulas (``$...$``, ``$$...$$``, ``\\[...\\]``, ``\\(...\\)``)
   are rewritten as OMML using ``latex2mathml`` + ``MML2OMML.XSL`` (or
   pure-Python fallback);
2. ``omml-converter`` replaces every OMML equation outside ``mc:Fallback``
   with a MathType OLE object (``Equation.DSMT6`` by default); existing
   ``mc:Fallback`` subtrees are stashed across ``omml-converter`` so running
   offline mode incrementally on an already-converted document never duplicates
   or nests fallback equations;
3. the ProgID is normalized to ``Equation.DSMT4`` (MathType 7 registration).

Quality note: the generated MathType objects are linearized (for example a
fraction may render as ``a/b`` instead of a stacked fraction).  Use this path
as a fallback when Word + MathType are unavailable; the Word COM path in
``convert.ps1`` (with ``table_transplant`` for table cells) produces fully
typeset equations.
"""

from __future__ import annotations

import argparse
import json

from lxml import etree

from .fallback_omml import fallback
from .io_utils import local_name, read_docx_items, write_docx_atomic

_STASH_ATTR = "docx2mt_fallback_stash"


def _stash_fallbacks(docx: str) -> dict[str, list[bytes]]:
    """Temporarily detach children of existing ``mc:Fallback`` elements."""
    items = read_docx_items(docx)
    root = etree.fromstring(items["word/document.xml"])
    stashed: dict[str, list[bytes]] = {}
    for el in root.iter():
        if local_name(el) == "Fallback" and len(el):
            key = str(len(stashed))
            stashed[key] = [etree.tostring(ch) for ch in list(el)]
            for ch in list(el):
                el.remove(ch)
            el.set(_STASH_ATTR, key)
    if stashed:
        items["word/document.xml"] = etree.tostring(
            root, xml_declaration=True, encoding="UTF-8", standalone=True
        )
        write_docx_atomic(docx, items)
    return stashed


def _restore_fallbacks(docx: str, stashed: dict[str, list[bytes]]) -> None:
    """Restore stashed ``mc:Fallback`` children after ``omml_converter`` runs."""
    if not stashed:
        return
    items = read_docx_items(docx)
    root = etree.fromstring(items["word/document.xml"])
    changed = False
    for el in root.iter():
        key = el.get(_STASH_ATTR)
        if key is not None and key in stashed:
            del el.attrib[_STASH_ATTR]
            for raw_child in stashed[key]:
                el.append(etree.fromstring(raw_child))
            changed = True
    if changed:
        items["word/document.xml"] = etree.tostring(
            root, xml_declaration=True, encoding="UTF-8", standalone=True
        )
        write_docx_atomic(docx, items)


def normalize_progid(docx: str, old: str = "Equation.DSMT6",
                     new: str = "Equation.DSMT4") -> int:
    items = read_docx_items(docx)
    xml = items["word/document.xml"].decode("utf-8")
    n = xml.count(old)
    if n:
        xml = xml.replace(old, new)
        items["word/document.xml"] = xml.encode("utf-8")
        write_docx_atomic(docx, items)
    return n


def offline_convert(docx: str, progid: str = "Equation.DSMT4") -> dict:
    step1 = fallback(docx, include_tables=True)
    import omml_converter

    stashed = _stash_fallbacks(docx)
    try:
        summary = omml_converter.convert(docx, docx)
    finally:
        _restore_fallbacks(docx, stashed)
    fixed = normalize_progid(docx, new=progid)
    return {
        "latex_to_omml_inline": step1["fallback_inline"],
        "latex_to_omml_display": step1["fallback_display"],
        "omml_found": summary.found,
        "omml_converted": summary.converted,
        "omml_skipped": summary.skipped,
        "progid_fixed": fixed,
        "progid": progid,
    }


def main():
    ap = argparse.ArgumentParser(
        description="Offline LaTeX/OMML -> MathType OLE (no Word needed)")
    ap.add_argument("docx")
    ap.add_argument("--progid", default="Equation.DSMT4")
    args = ap.parse_args()
    print(json.dumps(offline_convert(args.docx, args.progid), ensure_ascii=False))


if __name__ == "__main__":
    main()
