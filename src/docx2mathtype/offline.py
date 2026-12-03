"""Offline conversion: LaTeX text / OMML -> MathType OLE without Word.

This is the no-Word, no-MathType path (e.g. CI, Linux via Wine-free pipeline,
or machines without MathType installed):

1. LaTeX text formulas (``$...$``, ``$$...$$``, ``\\[...\\]``) are rewritten as
   OMML using ``latex2mathml`` + Microsoft's ``MML2OMML.XSL``;
2. ``omml-converter`` replaces every OMML equation with a MathType OLE object
   (``Equation.DSMT6`` by default);
3. the ProgID is normalized to ``Equation.DSMT4`` (MathType 7 registration).

Quality note: the generated MathType objects are linearized (for example a
fraction may render as ``a/b`` instead of a stacked fraction).  Use this path
as a fallback when Word + MathType are unavailable; the Word COM path in
``convert.ps1`` produces fully typeset equations.
"""

from __future__ import annotations

import argparse
import json
import re
import zipfile

from .fallback_omml import fallback

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def normalize_progid(docx: str, old: str = "Equation.DSMT6",
                     new: str = "Equation.DSMT4") -> int:
    with zipfile.ZipFile(docx) as zin:
        items = {n: zin.read(n) for n in zin.namelist()}
    xml = items["word/document.xml"].decode("utf-8")
    n = xml.count(old)
    if n:
        xml = xml.replace(old, new)
        items["word/document.xml"] = xml.encode("utf-8")
        with zipfile.ZipFile(docx, "w", zipfile.ZIP_DEFLATED) as zout:
            for name, data in items.items():
                zout.writestr(name, data)
    return n


def offline_convert(docx: str, progid: str = "Equation.DSMT4") -> dict:
    step1 = fallback(docx, include_tables=True)
    import omml_converter

    summary = omml_converter.convert(docx, docx)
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
