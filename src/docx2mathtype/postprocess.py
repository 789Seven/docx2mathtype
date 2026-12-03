"""Post-process a rendered MathType docx: number format, chapter prefix, tabs.

MathType's default section numbering produces ``(1.1)`` (section.equation) and
an invisible "equation section" field ("公式章 1 节 1").  For reports that use
chapter-based numbering ``(3-1)`` this script:

  1. removes the equation-section marker paragraph;
  2. inside each number field, removes the nested MTSec/MTChap displays and the
     dot separator, then inserts the chapter prefix after ``(``;
  3. removes duplicated tabs between the equation object and its number field
     (keeps the first one so the number stays right-aligned on the same line).

Usage:
    python postprocess.py document.docx 3 [--manifest manifest.json] [--json]
"""

from __future__ import annotations

import argparse
import json
import re
import zipfile


# --------------------------------------------------------------------------
# helpers
# --------------------------------------------------------------------------
def para_bounds(xml: str, pos: int) -> tuple[int, int]:
    ps = xml.rfind("<w:p ", 0, pos)
    ps2 = xml.rfind("<w:p>", 0, pos)
    ps = max(ps, ps2)
    pe = xml.find("</w:p>", pos)
    return ps, pe


def remove_equation_section(xml: str) -> tuple[str, int]:
    """Delete paragraphs that only carry MathType's equation-section marker."""
    n = 0
    pos = 0
    while True:
        pos = xml.find("MTEditEquationSection2", pos)
        if pos < 0:
            break
        ps, pe = para_bounds(xml, pos)
        if ps < 0 or pe < 0:
            break
        xml = xml[:ps] + xml[pe + len("</w:p>"):]
        n += 1
    return xml, n


def normalize_number_field(para: str, chapter: int) -> tuple[str, bool]:
    """Convert MathType's (sec.eq) numbering into (chapter-eq)."""
    if "MTPlaceRef" not in para:
        return para, False
    changed = False

    # 1) drop nested section / chapter displays (fldSimple or fldChar form)
    for pat in (
        r"<w:fldSimple[^>]*SEQ\s+MTSec\s+\\c[^>]*>.*?</w:fldSimple>",
        r"<w:fldSimple[^>]*SEQ\s+MTChap\s+\\c[^>]*>.*?</w:fldSimple>",
    ):
        para, k = re.subn(pat, "", para, flags=re.S)
        changed |= bool(k)

    # 2) drop the dot separator runs (a run whose only instruction is ".")
    dot_run = re.compile(
        r"<w:r>(?:(?!</w:r>).)*?<w:instrText[^>]*>\s*\.\s*</w:instrText>"
        r"(?:(?!</w:r>).)*?</w:r>",
        re.S,
    )
    para, k = dot_run.subn("", para)
    changed |= bool(k)

    # 3) insert the chapter prefix right after the first "(" instruction
    if chapter > 0:
        m = re.search(r"<w:instrText([^>]*)>\s*\(\s*</w:instrText>", para)
        if m:
            para = (para[:m.start()]
                    + "<w:instrText%s>(%d-</w:instrText>" % (m.group(1), chapter)
                    + para[m.end():])
            changed = True
        else:
            # fallback for alternate encodings of the placeholder
            para, k = re.subn(r">\(-\)</w:instrText>",
                              ">(%d-</w:instrText>" % chapter, para)
            changed |= bool(k)
    return para, changed


def center_unnumbered(xml: str) -> tuple[str, int]:
    """Center display equations that have no number field.

    MathType gives them the MTDisplayEquation style (one leading tab and a
    right tab stop), which pushes them to the right margin.  Remove the tab and
    force paragraph centering; numbered equations keep their field structure.
    """
    n = 0
    pos = 0
    while True:
        pos = xml.find("<w:object", pos)
        if pos < 0:
            break
        ps, pe = para_bounds(xml, pos)
        if ps < 0 or pe < 0:
            break
        seg = xml[ps:pe + len("</w:p>")]
        if "MTPlaceRef" in seg:
            pos = pe + len("</w:p>")
            continue
        obj_i = seg.find("<w:object")
        pre = seg[:obj_i]
        new_pre = re.sub(r"<w:r>\s*<w:tab/>\s*</w:r>", "", pre)
        if new_pre != pre:
            seg = new_pre + seg[obj_i:]
            if "<w:pPr>" in seg:
                if re.search(r"<w:jc [^>]*/>", seg):
                    seg = re.sub(r"<w:jc [^>]*/>", '<w:jc w:val="center"/>', seg, count=1)
                else:
                    seg = seg.replace("<w:pPr>", '<w:pPr><w:jc w:val="center"/>', 1)
            else:
                m = re.match(r"<w:p(?:\s[^>]*)?>", seg)
                seg = seg[:m.end()] + '<w:pPr><w:jc w:val="center"/></w:pPr>' + seg[m.end():]
            xml = xml[:ps] + seg + xml[pe + len("</w:p>"):]
            n += 1
        pos = ps + len(seg)
    return xml, n


def fix_tabs(xml: str) -> tuple[str, int, int]:
    removals = []
    n_fix = 0
    for pos in [m.start() for m in re.finditer("MTPlaceRef", xml)]:
        ps, _pe = para_bounds(xml, pos)
        if ps < 0:
            continue
        obj_pos = xml.rfind("<w:object", ps, pos)
        fld_pos = xml.rfind("fldChar", ps, pos)
        if obj_pos <= ps or fld_pos <= obj_pos:
            continue
        tabs = list(re.finditer(r"<w:tab/>", xml[obj_pos:fld_pos]))
        if len(tabs) >= 2:
            n_fix += 1
            for t in tabs[1:]:
                removals.append((obj_pos + t.start(), obj_pos + t.end()))
    for s, e in sorted(removals, reverse=True):
        xml = xml[:s] + xml[e:]
    return xml, n_fix, len(removals)


def inspect(xml: str, markers: list[str]) -> dict:
    return {
        "mathtype_objects": xml.count("<w:object"),
        "word_omath": len(re.findall(r"<m:oMath[ >/]", xml)),
        "number_fields": xml.count("MTPlaceRef"),
        "markers_left": sum(1 for m in markers if m in xml) if markers else 0,
    }


def normalize_all(xml: str, chapter: int) -> tuple[str, int, int]:
    xml, n_section = remove_equation_section(xml)
    n_norm = 0
    pos = 0
    while True:
        pos = xml.find("MTPlaceRef", pos)
        if pos < 0:
            break
        ps, pe = para_bounds(xml, pos)
        if ps < 0 or pe < 0:
            break
        para = xml[ps:pe + len("</w:p>")]
        new_para, changed = normalize_number_field(para, chapter)
        if changed:
            xml = xml[:ps] + new_para + xml[pe + len("</w:p>"):]
            n_norm += 1
        pos = ps + len(new_para)
    return xml, n_section, n_norm


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("docx")
    ap.add_argument("chapter", type=int, nargs="?", default=0)
    ap.add_argument("--manifest")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()

    markers = []
    if args.manifest:
        with open(args.manifest, encoding="utf-8") as f:
            manifest = json.load(f)
        markers = [e["marker"] for e in manifest.get("equations", [])]

    with zipfile.ZipFile(args.docx) as zin:
        items = {n: zin.read(n) for n in zin.namelist()}
    xml = items["word/document.xml"].decode("utf-8")

    xml, n_section, n_norm = normalize_all(xml, args.chapter)
    xml, n_centered = center_unnumbered(xml)
    xml, n_fix, n_tabs = fix_tabs(xml)
    stats = inspect(xml, markers)

    items["word/document.xml"] = xml.encode("utf-8")
    with zipfile.ZipFile(args.docx, "w", zipfile.ZIP_DEFLATED) as z:
        for n, data in items.items():
            z.writestr(n, data)

    report = {
        "ok": stats["markers_left"] == 0,
        "section_markers_removed": n_section,
        "number_fields_normalized": n_norm,
        "unnumbered_centered": n_centered,
        "tab_fixed_paragraphs": n_fix,
        "tabs_removed": n_tabs,
        **stats,
    }
    if args.json:
        print(json.dumps(report, ensure_ascii=False))
    else:
        for k, v in report.items():
            print(f"{k}: {v}")
    if not report["ok"]:
        raise SystemExit(2)


if __name__ == "__main__":
    main()
