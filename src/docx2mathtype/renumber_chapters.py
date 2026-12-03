"""Renumber display equations by chapter, e.g. (1) -> (2-1).

Scans level-1 headings ("2  系统建模") to track the current chapter, rewrites
every display-equation number (a paragraph that holds a MathType object and
ends with ``(n)``) as ``(chapter-seq)``, and updates in-text references such
as ``式 (2)`` to the new labels.

Only text is changed; MathType objects and their tabs stay untouched.

Usage:
    python -m docx2mathtype.renumber_chapters in.docx [--json]
"""

from __future__ import annotations

import argparse
import json
import re
import zipfile

from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

HEADING_RE = re.compile(r"^([1-9]\d?)\s{2,}\S")
TAIL_NUM_RE = re.compile(r"\((\d+)\)\s*$")
REF_RE = re.compile(r"式\s*\((\d+)\)")


def para_text(p) -> str:
    return "".join(t.text or "" for t in p.iter("{%s}t" % W))


def replace_span(p, start: int, end: int, new: str) -> bool:
    """Replace the character span [start, end) of a paragraph's visible text.

    The paragraph may split the span across several runs; only w:t texts are
    edited, run formatting is preserved.
    """
    nodes = []
    pos = 0
    for t in p.iter("{%s}t" % W):
        txt = t.text or ""
        nodes.append((t, pos, txt))
        pos += len(txt)
    if not nodes:
        return False

    i = j = None
    for idx, (_, off, txt) in enumerate(nodes):
        if i is None and off <= start < off + len(txt):
            i = idx
        if off < end <= off + len(txt):
            j = idx
            break
    if i is None or j is None:
        return False

    ti, oi, si = nodes[i]
    tj, oj, sj = nodes[j]
    prefix = si[:start - oi]
    suffix = sj[end - oj:]
    if i == j:
        ti.text = prefix + new + suffix
        ti.set(XML_SPACE, "preserve")
    else:
        ti.text = prefix + new
        ti.set(XML_SPACE, "preserve")
        for k in range(i + 1, j):
            nodes[k][0].text = ""
        tj.text = suffix
        tj.set(XML_SPACE, "preserve")
    return True


def renumber(docx: str) -> dict:
    with zipfile.ZipFile(docx) as zin:
        items = {n: zin.read(n) for n in zin.namelist()}
    root = etree.fromstring(items["word/document.xml"])
    body = root.find("{%s}body" % W)

    chapter = 0
    seq = {}
    mapping = {}
    numbers = []
    warnings = []
    eq_para_ids = set()

    paragraphs = [el for el in body if el.tag == "{%s}p" % W]

    # pass 1: renumber display equations
    for p in paragraphs:
        text = para_text(p)
        h = HEADING_RE.match(text)
        if h and not p.findall(".//{%s}object" % W):
            chapter = int(h.group(1))
            continue
        if not p.findall(".//{%s}object" % W):
            continue
        m = TAIL_NUM_RE.search(text)
        if not m:
            continue
        if chapter == 0:
            warnings.append(f"equation outside chapter: {text.strip()[:40]}")
            continue
        old = int(m.group(1))
        seq[chapter] = seq.get(chapter, 0) + 1
        new = f"{chapter}-{seq[chapter]}"
        mapping[old] = new
        start = text.rfind(f"({old})")
        if not replace_span(p, start, start + len(f"({old})"), f"({new})"):
            warnings.append(f"could not rewrite number ({old})")
        eq_para_ids.add(id(p))
        numbers.append(new)

    # pass 2: update in-text references "式 (n)" (skip renumbered equations)
    refs_updated = 0
    for p in paragraphs:
        if id(p) in eq_para_ids:
            continue
        while True:
            text = para_text(p)
            m = REF_RE.search(text)
            if not m:
                break
            old = int(m.group(1))
            if old not in mapping:
                break
            if not replace_span(p, m.start(), m.end(), f"式 ({mapping[old]})"):
                warnings.append(f"could not rewrite reference ({old})")
                break
            refs_updated += 1

    items["word/document.xml"] = etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True)
    with zipfile.ZipFile(docx, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in items.items():
            zout.writestr(name, data)

    return {
        "chapters": {str(k): v for k, v in sorted(seq.items())},
        "equations": len(numbers),
        "numbers": numbers,
        "references_updated": refs_updated,
        "mapping": {str(k): v for k, v in mapping.items()},
        "warnings": warnings,
    }


def main():
    ap = argparse.ArgumentParser(
        description="Renumber display equations by chapter, e.g. (2-1)")
    ap.add_argument("docx")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()
    report = renumber(args.docx)
    print(json.dumps(report, ensure_ascii=False, indent=1 if not args.json
                     else None))


if __name__ == "__main__":
    main()
