"""Merge equation numbers that MathType moved into a separate paragraph.

When MathType converts a display equation ``$$...$$`` it may turn the equation
into its own paragraph and push the trailing number text (``\\t(1)``) into the
next paragraph.  This script walks the body and, for every paragraph containing
a MathType object whose next paragraph holds only a number like ``(1)`` (with an
optional stray dot and tab), moves that content back into the equation
paragraph and deletes the now empty one.

Usage:
    python fix_numbering.py document.docx [--json]
"""

from __future__ import annotations

import argparse
import json
import re
import zipfile

from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
NUMBER_RE = re.compile(r"\s*[.·]?\s*\(?\d+(?:[.-]\d+)?\)?\s*")


def para_text(p) -> str:
    """Visible text including OMML equation text (m:t)."""
    parts = []
    for t in p.iter("{%s}t" % W, "{%s}t" % M):
        parts.append(t.text or "")
    return "".join(parts)


def _has_equation(p) -> bool:
    return bool(p.findall(".//{%s}object" % W)
                or p.findall(".//{%s}oMath" % M))


def fix(docx: str) -> dict:
    with zipfile.ZipFile(docx) as zin:
        items = {n: zin.read(n) for n in zin.namelist()}
    root = etree.fromstring(items["word/document.xml"])
    body = root.find("{%s}body" % W)

    merged = dots = 0
    children = list(body)
    i = 0
    while i < len(children) - 1:
        p = children[i]
        if p.tag == "{%s}p" % W and _has_equation(p):
            nxt = children[i + 1]
            if nxt.tag == "{%s}p" % W:
                text = para_text(nxt)
                if (not _has_equation(nxt)) and text.strip() and NUMBER_RE.fullmatch(text):
                    for r in list(nxt.findall("{%s}r" % W)):
                        run_text = "".join(
                            x.text or "" for x in r.findall("{%s}t" % W))
                        if run_text.strip() == ".":
                            nxt.remove(r)
                            dots += 1
                    for child in list(nxt):
                        if child.tag != "{%s}pPr" % W:
                            p.append(child)
                    body.remove(nxt)
                    merged += 1
                    children = list(body)
                    continue
        i += 1

    items["word/document.xml"] = etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True)
    with zipfile.ZipFile(docx, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in items.items():
            zout.writestr(name, data)
    return {"merged": merged, "removed_dots": dots}


def _is_pure_tab_run(run) -> bool:
    if run.tag != "{%s}r" % W:
        return False
    if run.find("{%s}tab" % W) is None:
        return False
    return not any(t.text for t in run.findall("{%s}t" % W))


def _leading_tab_count(run) -> int:
    n = 0
    for child in run:
        if child.tag == "{%s}tab" % W:
            n += 1
        elif child.tag in ("{%s}rPr" % W, "{%s}lastRenderedPageBreak" % W):
            continue
        else:
            break
    return n


def _drop_leading_tabs(run, keep=0):
    """Remove leading w:tab elements, keeping ``keep`` of them."""
    n = 0
    for child in list(run):
        if child.tag == "{%s}tab" % W:
            if n >= keep:
                run.remove(child)
            n += 1
        elif child.tag in ("{%s}rPr" % W, "{%s}lastRenderedPageBreak" % W):
            continue
        else:
            break


def collapse_duplicate_tabs(para, target) -> int:
    """Keep a single tab before the equation number.

    Merging the number paragraph can leave two consecutive tabs (one at the end
    of the equation paragraph, one at the start of the number paragraph).  With
    a wide equation the second tab has nowhere to jump and Word wraps the
    number onto the next line.
    """
    removed = 0
    lead = _leading_tab_count(target)

    # count pure tab runs immediately before the number run
    pure = 0
    prev = target.getprevious()
    while prev is not None and _is_pure_tab_run(prev):
        pure += 1
        prev = prev.getprevious()

    total = pure + lead
    if total <= 1:
        return 0

    # first drop tabs inside the number run (they are closest to the number)
    keep_in_run = max(0, 1 - pure)
    if lead > keep_in_run:
        before = lead
        _drop_leading_tabs(target, keep=keep_in_run)
        removed += before - keep_in_run

    # then drop extra pure tab runs (leave at most one overall)
    remaining = pure + min(lead, keep_in_run)
    prev = target.getprevious()
    while prev is not None and _is_pure_tab_run(prev) and remaining > 1:
        nxt = prev.getprevious()
        para.remove(prev)
        prev = nxt
        remaining -= 1
        removed += 1
    return removed


def ensure_number_tabs(docx: str) -> dict:
    """Give equation paragraphs a right-aligned number tab (offline outputs).

    Offline rebuilding drops the original ``w:tab``; this restores
    ``equation <tab> (n)`` and sets center/right tab stops (A4 text width).
    """
    with zipfile.ZipFile(docx) as zin:
        items = {n: zin.read(n) for n in zin.namelist()}
    root = etree.fromstring(items["word/document.xml"])
    body = root.find("{%s}body" % W)

    tabs_added = tabs_collapsed = 0
    for p in body.iter("{%s}p" % W):
        # skip paragraphs inside tables: they never carry equation numbers
        parent = p.getparent()
        in_table = False
        while parent is not None:
            if parent.tag == "{%s}tc" % W:
                in_table = True
                break
            parent = parent.getparent()
        if in_table:
            continue
        if not _has_equation(p):
            continue
        text = para_text(p)
        m = re.search(r"(\(\s*\d+(?:[.-]\d+)?\s*\))\s*$", text)
        if not m:
            continue
        number = m.group(1)
        target = None
        for r in p.findall("{%s}r" % W):
            rt = "".join(t.text or "" for t in r.findall("{%s}t" % W))
            if number in rt:
                target = r
        if target is None:
            continue
        # normalize to exactly one tab before the number: drop leading tabs
        # inside the number run, then keep at most one pure tab run
        tabs_collapsed += _leading_tab_count(target)
        _drop_leading_tabs(target, keep=0)
        pure_runs = []
        cur = target.getprevious()
        while cur is not None and _is_pure_tab_run(cur):
            pure_runs.append(cur)
            cur = cur.getprevious()
        for extra in pure_runs[1:]:
            p.remove(extra)
            tabs_collapsed += 1
        has_tab = bool(pure_runs)
        if not has_tab:
            tabrun = etree.Element("{%s}r" % W)
            etree.SubElement(tabrun, "{%s}tab" % W)
            target.addprevious(tabrun)
            tabs_added += 1

        # leading tab: put the equation on the center tab stop
        first = None
        for child in p:
            if child.tag != "{%s}pPr" % W:
                first = child
                break
        if first is not None:
            has_lead = (first.tag == "{%s}r" % W
                        and first.find("{%s}tab" % W) is not None)
            if not has_lead:
                lead = etree.Element("{%s}r" % W)
                etree.SubElement(lead, "{%s}tab" % W)
                first.addprevious(lead)

        ppr = p.find("{%s}pPr" % W)
        if ppr is None:
            ppr = etree.Element("{%s}pPr" % W)
            p.insert(0, ppr)
        old = ppr.find("{%s}tabs" % W)
        if old is not None:
            ppr.remove(old)
        tabs = etree.Element("{%s}tabs" % W)
        for val, pos in (("center", 4510), ("right", 9020)):
            t = etree.SubElement(tabs, "{%s}tab" % W)
            t.set("{%s}val" % W, val)
            t.set("{%s}pos" % W, str(pos))
        jc = ppr.find("{%s}jc" % W)
        if jc is not None:
            jc.addprevious(tabs)
            jc.set("{%s}val" % W, "left")
        else:
            ppr.append(tabs)
            jc = etree.SubElement(ppr, "{%s}jc" % W)
            jc.set("{%s}val" % W, "left")

    items["word/document.xml"] = etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True)
    with zipfile.ZipFile(docx, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in items.items():
            zout.writestr(name, data)
    return {"tabs_added": tabs_added, "tabs_collapsed": tabs_collapsed}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("docx")
    ap.add_argument("--json", action="store_true")
    ap.add_argument("--no-tabs", action="store_true",
                    help="skip restoring the number tab")
    args = ap.parse_args()
    report = fix(args.docx)
    if not args.no_tabs:
        report.update(ensure_number_tabs(args.docx))
    print(json.dumps(report, ensure_ascii=False) if args.json
          else json.dumps(report, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
