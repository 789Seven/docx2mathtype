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

from lxml import etree

from .io_utils import M_NS, W_NS, is_in_table, read_docx_items, write_docx_atomic

W = W_NS
M = M_NS
NUMBER_RE = re.compile(r"\s*[.·]?\s*\(?\d+(?:[.-]\d+)?\)?\s*")


def para_text(p) -> str:
    """Visible text including OMML equation text (m:t)."""
    parts = []
    for t in p.iter(f"{{{W}}}t", f"{{{M}}}t"):
        parts.append(t.text or "")
    return "".join(parts)


def _has_equation(p) -> bool:
    return bool(p.findall(f".//{{{W}}}object")
                or p.findall(f".//{{{M}}}oMath"))


def _tab_stops_from_sectpr(sect) -> tuple[int, int] | None:
    if sect is None:
        return None
    pg_sz = sect.find(f"{{{W}}}pgSz")
    pg_mar = sect.find(f"{{{W}}}pgMar")
    if pg_sz is None or pg_mar is None:
        return None
    try:
        w = int(pg_sz.get(f"{{{W}}}w") or 11906)
        left = int(pg_mar.get(f"{{{W}}}left") or 1440)
        right = int(pg_mar.get(f"{{{W}}}right") or 1440)
    except ValueError:
        return None
    content_w = max(2000, w - left - right)
    cols = sect.find(f"{{{W}}}cols")
    if cols is not None:
        try:
            num_cols = int(cols.get(f"{{{W}}}num") or 1)
            col_space = int(cols.get(f"{{{W}}}space") or 720)
        except ValueError:
            num_cols, col_space = 1, 720
        if num_cols >= 2:
            content_w = max(1000, (content_w - (num_cols - 1) * col_space) // num_cols)
    return content_w // 2, content_w


def page_tab_stops(root) -> tuple[int, int]:
    """Compute (center, right) tab stop twips from body <w:sectPr>."""
    body = root.find(f"{{{W}}}body")
    if body is None:
        return 4510, 9020
    return _tab_stops_from_sectpr(body.find(f"{{{W}}}sectPr")) or (4510, 9020)


def _iter_paras_with_tab_stops(body, default_stops: tuple[int, int]):
    """Yield (para, (center_pos, right_pos)) respecting per-section <w:sectPr>."""
    pending: list = []
    for child in body:
        if child.tag == f"{{{W}}}p":
            pending.append(child)
            ppr = child.find(f"{{{W}}}pPr")
            sect = ppr.find(f"{{{W}}}sectPr") if ppr is not None else None
            if sect is not None:
                stops = _tab_stops_from_sectpr(sect) or default_stops
                for p in pending:
                    yield p, stops
                pending = []
        else:
            for p in child.iter(f"{{{W}}}p"):
                pending.append(p)
    for p in pending:
        yield p, default_stops


def _find_number_run(p, number: str):
    """Find the first <w:r> starting the trailing equation number (even if split)."""
    runs = p.findall(f"{{{W}}}r")
    target = None
    for r in runs:
        rt = "".join(t.text or "" for t in r.findall(f"{{{W}}}t"))
        if number in rt:
            target = r
    if target is not None:
        return target
    tail = ""
    for r in reversed(runs):
        rt = "".join(t.text or "" for t in r.findall(f"{{{W}}}t"))
        tail = rt + tail
        if number in tail:
            return r
    return None


def _fix_root(root) -> dict:
    body = root.find(f"{{{W}}}body")
    merged = dots = 0
    children = list(body)
    i = 0
    while i < len(children) - 1:
        p = children[i]
        if p.tag == f"{{{W}}}p" and _has_equation(p):
            nxt = children[i + 1]
            if nxt.tag == f"{{{W}}}p":
                text = para_text(nxt)
                if (not _has_equation(nxt)) and text.strip() and NUMBER_RE.fullmatch(text):
                    for r in list(nxt.findall(f"{{{W}}}r")):
                        run_text = "".join(
                            x.text or "" for x in r.findall(f"{{{W}}}t"))
                        if run_text.strip() == ".":
                            nxt.remove(r)
                            dots += 1
                    for child in list(nxt):
                        if child.tag != f"{{{W}}}pPr":
                            p.append(child)
                    body.remove(nxt)
                    merged += 1
                    children = list(body)
                    continue
        i += 1
    return {"merged": merged, "removed_dots": dots}


def fix(docx: str) -> dict:
    items = read_docx_items(docx)
    root = etree.fromstring(items["word/document.xml"])
    report = _fix_root(root)
    items["word/document.xml"] = etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True)
    write_docx_atomic(docx, items)
    return report


def _is_pure_tab_run(run) -> bool:
    if run.tag != f"{{{W}}}r":
        return False
    if run.find(f"{{{W}}}tab") is None:
        return False
    return not any(t.text for t in run.findall(f"{{{W}}}t"))


def _leading_tab_count(run) -> int:
    n = 0
    for child in run:
        if child.tag == f"{{{W}}}tab":
            n += 1
        elif child.tag in (f"{{{W}}}rPr", f"{{{W}}}lastRenderedPageBreak"):
            continue
        else:
            break
    return n


def _drop_leading_tabs(run, keep=0):
    """Remove leading w:tab elements, keeping ``keep`` of them."""
    n = 0
    for child in list(run):
        if child.tag == f"{{{W}}}tab":
            if n >= keep:
                run.remove(child)
            n += 1
        elif child.tag in (f"{{{W}}}rPr", f"{{{W}}}lastRenderedPageBreak"):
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


def _ensure_tabs_root(root) -> dict:
    body = root.find(f"{{{W}}}body")
    default_stops = page_tab_stops(root)
    tabs_added = tabs_collapsed = 0

    for p, (center_pos, right_pos) in _iter_paras_with_tab_stops(body, default_stops):
        if is_in_table(p):
            continue
        if not _has_equation(p):
            continue
        text = para_text(p)
        m = re.search(r"(\(\s*\d+(?:[.-]\d+)?\s*\))\s*$", text)
        if not m:
            continue
        # Only display-equation paragraphs (no surrounding prose before the number)
        if text[:m.start()].strip():
            continue
        number = m.group(1)
        target = _find_number_run(p, number)
        if target is None:
            continue

        # Normalize to exactly one pure tab run before the number
        tabs_collapsed += _leading_tab_count(target)
        _drop_leading_tabs(target, keep=0)
        tabs_collapsed += collapse_duplicate_tabs(p, target)

        prev = target.getprevious()
        has_tab = prev is not None and _is_pure_tab_run(prev)
        if not has_tab:
            tabrun = etree.Element(f"{{{W}}}r")
            etree.SubElement(tabrun, f"{{{W}}}tab")
            target.addprevious(tabrun)
            tabs_added += 1

        # Leading tab: put the equation on the center tab stop
        first = None
        for child in p:
            if child.tag != f"{{{W}}}pPr":
                first = child
                break
        if first is not None:
            has_lead = (first.tag == f"{{{W}}}r"
                        and first.find(f"{{{W}}}tab") is not None)
            if not has_lead:
                lead = etree.Element(f"{{{W}}}r")
                etree.SubElement(lead, f"{{{W}}}tab")
                first.addprevious(lead)

        ppr = p.find(f"{{{W}}}pPr")
        if ppr is None:
            ppr = etree.Element(f"{{{W}}}pPr")
            p.insert(0, ppr)
        old = ppr.find(f"{{{W}}}tabs")
        if old is not None:
            ppr.remove(old)
        tabs = etree.Element(f"{{{W}}}tabs")
        for val, pos in (("center", center_pos), ("right", right_pos)):
            t = etree.SubElement(tabs, f"{{{W}}}tab")
            t.set(f"{{{W}}}val", val)
            t.set(f"{{{W}}}pos", str(pos))
        jc = ppr.find(f"{{{W}}}jc")
        if jc is not None:
            jc.addprevious(tabs)
            jc.set(f"{{{W}}}val", "left")
        else:
            ppr.append(tabs)
            jc = etree.SubElement(ppr, f"{{{W}}}jc")
            jc.set(f"{{{W}}}val", "left")

    return {"tabs_added": tabs_added, "tabs_collapsed": tabs_collapsed}


def ensure_number_tabs(docx: str) -> dict:
    """Give equation paragraphs a right-aligned number tab (offline outputs).

    Offline rebuilding drops the original ``w:tab``; this restores
    ``equation <tab> (n)`` and sets center/right tab stops from section width.
    """
    items = read_docx_items(docx)
    root = etree.fromstring(items["word/document.xml"])
    report = _ensure_tabs_root(root)
    items["word/document.xml"] = etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True)
    write_docx_atomic(docx, items)
    return report


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("docx")
    ap.add_argument("--json", action="store_true")
    ap.add_argument("--no-tabs", action="store_true",
                    help="skip restoring the number tab")
    args = ap.parse_args()
    items = read_docx_items(args.docx)
    root = etree.fromstring(items["word/document.xml"])
    report = _fix_root(root)
    if not args.no_tabs:
        report.update(_ensure_tabs_root(root))
    items["word/document.xml"] = etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True)
    write_docx_atomic(args.docx, items)
    print(json.dumps(report, ensure_ascii=False) if args.json
          else json.dumps(report, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
