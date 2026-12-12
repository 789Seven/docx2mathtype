"""Merge equation numbers that MathType moved into a separate paragraph, fix tabs,
and relax exact line spacing on equation paragraphs.

When MathType converts a display equation ``$$...$$`` it may turn the equation
into its own paragraph and push the trailing number text (``\\t(1)``) into the
next paragraph.  This script:
  1. merges orphan number paragraphs back into the preceding equation paragraph;
  2. ensures display-equation paragraphs have center/right tab stops derived
     from each section's ``<w:sectPr>``;
  3. relaxes ``w:lineRule="exact"`` -> ``"atLeast"`` on paragraphs containing
     equations (including style-inherited exact spacing from ``word/styles.xml``)
     so inline and display MathType objects are not vertically clipped.

Usage:
    python -m docx2mathtype.fix_numbering document.docx [--no-tabs] [--keep-line-spacing] [--json]
"""

from __future__ import annotations

import argparse
import json
import re

from lxml import etree

from .io_utils import (
    M_NS,
    W_NS,
    collect_style_metadata,
    effective_exact_line_spacing,
    has_direct_omath,
    has_mathtype_object,
    has_non_equation_media,
    in_mc_fallback,
    is_in_table,
    read_docx_items,
    write_docx_atomic,
)

W = W_NS
M = M_NS
_LABEL_PAT = r"(?:\d+|[A-Z])(?:[.-]\d+)?"
NUMBER_RE = re.compile(rf"\s*[.·]?\s*[(\[（]?\s*{_LABEL_PAT}\s*[)\]）]?\s*")
TAIL_EQ_NUM_RE = re.compile(rf"([(\[（]\s*{_LABEL_PAT}\s*[)\]）])\s*$")


def para_text(p) -> str:
    """Visible text including direct OMML equation text (m:t), excluding mc:Fallback."""
    parts = []
    for t in p.iter(f"{{{W}}}t", f"{{{M}}}t"):
        if not in_mc_fallback(t):
            parts.append(t.text or "")
    return "".join(parts)


def _has_equation(p) -> bool:
    return has_mathtype_object(p) or has_direct_omath(p)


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
    if body is None:
        return {"merged": 0, "removed_dots": 0}
    merged = dots = 0
    children = list(body)
    i = 0
    while i < len(children) - 1:
        p = children[i]
        if p.tag == f"{{{W}}}p" and _has_equation(p) and not has_non_equation_media(p):
            nxt = children[i + 1]
            if nxt.tag == f"{{{W}}}p":
                text = para_text(nxt)
                if (
                    (not _has_equation(nxt))
                    and (not has_non_equation_media(nxt))
                    and text.strip()
                    and NUMBER_RE.fullmatch(text)
                ):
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
    """Keep a single tab before the equation number."""
    removed = 0
    lead = _leading_tab_count(target)

    pure = 0
    prev = target.getprevious()
    while prev is not None and _is_pure_tab_run(prev):
        pure += 1
        prev = prev.getprevious()

    total = pure + lead
    if total <= 1:
        return 0

    keep_in_run = max(0, 1 - pure)
    if lead > keep_in_run:
        before = lead
        _drop_leading_tabs(target, keep=keep_in_run)
        removed += before - keep_in_run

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
    if body is None:
        return {"tabs_added": 0, "tabs_collapsed": 0}
    default_stops = page_tab_stops(root)
    tabs_added = tabs_collapsed = 0

    for p, (center_pos, right_pos) in _iter_paras_with_tab_stops(body, default_stops):
        if in_mc_fallback(p) or is_in_table(p):
            continue
        if not _has_equation(p) or has_non_equation_media(p):
            continue
        text = para_text(p)
        m = TAIL_EQ_NUM_RE.search(text)
        if not m:
            continue
        if text[:m.start()].strip():
            continue
        number = m.group(1)
        target = _find_number_run(p, number)
        if target is None:
            continue

        tabs_collapsed += _leading_tab_count(target)
        _drop_leading_tabs(target, keep=0)
        tabs_collapsed += collapse_duplicate_tabs(p, target)

        # If a bookmarkStart wraps a pure-tab run before target, move the tab run
        # outside the bookmarkStart so Word REF fields never pull a leading tab.
        prev_el = target.getprevious()
        if prev_el is not None and _is_pure_tab_run(prev_el):
            b_prev = prev_el.getprevious()
            while b_prev is not None and b_prev.tag == f"{{{W}}}bookmarkStart":
                b_prev.addprevious(prev_el)
                b_prev = prev_el.getprevious()

        # Walk back past any bookmarkStart wrapping the number so the inserted tab
        # stays OUTSIDE the bookmark (preventing Word REF fields from pulling a tab).
        anchor = target
        while (
            anchor.getprevious() is not None
            and anchor.getprevious().tag == f"{{{W}}}bookmarkStart"
        ):
            anchor = anchor.getprevious()
        prev = anchor.getprevious()
        has_tab = prev is not None and _is_pure_tab_run(prev)
        if not has_tab:
            tabrun = etree.Element(f"{{{W}}}r")
            etree.SubElement(tabrun, f"{{{W}}}tab")
            anchor.addprevious(tabrun)
            tabs_added += 1

        first = None
        for child in p:
            if child.tag not in (
                f"{{{W}}}pPr",
                f"{{{W}}}bookmarkStart",
                f"{{{W}}}bookmarkEnd",
            ):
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


def _fix_exact_spacing_root(root, style_meta: dict | None = None) -> int:
    """Relax ``w:lineRule='exact'`` -> ``'atLeast'`` on paragraphs with equations."""
    fixed = 0
    for p in root.iter(f"{{{W}}}p"):
        if in_mc_fallback(p):
            continue
        if not _has_equation(p):
            continue
        line_val = effective_exact_line_spacing(p, style_meta)
        if line_val is None:
            continue
        ppr = p.find(f"{{{W}}}pPr")
        if ppr is None:
            ppr = etree.Element(f"{{{W}}}pPr")
            p.insert(0, ppr)
        sp = ppr.find(f"{{{W}}}spacing")
        if sp is None:
            sp = etree.SubElement(ppr, f"{{{W}}}spacing")
        if not sp.get(f"{{{W}}}line"):
            sp.set(f"{{{W}}}line", line_val)
        sp.set(f"{{{W}}}lineRule", "atLeast")
        fixed += 1
    return fixed


def fix_exact_line_spacing(docx: str) -> dict:
    """Relax exact line spacing on equation paragraphs so formulas aren't clipped."""
    items = read_docx_items(docx)
    style_meta = collect_style_metadata(items)
    root = etree.fromstring(items["word/document.xml"])
    fixed = _fix_exact_spacing_root(root, style_meta)
    if fixed:
        items["word/document.xml"] = etree.tostring(
            root, xml_declaration=True, encoding="UTF-8", standalone=True)
        write_docx_atomic(docx, items)
    return {"exact_spacing_fixed": fixed}


def ensure_number_tabs(docx: str) -> dict:
    """Give equation paragraphs a right-aligned number tab (offline outputs)."""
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
    ap.add_argument("--keep-line-spacing", action="store_true",
                    help="do not relax lineRule='exact' on equation paragraphs")
    args = ap.parse_args()
    items = read_docx_items(args.docx)
    style_meta = collect_style_metadata(items)
    root = etree.fromstring(items["word/document.xml"])
    report = _fix_root(root)
    if not args.no_tabs:
        report.update(_ensure_tabs_root(root))
    if not args.keep_line_spacing:
        report["exact_spacing_fixed"] = _fix_exact_spacing_root(root, style_meta)
    items["word/document.xml"] = etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True)
    write_docx_atomic(args.docx, items)
    print(json.dumps(report, ensure_ascii=False) if args.json
          else json.dumps(report, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
