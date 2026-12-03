"""Renumber display equations by chapter, e.g. (1) -> (2-1).

Scans level-1 headings ("2  系统建模", "第2章 ...", or Word Heading 1 styles)
to track the current chapter, rewrites every display-equation number (a
paragraph that holds a MathType object and ends with ``(n)``) as
``(chapter-seq)``, and updates in-text references such as ``式 (2)``,
``式（2）``, ``公式 (2)``, ``Eq. (2)``, or ``Equation (2)`` to the new labels.

Only text is changed; MathType objects and their tabs stay untouched.

Usage:
    python -m docx2mathtype.renumber_chapters in.docx [--json]
"""

from __future__ import annotations

import argparse
import json
import re

from lxml import etree

from .io_utils import M_NS, W_NS, para_w_text, read_docx_items, replace_para_span, write_docx_atomic

W = W_NS
M = M_NS

HEADING_RE = re.compile(r"^([1-9]\d?)\s{2,}\S")
DECIMAL_HEADING_RE = re.compile(r"^\d+\.\d+")
ZH_CHAP_DIGIT_RE = re.compile(r"^第\s*([1-9]\d?)\s*章")
ZH_CHAP_CN_RE = re.compile(r"^第([一二三四五六七八九十]+)章")
H1_STYLE_NUM_RE = re.compile(r"^([1-9]\d?)(?:[\s.、]+\S)")
H1_STYLES = {"Heading1", "Heading 1", "1", "标题 1", "标题1"}

TAIL_NUM_RE = re.compile(r"\((\d+)\)\s*$")
REF_RE = re.compile(r"(?P<prefix>(?:公?式|Equations?|Eqs?\.?)\s*)(?P<open>[（(])(?P<num>\d+)(?P<close>[）)])")

_CN_DIGITS = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}


def _parse_cn_int(s: str) -> int | None:
    if not s:
        return None
    if s == "十":
        return 10
    if "十" in s:
        parts = s.split("十", 1)
        tens = _CN_DIGITS.get(parts[0], 1) if parts[0] else 1
        ones = _CN_DIGITS.get(parts[1], 0) if parts[1] else 0
        if parts[0] and parts[0] not in _CN_DIGITS:
            return None
        if parts[1] and parts[1] not in _CN_DIGITS:
            return None
        return tens * 10 + ones
    if len(s) == 1 and s in _CN_DIGITS:
        return _CN_DIGITS[s]
    return None


def para_text(p) -> str:
    return para_w_text(p)


def replace_span(p, start: int, end: int, new: str) -> bool:
    """Replace the character span [start, end) of a paragraph's visible text."""
    return replace_para_span(p, start, end, new)


def _extract_chapter(p, text: str, current_chapter: int) -> int | None:
    if p.findall(f".//{{{W}}}object") or p.findall(f".//{{{M}}}oMath"):
        return None
    stripped = text.strip()
    if not stripped:
        return None
    if DECIMAL_HEADING_RE.match(stripped):
        return None

    m = HEADING_RE.match(stripped)
    if m:
        return int(m.group(1))

    m = ZH_CHAP_DIGIT_RE.match(stripped)
    if m:
        return int(m.group(1))

    m = ZH_CHAP_CN_RE.match(stripped)
    if m:
        val = _parse_cn_int(m.group(1))
        if val is not None:
            return val

    ppr = p.find(f"{{{W}}}pPr")
    if ppr is not None:
        pstyle = ppr.find(f"{{{W}}}pStyle")
        style_val = pstyle.get(f"{{{W}}}val", "") if pstyle is not None else ""
        if style_val in H1_STYLES:
            m = H1_STYLE_NUM_RE.match(stripped)
            if m:
                return int(m.group(1))
            if ppr.find(f"{{{W}}}numPr") is not None:
                return current_chapter + 1
    return None


def renumber(docx: str) -> dict:
    items = read_docx_items(docx)
    root = etree.fromstring(items["word/document.xml"])
    body = root.find(f"{{{W}}}body")

    chapter = 0
    seq = {}
    mapping = {}
    numbers = []
    warnings = []
    eq_para_ids = set()

    paragraphs = [el for el in body if el.tag == f"{{{W}}}p"]

    # pass 1: renumber display equations
    for p in paragraphs:
        text = para_text(p)
        ch = _extract_chapter(p, text, chapter)
        if ch is not None:
            chapter = ch
            continue
        if not p.findall(f".//{{{W}}}object"):
            continue
        m = TAIL_NUM_RE.search(text)
        if not m:
            continue
        if text[:m.start()].strip():
            continue
        if chapter == 0:
            warnings.append(f"equation outside chapter: {text.strip()[:40]}")
            continue
        old = int(m.group(1))
        seq[chapter] = seq.get(chapter, 0) + 1
        new = f"{chapter}-{seq[chapter]}"
        mapping[old] = new
        start = m.start()
        if not replace_span(p, start, start + len(f"({old})"), f"({new})"):
            warnings.append(f"could not rewrite number ({old})")
        eq_para_ids.add(id(p))
        numbers.append(new)

    # pass 2: update in-text references (skip renumbered equations)
    refs_updated = 0
    for p in paragraphs:
        if id(p) in eq_para_ids:
            continue
        text = para_text(p)
        matches = list(REF_RE.finditer(text))
        for m in reversed(matches):
            old = int(m.group("num"))
            if old not in mapping:
                continue
            replacement = (
                f"{m.group('prefix')}{m.group('open')}{mapping[old]}{m.group('close')}"
            )
            if not replace_span(p, m.start(), m.end(), replacement):
                warnings.append(f"could not rewrite reference ({old})")
                continue
            refs_updated += 1

    items["word/document.xml"] = etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True)
    write_docx_atomic(docx, items)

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
