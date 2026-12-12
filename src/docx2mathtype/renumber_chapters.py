"""Renumber display equations by chapter, e.g. (1) -> (2-1) or (2.1) or (A-1).

Scans level-1 chapter headings ("2  系统建模", "第2章 ...", "第二章 ...",
"Chapter 2 ...", "附录 A ...", or Word Heading 1 / outlineLvl=0 styles) while
ignoring Table of Contents blocks, TOC styles, lower headings, and body prose
sentences that happen to begin with "第N章...".

Supports:
  * dash ``(2-1)`` and dot ``(2.1)`` numbering styles (``--style``);
  * appendix chapters ``附录 A`` / ``Appendix A`` -> ``(A-1)`` / ``(A.1)``;
  * idempotent re-numbering when Agent edits add/remove equations in a doc
    already numbered as ``(2-1)`` / ``(2.1)`` / ``（1）`` / ``[1]``;
  * optional ``--auto-number`` to assign chapter numbers to unnumbered display
    MathType equations;
  * updating in-text references across both body paragraphs and table cells,
    including single and chained/range references (``式 (1)-(3)``,
    ``式 (1)~(3)``, ``方程 (2)``, ``Eqs. (1) and (2)``).

Usage:
    python -m docx2mathtype.renumber_chapters in.docx [--style dash|dot] [--auto-number] [--json]
"""

from __future__ import annotations

import argparse
import json
import re

from lxml import etree

from . import fix_numbering
from .io_utils import (
    M_NS,
    W_NS,
    XML_SPACE,
    collect_style_metadata,
    has_direct_omath,
    has_mathtype_object,
    has_non_equation_media,
    in_mc_fallback,
    is_code_paragraph,
    is_in_table,
    is_in_textbox,
    is_in_toc_sdt,
    para_style_id,
    para_w_text,
    read_docx_items,
    replace_para_span,
    write_docx_atomic,
)

W = W_NS
M = M_NS

HEADING_RE = re.compile(r"^([1-9]\d?)\s{2,}\S")
DECIMAL_HEADING_RE = re.compile(r"^\d+\.\d+")
ZH_CHAP_DIGIT_RE = re.compile(r"^第\s*([1-9]\d?)\s*章(.*)$")
ZH_CHAP_CN_RE = re.compile(r"^第([一二三四五六七八九十]+)章(.*)$")
EN_CHAP_RE = re.compile(r"^chapter\s+([1-9]\d?)(?:\b|[\s:.\-])", re.I)
ZH_APPENDIX_RE = re.compile(r"^附录\s*([A-Z])(?:\b|[\s:：、.\-]|$)")
EN_APPENDIX_RE = re.compile(r"^appendix\s+([A-Z])(?:\b|[\s:.\-]|$)", re.I)
H1_STYLE_NUM_RE = re.compile(r"^([1-9]\d?)(?:[\s.、]+\S)")

_TOC_LEADER_RE = re.compile(r"(?:\.{3,}|…{2,}|\t)\s*\d+\s*$")
_PROSE_PUNCT_RE = re.compile(r"[。，；？！,;]")
_ZH_PROSE_AFTER_CHAP_RE = re.compile(
    r"^(?:将|中|对|从|在|已|给出|讨论|介绍|分析|主要|详细|重点|进一步|首先|最后|采用|基于|针对|通过|如|见|为|的|是)"
)

_LABEL_PAT = r"(?:\d+|[A-Z])(?:[.-]\d+)?"
TAIL_NUM_RE = re.compile(
    rf"(?P<open>[(\[（])\s*(?P<label>{_LABEL_PAT})\s*(?P<close>[)\]）])\s*$"
)

_REF_TOKEN = rf"[(\[（]\s*(?:{_LABEL_PAT})\s*[)\]）]"
_REF_SEP = r"\s*(?:[-~～–—至到和与及、,]|and|to)\s*"
REF_CHAIN_RE = re.compile(
    rf"(?P<prefix>(?:公?式|方程|Equations?|Eqs?\.?)\s*)"
    rf"(?P<chain>{_REF_TOKEN}(?:{_REF_SEP}{_REF_TOKEN})*)"
)
REF_ITEM_RE = re.compile(
    rf"(?P<open>[(\[（])\s*(?P<label>{_LABEL_PAT})\s*(?P<close>[)\]）])"
)
_FLD_REF_RE = re.compile(r"\bREF\s+([A-Za-z_][A-Za-z0-9_]*)", re.I)
_FLD_GOTO_RE = re.compile(r"\bGOTOBUTTON\s+([A-Za-z_][A-Za-z0-9_]*)", re.I)
_CACHED_LABEL_RE = re.compile(rf"(?P<open>[(\[（])?\s*(?P<label>{_LABEL_PAT})\s*(?P<close>[)\]）])?")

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


def _looks_like_plain_heading(stripped: str, tail_after_zh: str | None = None) -> bool:
    if len(stripped) > 60:
        return False
    if _TOC_LEADER_RE.search(stripped):
        return False
    if _PROSE_PUNCT_RE.search(stripped):
        return False
    if stripped.endswith((".", ":", "：")):
        return False
    if tail_after_zh is not None:
        if tail_after_zh and not tail_after_zh[0].isspace() and tail_after_zh[0] not in ":：、.-":
            if _ZH_PROSE_AFTER_CHAP_RE.match(tail_after_zh):
                return False
    return True


def _is_toc_or_lower_heading(p, style_meta: dict) -> tuple[bool, bool]:
    """Return ``(skip_as_non_chapter, is_heading_1)`` for paragraph ``p``."""
    if is_in_toc_sdt(p) or is_in_table(p) or is_in_textbox(p):
        return True, False
    if is_code_paragraph(p, style_meta):
        return True, False

    sid = para_style_id(p)
    sid_low = sid.strip().lower()
    if sid in style_meta["toc_styles"] or sid_low.startswith("toc") or "目录" in sid_low:
        return True, False

    ppr = p.find(f"{{{W}}}pPr")
    direct_outline = None
    if ppr is not None:
        ol = ppr.find(f"{{{W}}}outlineLvl")
        if ol is not None:
            try:
                direct_outline = int(ol.get(f"{{{W}}}val", ""))
            except ValueError:
                pass
    if direct_outline is not None:
        if direct_outline == 0:
            return False, True
        return True, False

    if sid in style_meta["lower_heading_styles"]:
        return True, False
    if re.match(r"^(?:heading\s*[2-9]|标题\s*[2-9]|[2-9])$", sid_low):
        return True, False

    is_h1 = sid in style_meta["h1_styles"]
    return False, is_h1


def _extract_chapter(
    p,
    text: str,
    last_numeric_chapter: int,
    style_meta: dict | None = None,
) -> str | None:
    if has_mathtype_object(p) or has_direct_omath(p):
        return None
    stripped = text.strip()
    if not stripped:
        return None
    if DECIMAL_HEADING_RE.match(stripped):
        return None

    meta = style_meta or collect_style_metadata({})
    skip, is_h1 = _is_toc_or_lower_heading(p, meta)
    if skip:
        return None
    if _TOC_LEADER_RE.search(stripped):
        return None

    # Appendix heading (附录 A / Appendix A)
    m = ZH_APPENDIX_RE.match(stripped) or EN_APPENDIX_RE.match(stripped)
    if m and (is_h1 or _looks_like_plain_heading(stripped)):
        return m.group(1).upper()

    # Chinese chapter heading with Arabic digits (第2章 ...)
    m = ZH_CHAP_DIGIT_RE.match(stripped)
    if m:
        if is_h1 or _looks_like_plain_heading(stripped, tail_after_zh=m.group(2)):
            return str(int(m.group(1)))

    # Chinese chapter heading with Chinese numerals (第二章 ...)
    m = ZH_CHAP_CN_RE.match(stripped)
    if m:
        val = _parse_cn_int(m.group(1))
        if val is not None and (is_h1 or _looks_like_plain_heading(stripped, tail_after_zh=m.group(2))):
            return str(val)

    # English chapter heading (Chapter 2 ...)
    m = EN_CHAP_RE.match(stripped)
    if m and (is_h1 or _looks_like_plain_heading(stripped)):
        return str(int(m.group(1)))

    # Numeric heading separated by 2+ spaces ("2  系统建模")
    m = HEADING_RE.match(stripped)
    if m and (is_h1 or _looks_like_plain_heading(stripped)):
        return str(int(m.group(1)))

    # Explicit Heading 1 / outlineLvl=0 style
    if is_h1:
        m = H1_STYLE_NUM_RE.match(stripped)
        if m:
            return str(int(m.group(1)))
        ppr = p.find(f"{{{W}}}pPr")
        if ppr is not None and ppr.find(f"{{{W}}}numPr") is not None:
            return str(last_numeric_chapter + 1)

    return None


def _chapter_sort_key(ch: str) -> tuple[int, int, str]:
    if ch.isdigit():
        return (0, int(ch), "")
    return (1, 0, ch)


def _extract_field_target(instr: str) -> str | None:
    m = _FLD_REF_RE.search(instr)
    if m:
        return m.group(1)
    m = _FLD_GOTO_RE.search(instr)
    if m:
        return m.group(1)
    return None


def _rewrite_cached_ref_text(text: str, new_label: str) -> str:
    m = _CACHED_LABEL_RE.search(text)
    if not m:
        return f"({new_label})"
    open_ch = m.group("open") or ""
    close_ch = m.group("close") or ""
    if open_ch and close_ch:
        repl = f"{open_ch}{new_label}{close_ch}"
    else:
        repl = new_label
    return text[:m.start()] + repl + text[m.end():]


def _update_native_ref_fields_in_para(
    p, bookmark_to_new: dict[str, str]
) -> tuple[int, set[int]]:
    """Update cached text of ``REF`` / ``GOTOBUTTON`` fields in ``p`` whose target
    bookmark belongs to a renumbered equation.

    Returns ``(updated_count, protected_run_ids)`` so plain-text reference sync
    does not double-rewrite runs belonging to native fields.
    """
    updated = 0
    protected_runs: set[int] = set()

    # 1. <w:fldSimple w:instr="REF ...">
    for fs in p.findall(f"{{{W}}}fldSimple"):
        instr = fs.get(f"{{{W}}}instr") or ""
        target = _extract_field_target(instr)
        if not target:
            continue
        for r in fs.findall(f"{{{W}}}r"):
            protected_runs.add(id(r))
        if target not in bookmark_to_new:
            continue
        new_lbl = bookmark_to_new[target]
        t_els = fs.findall(f".//{{{W}}}t")
        if t_els:
            full = "".join(t.text or "" for t in t_els)
            t_els[0].set(XML_SPACE, "preserve")
            t_els[0].text = _rewrite_cached_ref_text(full, new_lbl)
            for extra in t_els[1:]:
                extra.text = ""
            updated += 1

    # 2. Complex fields: fldChar begin -> instrText -> fldChar separate -> display runs -> fldChar end
    state = "idle"  # idle | instr | result
    depth = 0
    instr_parts: list[str] = []
    result_runs: list[etree._Element] = []

    for child in list(p):
        if child.tag != f"{{{W}}}r":
            continue
        fc = child.find(f"{{{W}}}fldChar")
        ftype = fc.get(f"{{{W}}}fldCharType") if fc is not None else None
        if ftype == "begin":
            if depth == 0:
                state = "instr"
                instr_parts = []
                result_runs = []
            depth += 1
            protected_runs.add(id(child))
            continue
        if ftype == "separate":
            if depth == 1:
                state = "result"
            protected_runs.add(id(child))
            continue
        if ftype == "end":
            protected_runs.add(id(child))
            if depth == 1:
                target = _extract_field_target("".join(instr_parts))
                if target and target in bookmark_to_new and result_runs:
                    t_els = [t for r in result_runs for t in r.findall(f"{{{W}}}t")]
                    if t_els:
                        full = "".join(t.text or "" for t in t_els)
                        t_els[0].set(XML_SPACE, "preserve")
                        t_els[0].text = _rewrite_cached_ref_text(full, bookmark_to_new[target])
                        for extra in t_els[1:]:
                            extra.text = ""
                        updated += 1
                state = "idle"
                instr_parts = []
                result_runs = []
            depth = max(0, depth - 1)
            continue

        if depth > 0:
            protected_runs.add(id(child))
            if state == "instr":
                for it in child.findall(f"{{{W}}}instrText"):
                    instr_parts.append(it.text or "")
            elif state == "result":
                result_runs.append(child)

    return updated, protected_runs


def _max_bookmark_id(root) -> int:
    mx = 0
    for bm in root.iter(f"{{{W}}}bookmarkStart"):
        try:
            mx = max(mx, int(bm.get(f"{{{W}}}id") or 0))
        except ValueError:
            pass
    return mx


def _tighten_number_bookmarks(p, new_label: str) -> list[str]:
    """Ensure non-``_GoBack`` bookmarks in display-equation paragraph ``p`` wrap
    ONLY the equation-number run (not the equation object or leading tab), so
    Word ``REF`` fields expand cleanly to ``(2-1)`` without pulling the equation
    or tab into prose. Returns list of bookmark names in ``p``."""
    target_run = fix_numbering._find_number_run(p, f"({new_label})")
    names: list[str] = []
    bm_ends_by_id = {
        (be.get(f"{{{W}}}id") or ""): be
        for be in p.findall(f"{{{W}}}bookmarkEnd")
    }
    for bs in list(p.findall(f"{{{W}}}bookmarkStart")):
        bname = bs.get(f"{{{W}}}name") or ""
        if not bname or bname.startswith("_GoBack"):
            continue
        names.append(bname)
        bid = bs.get(f"{{{W}}}id") or ""
        be = bm_ends_by_id.get(bid)
        if target_run is not None and be is not None:
            # Move bs immediately before target_run and be immediately after target_run
            # (or after the last run if the label spans trailing runs)
            children = list(p)
            if bs in children and target_run in children:
                idx_bs = children.index(bs)
                idx_tr = children.index(target_run)
                # Tighten if bookmark started before an object/tab preceding target_run
                if idx_bs < idx_tr:
                    between = children[idx_bs + 1:idx_tr]
                    if any(
                        c.tag == f"{{{W}}}r"
                        and (c.find(f"{{{W}}}object") is not None or c.find(f"{{{W}}}tab") is not None)
                        for c in between
                    ):
                        p.remove(bs)
                        target_run.addprevious(bs)
                        p.remove(be)
                        # Place be right after the run containing the closing ')'
                        end_anchor = target_run
                        nxt = end_anchor.getnext()
                        while nxt is not None and nxt.tag == f"{{{W}}}r":
                            ntxt = "".join(t.text or "" for t in nxt.findall(f"{{{W}}}t"))
                            if ")" in ntxt or "）" in ntxt or "]" in ntxt:
                                end_anchor = nxt
                                break
                            if not ntxt.strip():
                                break
                            end_anchor = nxt
                            nxt = end_anchor.getnext()
                        end_anchor.addnext(be)
    return names


def _ensure_number_bookmark(p, new_label: str, next_bm_id: int) -> tuple[str | None, int, bool]:
    """Ensure the trailing equation number run in ``p`` has a Word bookmark.

    Returns ``(bookmark_name, updated_next_bm_id, created)``.
    """
    for bm in p.findall(f"{{{W}}}bookmarkStart"):
        name = bm.get(f"{{{W}}}name") or ""
        if name and not name.startswith("_GoBack"):
            return name, next_bm_id, False

    target_run = fix_numbering._find_number_run(p, f"({new_label})")
    if target_run is None:
        return None, next_bm_id, False

    safe = re.sub(r"[^A-Za-z0-9_]", "_", new_label)
    bm_name = f"_docx2mt_eq_{safe}"
    bm_id = str(next_bm_id)
    bm_start = etree.Element(f"{{{W}}}bookmarkStart")
    bm_start.set(f"{{{W}}}id", bm_id)
    bm_start.set(f"{{{W}}}name", bm_name)
    bm_end = etree.Element(f"{{{W}}}bookmarkEnd")
    bm_end.set(f"{{{W}}}id", bm_id)
    target_run.addprevious(bm_start)
    target_run.addnext(bm_end)
    return bm_name, next_bm_id + 1, True


def _replace_span_with_ref_field(
    p, start: int, end: int, display_text: str, bookmark_name: str
) -> bool:
    """Replace visible text span ``[start, end)`` in ``p`` with a Word ``REF`` field."""
    import copy

    runs = [r for r in p.findall(f"{{{W}}}r") if not in_mc_fallback(r)]
    pos = 0
    hit: list[tuple[etree._Element, int, int, str]] = []
    for r in runs:
        rt = "".join(t.text or "" for t in r.findall(f"{{{W}}}t"))
        r_start, r_end = pos, pos + len(rt)
        pos = r_end
        if r_end > start and r_start < end:
            hit.append((r, r_start, r_end, rt))
    if not hit:
        return False

    first_r, f_start, f_end, f_txt = hit[0]
    last_r, l_start, l_end, l_txt = hit[-1]
    rpr = first_r.find(f"{{{W}}}rPr")

    prefix = f_txt[:max(0, start - f_start)]
    suffix = l_txt[max(0, end - l_start):]

    def _make_r(txt: str | None = None, *, fld_char: str | None = None, instr: str | None = None):
        nr = etree.Element(f"{{{W}}}r")
        if rpr is not None:
            nr.append(copy.deepcopy(rpr))
        if fld_char is not None:
            fc = etree.SubElement(nr, f"{{{W}}}fldChar")
            fc.set(f"{{{W}}}fldCharType", fld_char)
        if instr is not None:
            it = etree.SubElement(nr, f"{{{W}}}instrText")
            it.set(XML_SPACE, "preserve")
            it.text = instr
        if txt is not None:
            t = etree.SubElement(nr, f"{{{W}}}t")
            t.set(XML_SPACE, "preserve")
            t.text = txt
        return nr

    field_nodes = []
    if prefix:
        field_nodes.append(_make_r(prefix))
    field_nodes.extend([
        _make_r(fld_char="begin"),
        _make_r(instr=f" REF {bookmark_name} \\h "),
        _make_r(fld_char="separate"),
        _make_r(display_text),
        _make_r(fld_char="end"),
    ])
    if suffix:
        field_nodes.append(_make_r(suffix))

    anchor = first_r
    for node in field_nodes:
        anchor.addprevious(node)
    for r, _rs, _re, _rt in hit:
        p.remove(r)
    return True


def _protected_char_ranges(p, protected_runs: set[int]) -> list[tuple[int, int]]:
    if not protected_runs:
        return []
    ranges: list[tuple[int, int]] = []
    pos = 0
    for r in p.iter(f"{{{W}}}r"):
        if in_mc_fallback(r):
            continue
        rlen = sum(len(t.text or "") for t in r.findall(f"{{{W}}}t"))
        if id(r) in protected_runs and rlen > 0:
            ranges.append((pos, pos + rlen))
        pos += rlen
    return ranges


def renumber(
    docx: str,
    style: str = "dash",
    auto_number: bool = False,
    *,
    link_refs: bool = False,
) -> dict:
    if style not in ("dash", "dot"):
        raise ValueError(f"Unsupported numbering style {style!r}; expected 'dash' or 'dot'")
    sep = "." if style == "dot" else "-"

    items = read_docx_items(docx)
    style_meta = collect_style_metadata(items)
    root = etree.fromstring(items["word/document.xml"])
    body = root.find(f"{{{W}}}body")

    chapter: str | None = None
    last_numeric_chapter = 0
    seq: dict[str, int] = {}
    mapping: dict[str, str] = {}
    ambiguous_old: set[str] = set()
    numbers: list[str] = []
    warnings: list[str] = []
    eq_para_ids: set[int] = set()
    bookmark_to_new: dict[str, str] = {}
    label_to_bookmark: dict[str, str] = {}
    auto_numbered = 0
    bookmarks_created = 0
    next_bm_id = _max_bookmark_id(root) + 1

    paragraphs = [el for el in body if el.tag == f"{{{W}}}p"] if body is not None else []

    # pass 1: renumber (and optionally auto-number) display equations
    for p in paragraphs:
        if in_mc_fallback(p) or is_in_toc_sdt(p):
            continue
        text = para_text(p)
        ch = _extract_chapter(p, text, last_numeric_chapter, style_meta)
        if ch is not None:
            chapter = ch
            if ch.isdigit():
                last_numeric_chapter = int(ch)
            continue
        if not has_mathtype_object(p) or has_non_equation_media(p):
            continue

        m = TAIL_NUM_RE.search(text)
        if m:
            if text[:m.start()].strip():
                continue
            if chapter is None:
                warnings.append(f"equation outside chapter: {text.strip()[:40]}")
                continue
            old = m.group("label")
            seq[chapter] = seq.get(chapter, 0) + 1
            new = f"{chapter}{sep}{seq[chapter]}"
            if old in mapping and mapping[old] != new:
                ambiguous_old.add(old)
            else:
                mapping[old] = new
            tok_end = m.end("close")
            if not replace_span(p, m.start(), tok_end, f"({new})"):
                warnings.append(f"could not rewrite number ({old})")
            # Tighten & record existing bookmarks in this equation paragraph for native REF sync
            for bname in _tighten_number_bookmarks(p, new):
                bookmark_to_new[bname] = new
                label_to_bookmark.setdefault(new, bname)
            if link_refs:
                bname, next_bm_id, created = _ensure_number_bookmark(p, new, next_bm_id)
                if bname:
                    bookmark_to_new[bname] = new
                    label_to_bookmark[new] = bname
                if created:
                    bookmarks_created += 1
            eq_para_ids.add(id(p))
            numbers.append(new)
        elif auto_number and not text.strip():
            if chapter is None:
                warnings.append("unnumbered display equation outside chapter")
                continue
            seq[chapter] = seq.get(chapter, 0) + 1
            new = f"{chapter}{sep}{seq[chapter]}"
            tab_r = etree.SubElement(p, f"{{{W}}}r")
            etree.SubElement(tab_r, f"{{{W}}}tab")
            num_r = etree.SubElement(p, f"{{{W}}}r")
            num_t = etree.SubElement(num_r, f"{{{W}}}t")
            num_t.set(XML_SPACE, "preserve")
            num_t.text = f"({new})"
            if link_refs:
                bname, next_bm_id, created = _ensure_number_bookmark(p, new, next_bm_id)
                if bname:
                    bookmark_to_new[bname] = new
                    label_to_bookmark[new] = bname
                if created:
                    bookmarks_created += 1
            eq_para_ids.add(id(p))
            numbers.append(new)
            auto_numbered += 1

    if auto_numbered > 0:
        fix_numbering._ensure_tabs_root(root)

    if ambiguous_old:
        warnings.append(
            f"duplicate source equation label(s) skipped in reference sync: "
            f"{', '.join(sorted(ambiguous_old))}"
        )

    active_map = {k: v for k, v in mapping.items() if k not in ambiguous_old and k != v}
    # When --link-refs is active, also link references whose label stayed identical (e.g. already 1-1)
    link_map = {k: v for k, v in mapping.items() if k not in ambiguous_old} if link_refs else active_map

    # pass 2: update native REF/GOTOBUTTON fields and in-text references
    refs_updated = 0
    ref_fields_updated = 0
    linked_refs_created = 0
    if bookmark_to_new or link_map:
        for p in root.iter(f"{{{W}}}p"):
            if id(p) in eq_para_ids or in_mc_fallback(p) or is_in_toc_sdt(p):
                continue
            if is_code_paragraph(p, style_meta):
                continue

            # 2a. Sync cached text of existing Word REF / MathType GOTOBUTTON fields
            n_fld, protected_runs = _update_native_ref_fields_in_para(p, bookmark_to_new)
            ref_fields_updated += n_fld

            if not link_map:
                continue
            text = para_text(p)
            if not text:
                continue
            prot_ranges = _protected_char_ranges(p, protected_runs)
            spans: list[tuple[int, int, str, str]] = []
            for cm in REF_CHAIN_RE.finditer(text):
                chain_off = cm.start("chain")
                chain_txt = cm.group("chain")
                for im in REF_ITEM_RE.finditer(chain_txt):
                    old = im.group("label")
                    if old not in link_map:
                        continue
                    s_pos = chain_off + im.start()
                    e_pos = chain_off + im.end()
                    if any(not (e_pos <= ps or s_pos >= pe) for ps, pe in prot_ranges):
                        continue
                    new_lbl = link_map[old]
                    repl = f"{im.group('open')}{new_lbl}{im.group('close')}"
                    spans.append((s_pos, e_pos, repl, new_lbl))
            for s, e, repl, new_lbl in reversed(spans):
                if link_refs and new_lbl in label_to_bookmark:
                    if _replace_span_with_ref_field(p, s, e, repl, label_to_bookmark[new_lbl]):
                        linked_refs_created += 1
                        if new_lbl != text[s + 1:e - 1].strip():
                            refs_updated += 1
                        continue
                if not replace_span(p, s, e, repl):
                    warnings.append(f"could not rewrite reference at [{s}:{e}]")
                    continue
                refs_updated += 1

    items["word/document.xml"] = etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True)
    write_docx_atomic(docx, items)

    ordered_chapters = {k: seq[k] for k in sorted(seq, key=_chapter_sort_key)}
    return {
        "style": style,
        "chapters": ordered_chapters,
        "equations": len(numbers),
        "auto_numbered": auto_numbered,
        "numbers": numbers,
        "references_updated": refs_updated,
        "ref_fields_updated": ref_fields_updated,
        "bookmarks_created": bookmarks_created,
        "linked_refs_created": linked_refs_created,
        "mapping": mapping,
        "warnings": warnings,
    }


def main():
    ap = argparse.ArgumentParser(
        description="Renumber display equations by chapter, e.g. (2-1) or (2.1)")
    ap.add_argument("docx")
    ap.add_argument("--style", choices=("dash", "dot"), default="dash",
                    help="chapter-equation separator: dash (2-1) or dot (2.1)")
    ap.add_argument("--auto-number", action="store_true",
                    help="also assign chapter numbers to unnumbered display equations")
    ap.add_argument("--link-refs", action="store_true",
                    help="wrap equation numbers in Word bookmarks and convert matched text refs to Word REF fields")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()
    report = renumber(
        args.docx,
        style=args.style,
        auto_number=args.auto_number,
        link_refs=args.link_refs,
    )
    print(json.dumps(report, ensure_ascii=False, indent=1 if not args.json
                     else None))


if __name__ == "__main__":
    main()
