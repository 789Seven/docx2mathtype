"""Fallback: turn remaining LaTeX text formulas into Word OMML equations.

When MathType conversion fails for a formula, the document still contains the
raw LaTeX text ``$...$`` / ``$$...$$`` / ``\\[...\\]``.  This script replaces
those leftovers with native Word equations (OMML) so the document at least
renders; it is a degraded fallback, not a MathType substitute.

Pipeline: latex2mathml -> MathML -> MML2OMML.XSL (or pure-Python fallback) -> oMath.

Usage:
    python -m docx2mathtype.fallback_omml document.docx [--json]

Limitations:
  * only contiguous text runs containing leftover LaTeX are rewritten; existing
    MathType objects and unrelated run formatting are preserved;
  * equations inside table cells are left untouched unless include_tables=True.
"""

from __future__ import annotations

import argparse
import copy
import json
import os
import re

from lxml import etree
from latex2mathml.converter import convert as latex2mathml

from .io_utils import (
    FORMULA_RE,
    M_NS,
    W_NS,
    XML_SPACE,
    collect_style_metadata,
    in_mc_fallback,
    is_code_paragraph,
    is_in_table,
    is_likely_currency,
    read_docx_items,
    write_docx_atomic,
)

W = W_NS
M = M_NS

EQ_RE = FORMULA_RE

_NARY_CHARS = {"\u2211", "\u222b", "\u220f", "\u22c2", "\u22c3"}
_ACCENT_CHARS = {"^", "\u02c6", "\u0302", "~", "\u02dc", "\u0303", "\u00af", "\u02c9", "\u0304", "\u2192", "\u20d7", "\u02d9", "\u0307", "\u00a8", "\u0308"}


def find_mml2omml_xsl() -> str:
    env = os.environ.get("MML2OMML_XSL")
    if env and os.path.isfile(env):
        return env
    candidates = [
        r"C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL",
        r"C:\Program Files\Microsoft Office\root\Office15\MML2OMML.XSL",
        r"C:\Program Files (x86)\Microsoft Office\root\Office16\MML2OMML.XSL",
    ]
    for path in candidates:
        if os.path.isfile(path):
            return path
    raise FileNotFoundError(
        "MML2OMML.XSL not found; set the MML2OMML_XSL environment variable")


def _load_mml2omml_xsl():
    try:
        return etree.XSLT(etree.parse(find_mml2omml_xsl()))
    except FileNotFoundError:
        return None


def _m(tag: str) -> str:
    return f"{{{M}}}{tag}"


def _m_el(tag: str, *children, **attrs) -> etree._Element:
    el = etree.Element(_m(tag), **attrs)
    for ch in children:
        if ch is not None:
            el.append(ch)
    return el


def _local(el) -> str:
    return etree.QName(el).localname


def _element_text(el) -> str:
    return "".join(el.itertext()).strip()


def _omml_run(text: str, normal: bool = False, sty: str | None = None) -> etree._Element:
    r = etree.Element(_m("r"))
    style_val = sty or ("p" if normal else None)
    if style_val:
        rpr = etree.SubElement(r, _m("rPr"))
        etree.SubElement(rpr, _m("sty"), {_m("val"): style_val})
    t = etree.SubElement(r, _m("t"))
    t.set(XML_SPACE, "preserve")
    t.text = text
    return r


def _convert_mml_children(el, container: etree._Element) -> None:
    tag = _local(el)
    kids = list(el)

    if tag == "mrow" and len(kids) == 2:
        # Handle latex2mathml's ``cases`` pattern: <mrow><mo fence="true">{</mo><mtable>...</mtable></mrow>
        if _local(kids[0]) == "mo" and kids[0].get("fence") == "true" and _local(kids[1]) == "mtable":
            beg = (kids[0].text or "").strip()
            if beg:
                d = _m_el("d")
                dpr = etree.SubElement(d, _m("dPr"))
                etree.SubElement(dpr, _m("begChr"), {_m("val"): beg})
                etree.SubElement(dpr, _m("sepChr"), {_m("val"): ""})
                etree.SubElement(dpr, _m("endChr"), {_m("val"): ""})
                e = etree.SubElement(d, _m("e"))
                _convert_mml_children(kids[1], e)
                container.append(d)
                return

    if tag in ("math", "mrow", "mstyle", "mpadded", "semantics", "mtd"):
        for c in kids:
            _convert_mml_children(c, container)
        return

    if tag in ("mi", "mn", "mo", "mtext"):
        txt = (el.text or "")
        if txt == "" and not kids:
            return
        if txt == "" and kids:
            for c in kids:
                _convert_mml_children(c, container)
            return
        stripped = txt.strip()
        variant = (el.get("mathvariant") or "").strip().lower()
        sty = None
        if variant == "bold":
            sty = "b"
        elif variant == "bold-italic":
            sty = "bi"
        elif variant == "normal":
            sty = "p"
        is_upright = (tag == "mtext") or (
            tag == "mi" and len(stripped) > 1 and stripped.isalpha()
        )
        container.append(_omml_run(txt, normal=is_upright, sty=sty))
        return

    if tag == "mspace":
        container.append(_omml_run(" ", normal=True))
        return

    if tag == "mfrac" and len(kids) == 2:
        f = _m_el("f")
        num = etree.SubElement(f, _m("num"))
        den = etree.SubElement(f, _m("den"))
        _convert_mml_children(kids[0], num)
        _convert_mml_children(kids[1], den)
        container.append(f)
        return

    if tag == "msqrt":
        rad = _m_el("rad")
        rpr = etree.SubElement(rad, _m("radPr"))
        etree.SubElement(rpr, _m("degHide"), {_m("val"): "1"})
        etree.SubElement(rad, _m("deg"))
        e = etree.SubElement(rad, _m("e"))
        for c in kids:
            _convert_mml_children(c, e)
        container.append(rad)
        return

    if tag == "mroot" and len(kids) == 2:
        rad = _m_el("rad")
        deg = etree.SubElement(rad, _m("deg"))
        e = etree.SubElement(rad, _m("e"))
        _convert_mml_children(kids[1], deg)
        _convert_mml_children(kids[0], e)
        container.append(rad)
        return

    if tag == "msup" and len(kids) == 2:
        ssup = _m_el("sSup")
        e = etree.SubElement(ssup, _m("e"))
        sup = etree.SubElement(ssup, _m("sup"))
        _convert_mml_children(kids[0], e)
        _convert_mml_children(kids[1], sup)
        container.append(ssup)
        return

    if tag == "msub" and len(kids) == 2:
        ssub = _m_el("sSub")
        e = etree.SubElement(ssub, _m("e"))
        sub = etree.SubElement(ssub, _m("sub"))
        _convert_mml_children(kids[0], e)
        _convert_mml_children(kids[1], sub)
        container.append(ssub)
        return

    if tag in ("msubsup", "munderover") and len(kids) == 3:
        base_txt = _element_text(kids[0])
        if base_txt in _NARY_CHARS:
            nary = _m_el("nary")
            npr = etree.SubElement(nary, _m("naryPr"))
            etree.SubElement(npr, _m("chr"), {_m("val"): base_txt})
            sub = etree.SubElement(nary, _m("sub"))
            sup = etree.SubElement(nary, _m("sup"))
            etree.SubElement(nary, _m("e"))
            _convert_mml_children(kids[1], sub)
            _convert_mml_children(kids[2], sup)
            container.append(nary)
            return
        ssubsup = _m_el("sSubSup")
        e = etree.SubElement(ssubsup, _m("e"))
        sub = etree.SubElement(ssubsup, _m("sub"))
        sup = etree.SubElement(ssubsup, _m("sup"))
        _convert_mml_children(kids[0], e)
        _convert_mml_children(kids[1], sub)
        _convert_mml_children(kids[2], sup)
        container.append(ssubsup)
        return

    if tag == "munder" and len(kids) == 2:
        base_txt = _element_text(kids[0])
        if base_txt in _NARY_CHARS:
            nary = _m_el("nary")
            npr = etree.SubElement(nary, _m("naryPr"))
            etree.SubElement(npr, _m("chr"), {_m("val"): base_txt})
            sub = etree.SubElement(nary, _m("sub"))
            etree.SubElement(nary, _m("sup"))
            etree.SubElement(nary, _m("e"))
            _convert_mml_children(kids[1], sub)
            container.append(nary)
            return
        lim = _m_el("limLow")
        e = etree.SubElement(lim, _m("e"))
        lo = etree.SubElement(lim, _m("lim"))
        _convert_mml_children(kids[0], e)
        _convert_mml_children(kids[1], lo)
        container.append(lim)
        return

    if tag == "mover" and len(kids) == 2:
        base_txt = _element_text(kids[0])
        over_txt = _element_text(kids[1])
        if base_txt in _NARY_CHARS:
            nary = _m_el("nary")
            npr = etree.SubElement(nary, _m("naryPr"))
            etree.SubElement(npr, _m("chr"), {_m("val"): base_txt})
            etree.SubElement(nary, _m("sub"))
            sup = etree.SubElement(nary, _m("sup"))
            etree.SubElement(nary, _m("e"))
            _convert_mml_children(kids[1], sup)
            container.append(nary)
            return
        if over_txt in _ACCENT_CHARS:
            acc = _m_el("acc")
            apr = etree.SubElement(acc, _m("accPr"))
            etree.SubElement(apr, _m("chr"), {_m("val"): over_txt})
            e = etree.SubElement(acc, _m("e"))
            _convert_mml_children(kids[0], e)
            container.append(acc)
            return
        lim = _m_el("limUpp")
        e = etree.SubElement(lim, _m("e"))
        hi = etree.SubElement(lim, _m("lim"))
        _convert_mml_children(kids[0], e)
        _convert_mml_children(kids[1], hi)
        container.append(lim)
        return

    if tag == "mfenced":
        d = _m_el("d")
        dpr = etree.SubElement(d, _m("dPr"))
        etree.SubElement(dpr, _m("begChr"), {_m("val"): el.get("open", "(")})
        etree.SubElement(dpr, _m("endChr"), {_m("val"): el.get("close", ")")})
        e = etree.SubElement(d, _m("e"))
        for c in kids:
            _convert_mml_children(c, e)
        container.append(d)
        return

    if tag == "mtable":
        mat = _m_el("m")
        rows = [tr for tr in kids if _local(tr) == "mtr"]
        # Determine per-column horizontal alignment (ECMA-376 <m:mPr><m:mcs>)
        col_aligns: list[str] = []
        table_aligns = (el.get("columnalign") or "").split()
        if rows:
            first_tds = [td for td in rows[0] if _local(td) == "mtd"]
            for col_i, td in enumerate(first_tds):
                ca = td.get("columnalign") or (
                    table_aligns[col_i] if col_i < len(table_aligns) else "center"
                )
                if ca not in ("left", "center", "right"):
                    ca = "center"
                col_aligns.append(ca)
        if col_aligns:
            mpr = etree.SubElement(mat, _m("mPr"))
            mcs = etree.SubElement(mpr, _m("mcs"))
            for ca in col_aligns:
                mc = etree.SubElement(mcs, _m("mc"))
                mcpr = etree.SubElement(mc, _m("mcPr"))
                etree.SubElement(mcpr, _m("count"), {_m("val"): "1"})
                etree.SubElement(mcpr, _m("mcJc"), {_m("val"): ca})
        for tr in rows:
            mr = etree.SubElement(mat, _m("mr"))
            for td in tr:
                if _local(td) != "mtd":
                    continue
                # ECMA-376: <m:mr> directly contains <m:e> elements (NOT <m:mc>)
                e = etree.SubElement(mr, _m("e"))
                _convert_mml_children(td, e)
        container.append(mat)
        return

    if tag == "mphantom":
        phant = _m_el("phant")
        e = etree.SubElement(phant, _m("e"))
        for c in kids:
            _convert_mml_children(c, e)
        container.append(phant)
        return

    for c in kids:
        _convert_mml_children(c, container)


def mathml_to_omml(mml_el: etree._Element) -> etree._Element:
    """Pure-Python MathML -> OMML (<m:oMath>) fallback converter."""
    omath = etree.Element(_m("oMath"), nsmap={"m": M, "w": W})
    _convert_mml_children(mml_el, omath)
    return omath


_L2M_ARG_RE = re.compile(r"\\arg(?![A-Za-z])")
_L2M_OPNAME_RE = re.compile(r"\\operatorname\*?\s*\{")
_L2M_BIG_DELIM_RE = re.compile(r"\\(?:[bB]igg?[lrm]?)(?=\s*(?:\\[{}|]|[\[\]()|]))")


def _normalize_for_latex2mathml(latex: str) -> str:
    """Rewrite LaTeX macros that ``latex2mathml`` does not support cleanly."""
    out = _L2M_ARG_RE.sub(r"\\mathrm{arg}", latex)
    out = _L2M_OPNAME_RE.sub(r"\\mathrm{", out)
    out = _L2M_BIG_DELIM_RE.sub("", out)
    return out


def _has_empty_omml_delimiter(omml_root) -> bool:
    """Detect Microsoft ``MML2OMML.XSL`` fence-pairing bug where ``\\|x\\|_2`` or
    ``|x|_2`` drops the entire enclosed expression into ``<m:d><m:e/></m:d>``."""
    for d in omml_root.findall(f".//{{{M}}}d"):
        es = d.findall(f"{{{M}}}e")
        if es and all(len(e) == 0 and not (e.text or "").strip() for e in es):
            return True
    return False


def latex_to_omml(latex: str, xsl=None) -> str:
    mml = latex2mathml(_normalize_for_latex2mathml(latex))
    mml_root = etree.fromstring(mml.encode("utf-8"))
    if xsl is not None:
        result = xsl(mml_root)
        omml_root = result.getroot()
        if not _has_empty_omml_delimiter(omml_root):
            return etree.tostring(omml_root, encoding="unicode")
    return etree.tostring(mathml_to_omml(mml_root), encoding="unicode")


def _is_pure_text_run(el) -> bool:
    """True if ``el`` is a <w:r> holding only text/tabs (no objects, fields)."""
    if el.tag != f"{{{W}}}r":
        return False
    allowed = {f"{{{W}}}rPr", f"{{{W}}}t", f"{{{W}}}tab"}
    for child in el:
        if child.tag not in allowed:
            return False
    return el.find(f"{{{W}}}t") is not None


class _Builder:
    def __init__(self, xsl=None, include_tables: bool = False, style_meta: dict | None = None):
        self.xsl = xsl
        self.include_tables = include_tables
        self.style_meta = style_meta
        self.inline = 0
        self.display = 0
        self.rebuilt = 0

    def text_run(self, text: str, rpr=None):
        r = etree.Element(f"{{{W}}}r")
        if rpr is not None:
            r.append(copy.deepcopy(rpr))
        parts = text.split("\t")
        for i, part in enumerate(parts):
            if i:
                etree.SubElement(r, f"{{{W}}}tab")
            if part:
                t = etree.SubElement(r, f"{{{W}}}t")
                t.set(XML_SPACE, "preserve")
                t.text = part
        return r

    def _run_text(self, r) -> str:
        parts = []
        for child in r:
            if child.tag == f"{{{W}}}t":
                parts.append(child.text or "")
            elif child.tag == f"{{{W}}}tab":
                parts.append("\t")
        return "".join(parts)

    def _run_spans(self, runs):
        spans = []
        pos = 0
        for r in runs:
            rt = self._run_text(r)
            spans.append((r, pos, pos + len(rt)))
            pos += len(rt)
        return spans

    def _text_nodes(self, runs, spans, start: int, end: int):
        """Rebuild a text span run by run so each fragment keeps its own rPr."""
        nodes = []
        for r, r_start, r_end in spans:
            a = max(start, r_start)
            b = min(end, r_end)
            if a < b:
                text = self._run_text(r)[a - r_start:b - r_start]
                if text:
                    nodes.append(self.text_run(text, r.find(f"{{{W}}}rPr")))
        return nodes

    def build_paragraph(self, para) -> bool:
        if in_mc_fallback(para):
            return False
        if is_code_paragraph(para, self.style_meta):
            return False
        if not self.include_tables and is_in_table(para):
            return False

        # Partition children into contiguous groups of pure text runs so
        # existing <w:object>, fields, bookmarks, or <m:oMath> are never disturbed.
        # Harmless proofing markers (<w:proofErr/>) do not break a group.
        ignorable = {f"{{{W}}}proofErr"}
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

        para_changed = False
        for runs in groups:
            full = "".join(self._run_text(r) for r in runs)
            if "$" not in full and "\\[" not in full and "\\(" not in full:
                continue
            matches = list(EQ_RE.finditer(full))
            if not matches:
                continue

            anchor = runs[0]
            spans = self._run_spans(runs)
            new_nodes: list[etree._Element] = []
            converted = False
            pos = 0
            for m in matches:
                new_nodes.extend(self._text_nodes(runs, spans, pos, m.start()))
                display = m.group(1) is not None or m.group(2) is not None
                is_paren_inline = m.group(3) is not None
                raw_tex = m.group(1) or m.group(2) or m.group(3) or m.group(4) or ""
                if not display and not is_paren_inline and is_likely_currency(raw_tex):
                    new_nodes.extend(
                        self._text_nodes(runs, spans, m.start(), m.end()))
                    pos = m.end()
                    continue
                tex = raw_tex.strip()
                if not tex:
                    new_nodes.extend(
                        self._text_nodes(runs, spans, m.start(), m.end()))
                    pos = m.end()
                    continue
                try:
                    omml = latex_to_omml(tex, self.xsl)
                    eq = etree.fromstring(omml)
                except Exception:
                    new_nodes.extend(
                        self._text_nodes(runs, spans, m.start(), m.end()))
                    pos = m.end()
                    continue
                converted = True
                if display:
                    wrapper = etree.Element(f"{{{M}}}oMathPara")
                    wrapper.append(eq)
                    new_nodes.append(wrapper)
                    self.display += 1
                else:
                    new_nodes.append(eq)
                    self.inline += 1
                pos = m.end()
            if not converted:
                continue
            new_nodes.extend(self._text_nodes(runs, spans, pos, len(full)))

            for node in new_nodes:
                anchor.addprevious(node)
            for r in runs:
                para.remove(r)
            para_changed = True

        if para_changed:
            self.rebuilt += 1
        return para_changed


def fallback(docx: str, include_tables: bool = False) -> dict:
    xsl = _load_mml2omml_xsl()
    items = read_docx_items(docx)
    style_meta = collect_style_metadata(items)
    root = etree.fromstring(items["word/document.xml"])
    builder = _Builder(xsl, include_tables=include_tables, style_meta=style_meta)
    for para in root.findall(f".//{{{W}}}p"):
        builder.build_paragraph(para)
    items["word/document.xml"] = etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True)
    write_docx_atomic(docx, items)
    return {
        "fallback_inline": builder.inline,
        "fallback_display": builder.display,
        "paragraphs_rebuilt": builder.rebuilt,
    }


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("docx")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()
    report = fallback(args.docx)
    print(json.dumps(report, ensure_ascii=False))


if __name__ == "__main__":
    main()
