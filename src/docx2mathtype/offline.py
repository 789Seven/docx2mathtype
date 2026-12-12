"""Offline conversion: LaTeX text / OMML -> MathType OLE without Word.

This is the no-Word, no-MathType path (e.g. CI, Linux via Wine-free pipeline,
machines without MathType installed, or Word-mode non-mojibake CJK equations):

1. LaTeX text formulas (``$...$``, ``$$...$$``, ``\\[...\\]``, ``\\(...\\)``)
   are rewritten as OMML using ``latex2mathml`` + ``MML2OMML.XSL`` (or
   pure-Python fallback);
2. ``omml-converter`` replaces every OMML equation outside ``mc:Fallback``
   with a MathType OLE object (``Equation.DSMT6`` by default); existing
   ``mc:Fallback`` subtrees are stashed across ``omml-converter`` so running
   offline mode incrementally on an already-converted document never duplicates
   or nests fallback equations;
3. Enhanced MTEF v5 encoding during conversion:
   - CJK characters use MTEF ``TF_TEXT_FE`` (typeface 12, East Asian text font
     such as Songti) so MathType 7 renders Chinese cleanly without mojibake;
   - ``\\sum`` / ``\\prod`` / ``\\int`` limits emit true MTEF v5 big-operator
     templates (``tmSUM`` / ``tmPROD`` / ``tmINTEG``) with centered over/under
     limits instead of side subscripts;
   - Configurable equation point size via ``font_size`` (defaults to ``12.0``
     pt in standalone offline mode, or omits the explicit override when
     ``MT6.dll`` will apply ``.eqp`` preferences right after).
4. the ProgID is normalized to ``Equation.DSMT4`` (MathType 7 registration).
"""

from __future__ import annotations

import argparse
from contextlib import contextmanager
import json

from lxml import etree

from . import mt_prefs
from .fallback_omml import fallback
from .io_utils import local_name, read_docx_items, write_docx_atomic

_STASH_ATTR = "docx2mt_fallback_stash"

# MTEF v5 constants for East Asian text and centered big-operator templates
_TF_TEXT_FE = 12
_SYM_SIZE = bytes([0x0D])
_BIGOP_SELECTORS = {
    "\u2211": (0x10, 0x2211, True),   # ∑ tmSUM (centered over/under)
    "\u220f": (0x11, 0x220F, True),   # ∏ tmPROD (centered over/under)
    "\u222b": (0x0F, 0x222B, False),  # ∫ tmINTEG (side limits)
}


def _is_cjk_char(ch: str) -> bool:
    cp = ord(ch)
    return (
        0x2E80 <= cp <= 0x9FFF
        or 0xF900 <= cp <= 0xFAFF
        or 0xFE30 <= cp <= 0xFE4F
        or 0xFF00 <= cp <= 0xFFEF
    )


def _decode_smp_alphanum(ch: str) -> tuple[int | None, str]:
    """Map Unicode SMP Math Alphanumerics (U+1D400..U+1D7FF) to (typeface, bmp_char)."""
    cp = ord(ch)
    if 0x1D400 <= cp <= 0x1D419:
        return 7, chr(ord("A") + cp - 0x1D400)  # TF_VECTOR bold
    if 0x1D41A <= cp <= 0x1D433:
        return 7, chr(ord("a") + cp - 0x1D41A)
    if 0x1D434 <= cp <= 0x1D44D:
        return 3, chr(ord("A") + cp - 0x1D434)  # TF_VARIABLE italic
    if 0x1D44E <= cp <= 0x1D467:
        return 3, chr(ord("a") + cp - 0x1D44E)
    if 0x1D468 <= cp <= 0x1D481:
        return 7, chr(ord("A") + cp - 0x1D468)
    if 0x1D482 <= cp <= 0x1D49B:
        return 7, chr(ord("a") + cp - 0x1D482)
    if 0x1D7CE <= cp <= 0x1D7D7:
        return 7, chr(ord("0") + cp - 0x1D7CE)
    return None, ch


def _encode_mtef_size_record(font_size_pt: float) -> bytes:
    """Encode MTEF v5 explicit point-size record (``SIZE 0x09 0x65 lo hi``)."""
    raw = max(128, min(2304, int(round(font_size_pt * 32.0))))
    return bytes([0x09, 0x65, raw & 0xFF, (raw >> 8) & 0xFF])


@contextmanager
def _enhanced_omml_converter(
    font_size: float | None = 12.0,
    *,
    omit_explicit_size: bool = False,
):
    """Temporarily enhance ``omml_converter`` for CJK TextFE, centered big-op
    limits (``tmSUM``/``tmPROD``/``tmINTEG``), and configurable font size."""
    import omml_converter.mtef as mt
    import omml_converter.mathml_to_mtef as m2m
    import omml_converter.ole as ole_mod
    import omml_converter.converter as conv_mod

    orig_size_display = mt._size_display
    orig_subscript = mt.subscript
    orig_m2m_subscript = m2m.subscript
    orig_superscript = mt.superscript
    orig_m2m_superscript = m2m.superscript
    orig_subsuperscript = mt.subsuperscript
    orig_m2m_subsuperscript = m2m.subsuperscript
    orig_make_ole = ole_mod.make_ole
    orig_conv_make_ole = getattr(conv_mod, "make_ole", None)

    def _fixed_subscript(sub_bytes: bytes) -> bytes:
        return orig_subscript(sub_bytes) + mt.FULL

    def _fixed_superscript(sup_bytes: bytes) -> bytes:
        # MTEF v5 tmSUP (0x1C): slot 1 = NULL (subscript), slot 2 = superscript
        return (
            mt.FULL
            + mt._tmpl_header(0x1C)
            + mt.SUB
            + mt._line(null=True)
            + mt._line()
            + sup_bytes
            + mt.END
            + mt.END
            + mt.FULL
        )

    def _fixed_subsuperscript(sub_bytes: bytes, sup_bytes: bytes) -> bytes:
        return orig_subsuperscript(sub_bytes, sup_bytes) + mt.FULL
    orig_enc_mtext = m2m.MathmlEncoder._enc_mtext
    orig_enc_mi = m2m.MathmlEncoder._enc_mi
    orig_enc_mo = m2m.MathmlEncoder._enc_mo
    orig_enc_msubsup = m2m.MathmlEncoder._enc_msubsup
    orig_enc_munderover = m2m.MathmlEncoder._enc_munderover
    orig_enc_munder = m2m.MathmlEncoder._enc_munder
    orig_enc_mover = m2m.MathmlEncoder._enc_mover

    def _custom_size_display() -> bytes:
        if omit_explicit_size:
            return b""
        if font_size is not None:
            return _encode_mtef_size_record(font_size)
        return orig_size_display()

    def _encode_str_with_cjk(text: str, default_tf: int) -> bytes:
        out = bytearray()
        for ch in text:
            if _is_cjk_char(ch):
                out.extend(mt._char(_TF_TEXT_FE, ord(ch)))
            elif ord(ch) > 0xFFFF:
                tf_smp, bmp = _decode_smp_alphanum(ch)
                if tf_smp is not None:
                    out.extend(mt._char(tf_smp, ord(bmp)))
            else:
                out.extend(mt._char(default_tf, ord(ch)))
        return bytes(out)

    def _bigop_template(op_txt: str, lower: bytes = b"", upper: bytes = b"") -> bytes | None:
        spec = _BIGOP_SELECTORS.get(op_txt)
        if spec is None:
            return None
        selector, op_cp, centered = spec
        var = 0
        if lower:
            var |= 0x10 if centered else 0x01
        if upper:
            var |= 0x20 if centered else 0x02
        if centered:
            var |= 0x40  # tvBO_SUM: centered limits above/below operator
        body = mt._tmpl_header(selector, var, 0)
        body += mt._line(null=True)  # operand follows outside in parent line
        if lower:
            body += mt.SUB + mt._line() + lower + mt.END
        if upper:
            body += mt.SUB + mt._line() + upper + mt.END
        body += _SYM_SIZE + mt._char(mt.TF_SYMBOL, op_cp)
        body += mt.END
        body += mt.FULL  # reset size for following terms
        return body

    def _patched_enc_mtext(self, node) -> bytes:
        text = (node.text or "").strip()
        if not text:
            return b""
        return _encode_str_with_cjk(text, mt.TF_TEXT)

    def _patched_enc_mi(self, node) -> bytes:
        text = (node.text or "").strip()
        if not text:
            return b""
        if any(_is_cjk_char(ch) or ord(ch) > 0xFFFF for ch in text):
            default_tf = mt.TF_FUNCTION if len(text) > 1 else mt.TF_VARIABLE
            return _encode_str_with_cjk(text, default_tf)
        return orig_enc_mi(self, node)

    def _patched_enc_mo(self, node) -> bytes:
        text = (node.text or "").strip()
        if any(_is_cjk_char(ch) for ch in text):
            return _encode_str_with_cjk(text, mt.TF_SYMBOL)
        return orig_enc_mo(self, node)

    def _patched_enc_sub_sup(self, node) -> bytes:
        children = list(node)
        if len(children) >= 3:
            op_txt = "".join(children[0].itertext()).strip()
            if op_txt in _BIGOP_SELECTORS:
                sub = self._dispatch(children[1])
                sup = self._dispatch(children[2])
                tmpl = _bigop_template(op_txt, lower=sub, upper=sup)
                if tmpl is not None:
                    return tmpl
        return orig_enc_msubsup(self, node)

    def _patched_enc_munder(self, node) -> bytes:
        children = list(node)
        if len(children) >= 2:
            op_txt = "".join(children[0].itertext()).strip()
            if op_txt in _BIGOP_SELECTORS:
                sub = self._dispatch(children[1])
                tmpl = _bigop_template(op_txt, lower=sub)
                if tmpl is not None:
                    return tmpl
        return orig_enc_munder(self, node)

    def _patched_enc_mover(self, node) -> bytes:
        children = list(node)
        if len(children) >= 2:
            op_txt = "".join(children[0].itertext()).strip()
            if op_txt in _BIGOP_SELECTORS:
                sup = self._dispatch(children[1])
                tmpl = _bigop_template(op_txt, upper=sup)
                if tmpl is not None:
                    return tmpl
        return orig_enc_mover(self, node)

    mt._size_display = _custom_size_display
    mt.subscript = _fixed_subscript
    m2m.subscript = _fixed_subscript
    mt.superscript = _fixed_superscript
    m2m.superscript = _fixed_superscript
    mt.subsuperscript = _fixed_subsuperscript
    m2m.subsuperscript = _fixed_subsuperscript
    ole_mod.make_ole = mt_prefs.make_dsmt4_ole
    if orig_conv_make_ole is not None:
        conv_mod.make_ole = mt_prefs.make_dsmt4_ole
    m2m.MathmlEncoder._enc_mtext = _patched_enc_mtext
    m2m.MathmlEncoder._enc_mi = _patched_enc_mi
    m2m.MathmlEncoder._enc_mo = _patched_enc_mo
    m2m.MathmlEncoder._enc_msubsup = _patched_enc_sub_sup
    m2m.MathmlEncoder._enc_munderover = _patched_enc_sub_sup
    m2m.MathmlEncoder._enc_munder = _patched_enc_munder
    m2m.MathmlEncoder._enc_mover = _patched_enc_mover
    try:
        yield
    finally:
        mt._size_display = orig_size_display
        mt.subscript = orig_subscript
        m2m.subscript = orig_m2m_subscript
        mt.superscript = orig_superscript
        m2m.superscript = orig_m2m_superscript
        mt.subsuperscript = orig_subsuperscript
        m2m.subsuperscript = orig_m2m_subsuperscript
        ole_mod.make_ole = orig_make_ole
        if orig_conv_make_ole is not None:
            conv_mod.make_ole = orig_conv_make_ole
        m2m.MathmlEncoder._enc_mtext = orig_enc_mtext
        m2m.MathmlEncoder._enc_mi = orig_enc_mi
        m2m.MathmlEncoder._enc_mo = orig_enc_mo
        m2m.MathmlEncoder._enc_msubsup = orig_enc_msubsup
        m2m.MathmlEncoder._enc_munderover = orig_enc_munderover
        m2m.MathmlEncoder._enc_munder = orig_enc_munder
        m2m.MathmlEncoder._enc_mover = orig_enc_mover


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


def offline_convert(
    docx: str,
    progid: str = "Equation.DSMT4",
    *,
    font_size: float | None = 12.0,
    omit_explicit_size: bool = False,
) -> dict:
    step1 = fallback(docx, include_tables=True)
    import omml_converter

    stashed = _stash_fallbacks(docx)
    try:
        with _enhanced_omml_converter(
            font_size=font_size,
            omit_explicit_size=omit_explicit_size,
        ):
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
        "font_size_pt": None if omit_explicit_size else font_size,
    }


def main():
    ap = argparse.ArgumentParser(
        description="Offline LaTeX/OMML -> MathType OLE (no Word needed)")
    ap.add_argument("docx")
    ap.add_argument("--progid", default="Equation.DSMT4")
    ap.add_argument("--font-size", type=float, default=12.0,
                    help="equation full font size in pt (default: 12.0)")
    args = ap.parse_args()
    print(json.dumps(
        offline_convert(args.docx, args.progid, font_size=args.font_size),
        ensure_ascii=False,
    ))


if __name__ == "__main__":
    main()
