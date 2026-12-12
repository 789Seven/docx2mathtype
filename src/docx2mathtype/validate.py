"""Validate a docx after LaTeX -> MathType conversion.

Checks:
  * MathType objects exist (``<w:object`` with ``Equation.DSMT4``);
  * no Word built-in equations remain (``m:oMath`` == 0), unless allowed;
  * no LaTeX text markers remain (``$...$`` / ``$$...$$`` / ``\\[...\\]`` / ``\\(...\\)``)
    in body/table text nodes (code blocks and ``mc:Fallback`` are excluded);
  * no MathType WMF/EMF/PNG previews contain red error text (false positives);
  * equation numbering is consecutive (supports continuous ``(1)``, dash ``(2-1)``,
    dot ``(2.1)``, and appendix ``(A-1)`` / ``(A.1)`` styles);
  * non-fatal warnings for exact line spacing clipping risk, cross-reference
    breaks, and unconverted equations in text boxes, headers/footers, or
    footnotes/endnotes.

Usage:
    python -m docx2mathtype.validate out.docx [--allow-omath] [--json]
"""

from __future__ import annotations

import argparse
import json
import posixpath
import re
import struct
import zlib

from lxml import etree

from .io_utils import (
    MC_NS,
    O_NS,
    R_NS,
    REL_NS,
    V_NS,
    W_NS,
    collect_style_metadata,
    effective_exact_line_spacing,
    has_direct_omath,
    has_mathtype_object,
    has_non_equation_media,
    in_mc_fallback,
    is_code_paragraph,
    is_in_table,
    is_in_textbox,
    is_likely_currency,
    local_name,
    para_w_text,
    read_docx_items,
)


def read_xml(docx: str) -> str:
    return read_docx_items(docx)["word/document.xml"].decode("utf-8")


def text_nodes(xml: str) -> list[str]:
    return re.findall(r"<w:t[^>]*>([^<]*)</w:t>", xml)


_FALLBACK_RE = re.compile(
    r"<(?:[A-Za-z_][\w.-]*:)?Fallback\b[^>]*>.*?</(?:[A-Za-z_][\w.-]*:)?Fallback>",
    re.S,
)
_OMATH_RE = re.compile(r"<(?:[A-Za-z_][\w.-]*:)?oMath(?=[ >/])")


def paragraph_texts(
    xml: str,
    style_meta: dict | None = None,
    *,
    include_textboxes: bool = False,
) -> list[str]:
    """Concatenate direct ``<w:t>`` text per paragraph, excluding Fallback and code blocks."""
    root = etree.fromstring(xml.encode("utf-8"))
    out: list[str] = []
    for p in root.iter(f"{{{W_NS}}}p"):
        if in_mc_fallback(p):
            continue
        if not include_textboxes and is_in_textbox(p):
            continue
        if is_code_paragraph(p, style_meta):
            continue
        txt = para_w_text(p)
        if txt:
            out.append(txt)
    return out


_DISPLAY_DOLLAR_RE = re.compile(r"\$\$[^$]+\$\$", re.S)
_DISPLAY_BRACKET_RE = re.compile(r"\\\[.+?\\\]", re.S)
_INLINE_PAREN_RE = re.compile(r"\\\(.+?\\\)", re.S)
_INLINE_DOLLAR_RE = re.compile(r"(?<!\\)\$(?!\$)[^$]+?(?<!\\)\$", re.S)


def _count_latex_in_text(text: str) -> int:
    n = 0
    dd = _DISPLAY_DOLLAR_RE.findall(text)
    n += len(dd)
    rest = _DISPLAY_DOLLAR_RE.sub("", text)
    n += len(_DISPLAY_BRACKET_RE.findall(rest))
    rest = _DISPLAY_BRACKET_RE.sub("", rest)
    n += len(_INLINE_PAREN_RE.findall(rest))
    rest = _INLINE_PAREN_RE.sub("", rest)
    for m in _INLINE_DOLLAR_RE.finditer(rest):
        inner = m.group(0)[1:-1]
        if not is_likely_currency(inner):
            n += 1
    return n


def count_latex_markers(
    xml: str,
    style_meta: dict | None = None,
    *,
    include_textboxes: bool = False,
) -> int:
    n = 0
    for text in paragraph_texts(xml, style_meta=style_meta, include_textboxes=include_textboxes):
        n += _count_latex_in_text(text)
    return n


LATEX_RESIDUE_RE = re.compile(
    r"\\(begin|end|frac|sum|int|left|right|mathbf|mathcal|text)\b")


def count_latex_residue(
    xml: str,
    style_meta: dict | None = None,
    *,
    include_textboxes: bool = False,
) -> int:
    """LaTeX commands left in visible text (failed MathType conversion)."""
    n = 0
    for text in paragraph_texts(xml, style_meta=style_meta, include_textboxes=include_textboxes):
        n += len(LATEX_RESIDUE_RE.findall(text))
    return n


def number_values(xml: str) -> list[int]:
    values = []
    for m in re.finditer(r"SEQ\s+MTEqn\s+\\c", xml):
        tail = xml[m.end():m.end() + 800]
        mm = re.search(r">(\d+)<", tail)
        if mm:
            values.append(int(mm.group(1)))
    return values


_TEXT_NUM_RE = re.compile(r"[(\[（]\s*((?:\d+|[A-Z])(?:[.-]\d+)?)\s*[)\]）]\s*$")


def text_equation_numbers(xml: str) -> list[str]:
    """Numbers written as plain text at the end of display-equation paragraphs.

    Supports continuous (``1``), chapter dash (``2-1``), chapter dot (``2.1``),
    and appendix (``A-1`` / ``A.1``) labels, and ignores table cells, text
    boxes, images, or inline-equation prose paragraphs ending in ``(1)``.
    """
    root = etree.fromstring(xml.encode("utf-8"))
    nums = []
    for p in root.iter(f"{{{W_NS}}}p"):
        if in_mc_fallback(p) or is_in_table(p) or is_in_textbox(p):
            continue
        if not has_mathtype_object(p) or has_non_equation_media(p):
            continue
        text = para_w_text(p).strip()
        m = _TEXT_NUM_RE.search(text)
        if m and not text[:m.start()].strip():
            nums.append(m.group(1))
    return nums


def _chapter_order_key(ch: str) -> tuple[int, int, str]:
    if ch.isdigit():
        return (0, int(ch), "")
    return (1, 0, ch)


def check_text_numbers(nums: list[str]) -> list[str]:
    """Return error messages for non-sequential text equation numbers."""
    if not nums:
        return []
    has_dash = [("-" in n) for n in nums]
    has_dot = [("." in n) for n in nums]

    if not any(has_dash) and not any(has_dot):
        expected = [str(i) for i in range(1, len(nums) + 1)]
        if nums != expected:
            return [f"equation numbers not sequential: {nums}"]
        return []

    if all(has_dash) and not any(has_dot):
        sep = "-"
    elif all(has_dot) and not any(has_dash):
        sep = "."
    elif any(has_dash) and any(has_dot):
        return ["mixed dash and dot chapter-based equation numbers"]
    else:
        return ["mixed continuous and chapter-based equation numbers"]

    chapters: dict[str, list[int]] = {}
    order: list[str] = []
    for n in nums:
        ch, seq_str = n.split(sep, 1)
        if ch not in chapters:
            chapters[ch] = []
            order.append(ch)
        chapters[ch].append(int(seq_str))

    errors = []
    prev_key = None
    for ch in order:
        key = _chapter_order_key(ch)
        if prev_key is not None and key <= prev_key:
            errors.append(f"chapter numbers not ascending: {order}")
            break
        prev_key = key
        want = list(range(1, len(chapters[ch]) + 1))
        if chapters[ch] != want:
            errors.append(
                f"chapter {ch} equation numbers not sequential: {chapters[ch]}"
            )
    return errors


def cross_reference_report(xml: str) -> dict:
    """Count Word REF fields and MathType reference fields."""
    bookmarks = set(re.findall(r'<w:bookmarkStart[^>]*w:name="([^"]+)"', xml))
    instrs = re.findall(r'<w:fldSimple[^>]*w:instr="([^"]*)"', xml)
    instrs += re.findall(r"<w:instrText[^>]*>([^<]*)</w:instrText>", xml)

    targets = []
    for instr in instrs:
        for m in re.finditer(r"\bREF\s+([^\s\\\"<>]+)", instr, re.I):
            targets.append(m.group(1))

    resolved = [t for t in targets if t in bookmarks]
    broken = [t for t in targets if t not in bookmarks]
    return {
        "word_ref_fields": len(targets),
        "bookmarks": len(bookmarks),
        "resolved": len(resolved),
        "broken": len(broken),
        "broken_targets": sorted(set(broken))[:10],
        "mathtype_refs": xml.count("MTReference"),
        "gotobutton": xml.count("GOTOBUTTON"),
    }


def _is_red_rgb(r: int, g: int, b: int) -> bool:
    return r >= 180 and g <= 60 and b <= 60


def inspect_wmf_red_text(data: bytes) -> list[str]:
    """Detect red META_SETTEXTCOLOR text draws in a WMF metafile."""
    if len(data) < 22:
        return []
    off = 22 if data[:4] == b"\xd7\xcd\xc6\x9a" else 0
    if off + 18 > len(data):
        return []
    _hdr_type, hdr_size, _ver = struct.unpack_from("<HHH", data, off)
    if hdr_size < 9:
        return []
    pos = off + hdr_size * 2
    is_red = False
    fragments: list[str] = []
    while pos + 6 <= len(data):
        rsize, rfunc = struct.unpack_from("<IH", data, pos)
        if rsize < 3 or pos + rsize * 2 > len(data):
            break
        if rfunc == 0:
            break
        if rfunc == 0x0209 and pos + 10 <= len(data):  # META_SETTEXTCOLOR
            r, g, b, _ = struct.unpack_from("<BBBB", data, pos + 6)
            is_red = _is_red_rgb(r, g, b)
        elif is_red and rfunc == 0x0a32 and pos + 14 <= len(data):  # META_EXTTEXTOUT
            _y, _x, count, opts = struct.unpack_from("<hhHH", data, pos + 6)
            text_off = pos + 14 + (8 if (opts & 0x0006) else 0)
            if count > 0 and text_off + count <= pos + rsize * 2:
                txt = data[text_off:text_off + count].decode("cp1252", errors="replace")
                txt = txt.replace("\x00", "").strip()
                fragments.append(txt or "<red>")
            else:
                fragments.append("<red>")
        elif is_red and rfunc == 0x0521 and pos + 8 <= len(data):  # META_TEXTOUT
            count = struct.unpack_from("<H", data, pos + 6)[0]
            if count > 0 and pos + 8 + count <= pos + rsize * 2:
                txt = data[pos + 8:pos + 8 + count].decode("cp1252", errors="replace")
                txt = txt.replace("\x00", "").strip()
                fragments.append(txt or "<red>")
            else:
                fragments.append("<red>")
        pos += rsize * 2
    return fragments


def inspect_emf_red_text(data: bytes) -> list[str]:
    """Detect and decode red EMR_SETTEXTCOLOR text draws in an EMF metafile."""
    if len(data) < 44 or data[40:44] != b" EMF":
        return []
    pos = 0
    is_red = False
    fragments: list[str] = []
    while pos + 8 <= len(data):
        rec_type, rec_size = struct.unpack_from("<II", data, pos)
        if rec_size < 8 or pos + rec_size > len(data):
            break
        if rec_type == 14:  # EMR_EOF
            break
        if rec_type == 24 and pos + 12 <= len(data):  # EMR_SETTEXTCOLOR
            r, g, b, _ = struct.unpack_from("<BBBB", data, pos + 8)
            is_red = _is_red_rgb(r, g, b)
        elif is_red and rec_type in (83, 84):  # EMR_EXTTEXTOUTA / W
            decoded = ""
            if pos + 52 <= pos + rec_size:
                n_chars, off_str = struct.unpack_from("<II", data, pos + 44)
                char_width = 2 if rec_type == 84 else 1
                str_start = pos + off_str
                str_end = str_start + n_chars * char_width
                if n_chars > 0 and off_str >= 52 and str_end <= pos + rec_size:
                    enc = "utf-16-le" if rec_type == 84 else "cp1252"
                    decoded = data[str_start:str_end].decode(enc, errors="replace")
                    decoded = decoded.replace("\x00", "").strip()
            fragments.append(decoded or "<red-emf>")
        pos += rec_size
    return fragments


_RED_TEX_RE = re.compile(r"\\|<red")
_ACCENTED_LATIN_RE = re.compile(r"[\u00c0-\u00d6\u00d8-\u00f6\u00f8-\u00ff]")
_MOJIBAKE_PAIR_RE = re.compile(
    r"[\u00c0-\u00d6\u00d8-\u00f6\u00f8-\u00ff][\u00a1-\u00ff]"
    r"|[\u00a1-\u00ff][\u00c0-\u00d6\u00d8-\u00f6\u00f8-\u00ff]"
)


_MATH_SYMBOL_FONT_RE = re.compile(
    r"^(?:symbol|mt extra|euclid|wingdings|webdings|marlett|fences|cmsy|cmex|cmmi|"
    r"simsun|nsimsun|simhei|fangsong|kaiti|dengxian|microsoft yahei|"
    r"宋体|新宋体|黑体|仿宋|楷体|等线|微软雅黑)",
    re.I,
)
_WMF_CREATE_OBJ_FUNCS = {0x02fa, 0x02fc, 0x06fe, 0x00f7, 0x01f9, 0x06ff, 0x0142}


def inspect_wmf_mojibake(data: bytes) -> str | None:
    """Detect suspected GBK-as-Latin-1 mojibake (e.g. ``×ÜÊä³ö``) in WMF text draws.

    Tracks the WMF GDI object table so math-glyph fonts (``Symbol``, ``MT Extra``,
    ``Euclid *``) used for extensible brackets and integrals are excluded.
    """
    if len(data) < 22:
        return None
    off = 22 if data[:4] == b"\xd7\xcd\xc6\x9a" else 0
    if off + 18 > len(data):
        return None
    _hdr_type, hdr_size, _ver = struct.unpack_from("<HHH", data, off)
    if hdr_size < 9:
        return None
    pos = off + hdr_size * 2
    objs: dict[int, tuple[str, str]] = {}
    cur_font = ""
    chunks: list[str] = []

    def _alloc(kind: str, val: str) -> None:
        slot = 0
        while slot in objs:
            slot += 1
        objs[slot] = (kind, val)

    while pos + 6 <= len(data):
        rsize, rfunc = struct.unpack_from("<IH", data, pos)
        if rsize < 3 or pos + rsize * 2 > len(data) or rfunc == 0:
            break
        if rfunc == 0x02fb and pos + 24 <= pos + rsize * 2:  # META_CREATEFONTINDIRECT
            face_raw = data[pos + 24:pos + rsize * 2].split(b"\x00", 1)[0]
            try:
                face = face_raw.decode("gbk" if any(b >= 0x80 for b in face_raw) else "cp1252").strip()
            except UnicodeDecodeError:
                face = face_raw.decode("cp1252", errors="replace").strip()
            _alloc("font", face)
        elif rfunc in _WMF_CREATE_OBJ_FUNCS:
            _alloc("other", "")
        elif rfunc == 0x01f0 and pos + 8 <= len(data):  # META_DELETEOBJECT
            slot = struct.unpack_from("<H", data, pos + 6)[0]
            objs.pop(slot, None)
        elif rfunc == 0x012d and pos + 8 <= len(data):  # META_SELECTOBJECT
            slot = struct.unpack_from("<H", data, pos + 6)[0]
            if slot in objs and objs[slot][0] == "font":
                cur_font = objs[slot][1]
        elif not _MATH_SYMBOL_FONT_RE.match(cur_font):
            if rfunc == 0x0a32 and pos + 14 <= len(data):  # META_EXTTEXTOUT
                _y, _x, count, opts = struct.unpack_from("<hhHH", data, pos + 6)
                text_off = pos + 14 + (8 if (opts & 0x0006) else 0)
                if count > 0 and text_off + count <= pos + rsize * 2:
                    txt = data[text_off:text_off + count].decode("cp1252", errors="replace").replace("\x00", "")
                    if txt:
                        chunks.append(txt)
            elif rfunc == 0x0521 and pos + 8 <= len(data):  # META_TEXTOUT
                count = struct.unpack_from("<H", data, pos + 6)[0]
                if count > 0 and pos + 8 + count <= pos + rsize * 2:
                    txt = data[pos + 8:pos + 8 + count].decode("cp1252", errors="replace").replace("\x00", "")
                    if txt:
                        chunks.append(txt)
        pos += rsize * 2
    joined = "".join(chunks)
    accented = _ACCENTED_LATIN_RE.findall(joined)
    if len(accented) >= 2 and len(set(accented)) >= 2 and _MOJIBAKE_PAIR_RE.search(joined):
        return "".join(ch for ch in joined if ord(ch) >= 0x80)[:60]
    return None


def _paeth(a: int, b: int, c: int) -> int:
    p = a + b - c
    pa, pb, pc = abs(p - a), abs(p - b), abs(p - c)
    if pa <= pb and pa <= pc:
        return a
    return b if pb <= pc else c


def inspect_png_red(data: bytes) -> bool | None:
    """Detect red pixels in standard 8-bit RGB/RGBA PNG previews."""
    if len(data) < 33 or data[:8] != b"\x89PNG\r\n\x1a\n":
        return None
    pos = 8
    width = height = bit_depth = color_type = 0
    idat_parts: list[bytes] = []
    while pos + 12 <= len(data):
        length = struct.unpack_from(">I", data, pos)[0]
        ctype = data[pos + 4:pos + 8]
        chunk_end = pos + 8 + length
        if chunk_end + 4 > len(data):
            return None
        chunk = data[pos + 8:chunk_end]
        if ctype == b"IHDR" and len(chunk) >= 13:
            width, height, bit_depth, color_type, comp, filt, interlace = struct.unpack_from(">IIBBBBB", chunk, 0)
            if bit_depth != 8 or color_type not in (2, 6) or comp != 0 or filt != 0 or interlace != 0:
                return None
            if width <= 0 or height <= 0 or width * height > 2_000_000:
                return None
        elif ctype == b"IDAT":
            idat_parts.append(chunk)
        elif ctype == b"IEND":
            break
        pos = chunk_end + 4
    if not width or not idat_parts:
        return None
    try:
        raw = zlib.decompress(b"".join(idat_parts))
    except zlib.error:
        return None
    bpp = 3 if color_type == 2 else 4
    stride = width * bpp
    if len(raw) < height * (stride + 1):
        return None

    prev_row = bytearray(stride)
    idx = 0
    for _ in range(height):
        ftype = raw[idx]
        idx += 1
        cur = bytearray(raw[idx:idx + stride])
        idx += stride
        if ftype == 1:
            for i in range(bpp, stride):
                cur[i] = (cur[i] + cur[i - bpp]) & 0xFF
        elif ftype == 2:
            for i in range(stride):
                cur[i] = (cur[i] + prev_row[i]) & 0xFF
        elif ftype == 3:
            for i in range(stride):
                left = cur[i - bpp] if i >= bpp else 0
                cur[i] = (cur[i] + ((left + prev_row[i]) >> 1)) & 0xFF
        elif ftype == 4:
            for i in range(stride):
                left = cur[i - bpp] if i >= bpp else 0
                up = prev_row[i]
                up_left = prev_row[i - bpp] if i >= bpp else 0
                cur[i] = (cur[i] + _paeth(left, up, up_left)) & 0xFF
        elif ftype != 0:
            return None

        for px in range(0, stride, bpp):
            if bpp == 4 and cur[px + 3] == 0:
                continue
            if _is_red_rgb(cur[px], cur[px + 1], cur[px + 2]):
                return True
        prev_row = cur
    return False


def _resolve_word_target(target: str) -> str:
    target = target.lstrip("/")
    if target.startswith("word/"):
        return posixpath.normpath(target)
    return posixpath.normpath(posixpath.join("word", target))


def red_error_objects_report(items: dict[str, bytes]) -> dict:
    """Scan MathType OLE preview images (WMF/EMF/PNG) for red error text."""
    doc_bytes = items.get("word/document.xml")
    if not doc_bytes:
        return {
            "count": 0,
            "details": [],
            "colored_count": 0,
            "colored_details": [],
            "mojibake_count": 0,
            "mojibake_details": [],
            "missing_previews": 0,
            "unsupported_previews": 0,
            "unchecked_previews": 0,
        }
    rels_bytes = items.get("word/_rels/document.xml.rels")
    rid_to_target: dict[str, str] = {}
    if rels_bytes:
        rels_root = etree.fromstring(rels_bytes)
        for rel in rels_root.iter(f"{{{REL_NS}}}Relationship"):
            rid = rel.get("Id")
            target = rel.get("Target")
            if rid and target:
                rid_to_target[rid] = _resolve_word_target(target)

    doc_root = etree.fromstring(doc_bytes)
    error_details: list[dict] = []
    colored_details: list[dict] = []
    mojibake_details: list[dict] = []
    missing_previews = 0
    unsupported_previews = 0
    for obj in doc_root.iter(f"{{{W_NS}}}object"):
        if in_mc_fallback(obj):
            continue
        ole = obj.find(f".//{{{O_NS}}}OLEObject")
        if ole is None:
            continue
        progid = ole.get("ProgID", "")
        if progid not in ("Equation.DSMT4", "Equation.DSMT6"):
            continue
        img = obj.find(f".//{{{V_NS}}}imagedata")
        if img is None:
            missing_previews += 1
            continue
        rid = img.get(f"{{{R_NS}}}id")
        if not rid:
            missing_previews += 1
            continue
        media_path = rid_to_target.get(rid)
        if not media_path or media_path not in items:
            missing_previews += 1
            continue
        lower = media_path.lower()
        data = items[media_path]
        if lower.endswith(".wmf") or lower.endswith(".emf"):
            frags = inspect_wmf_red_text(data) if lower.endswith(".wmf") else inspect_emf_red_text(data)
            if frags:
                joined = "".join(frags)[:120]
                if _RED_TEX_RE.search(joined):
                    error_details.append({"media": media_path, "text": joined})
                else:
                    colored_details.append({"media": media_path, "text": joined})
            if lower.endswith(".wmf"):
                moji = inspect_wmf_mojibake(data)
                if moji:
                    mojibake_details.append({"media": media_path, "text": moji})
        elif lower.endswith(".png"):
            result = inspect_png_red(data)
            if result is None:
                unsupported_previews += 1
            elif result:
                error_details.append({"media": media_path, "text": "<red-png>"})
        else:
            unsupported_previews += 1
    return {
        "count": len(error_details),
        "details": error_details[:20],
        "colored_count": len(colored_details),
        "colored_details": colored_details[:20],
        "mojibake_count": len(mojibake_details),
        "mojibake_details": mojibake_details[:20],
        "missing_previews": missing_previews,
        "unsupported_previews": unsupported_previews,
        "unchecked_previews": missing_previews + unsupported_previews,
    }


def notes_equations_report(items: dict[str, bytes], style_meta: dict | None = None) -> dict:
    """Count remaining OMML / LaTeX formulas in footnotes.xml and endnotes.xml."""
    counts = {
        "footnotes_omath": 0,
        "footnotes_latex": 0,
        "endnotes_omath": 0,
        "endnotes_latex": 0,
    }
    for prefix, part in (("footnotes", "word/footnotes.xml"), ("endnotes", "word/endnotes.xml")):
        raw = items.get(part)
        if not raw:
            continue
        xml = raw.decode("utf-8", errors="replace")
        omath, _ = count_omath_outside_fallback(xml)
        latex = count_latex_markers(xml, style_meta=style_meta, include_textboxes=True)
        counts[f"{prefix}_omath"] = omath
        counts[f"{prefix}_latex"] = latex
    counts["total"] = sum(counts.values())
    return counts


def header_footer_equations_report(items: dict[str, bytes], style_meta: dict | None = None) -> dict:
    """Count remaining OMML / LaTeX formulas in word/header*.xml and word/footer*.xml."""
    counts = {
        "headers_omath": 0,
        "headers_latex": 0,
        "footers_omath": 0,
        "footers_latex": 0,
    }
    for name, raw in items.items():
        lower = name.lower()
        if re.fullmatch(r"word/header\d*\.xml", lower):
            prefix = "headers"
        elif re.fullmatch(r"word/footer\d*\.xml", lower):
            prefix = "footers"
        else:
            continue
        xml = raw.decode("utf-8", errors="replace")
        omath, _ = count_omath_outside_fallback(xml)
        latex = count_latex_markers(xml, style_meta=style_meta, include_textboxes=True)
        counts[f"{prefix}_omath"] += omath
        counts[f"{prefix}_latex"] += latex
    counts["total"] = sum(counts.values())
    return counts


def textbox_equations_report(xml: str, style_meta: dict | None = None) -> dict:
    """Count remaining OMML / LaTeX formulas inside <w:txbxContent> outside mc:Fallback."""
    root = etree.fromstring(xml.encode("utf-8"))
    omath = 0
    latex = 0
    for p in root.iter(f"{{{W_NS}}}p"):
        if in_mc_fallback(p) or not is_in_textbox(p):
            continue
        if is_code_paragraph(p, style_meta):
            continue
        if has_direct_omath(p):
            omath += len([
                el for el in p.iter()
                if local_name(el) == "oMath" and not in_mc_fallback(el)
            ])
        txt = para_w_text(p)
        if txt:
            latex += _count_latex_in_text(txt)
    return {"omath": omath, "latex": latex, "total": omath + latex}


def count_exact_spacing_equations(xml: str, style_meta: dict | None = None) -> int:
    """Count equation paragraphs whose effective line spacing is ``lineRule='exact'``."""
    root = etree.fromstring(xml.encode("utf-8"))
    n = 0
    for p in root.iter(f"{{{W_NS}}}p"):
        if in_mc_fallback(p):
            continue
        if not (has_mathtype_object(p) or has_direct_omath(p)):
            continue
        if effective_exact_line_spacing(p, style_meta) is not None:
            n += 1
    return n


def count_omath_outside_fallback(xml: str) -> tuple[int, int]:
    """OMML equations outside vs. kept inside mc:Fallback copies."""
    try:
        root = etree.fromstring(xml.encode("utf-8"))
    except etree.XMLSyntaxError:
        fallback = len(_OMATH_RE.findall("".join(_FALLBACK_RE.findall(xml))))
        cleaned = _FALLBACK_RE.sub("", xml)
        body = len(_OMATH_RE.findall(cleaned))
        return body, fallback
    body = fallback = 0
    for el in root.iter():
        if local_name(el) == "oMath":
            if in_mc_fallback(el):
                fallback += 1
            else:
                body += 1
    return body, fallback


def validate(docx: str, allow_omath: bool = False) -> dict:
    items = read_docx_items(docx)
    style_meta = collect_style_metadata(items)
    xml = items["word/document.xml"].decode("utf-8")
    ole_objects = xml.count("<w:object")
    mathtype_objects = (xml.count('ProgID="Equation.DSMT4"')
                        + xml.count('ProgID="Equation.DSMT6"'))
    omath_all, fallback_omath = count_omath_outside_fallback(xml)
    tb_eqs = textbox_equations_report(xml, style_meta=style_meta)
    omath = max(0, omath_all - tb_eqs["omath"])
    markers = count_latex_markers(xml, style_meta=style_meta, include_textboxes=False)
    residue = count_latex_residue(xml, style_meta=style_meta, include_textboxes=False)
    fields = xml.count("MTPlaceRef")
    numbers = number_values(xml)
    text_numbers = text_equation_numbers(xml)
    cross_refs = cross_reference_report(xml)
    red_errors = red_error_objects_report(items)
    notes_eqs = notes_equations_report(items, style_meta=style_meta)
    hf_eqs = header_footer_equations_report(items, style_meta=style_meta)
    exact_spacing = count_exact_spacing_equations(xml, style_meta=style_meta)

    errors = []
    warnings = []
    if mathtype_objects == 0:
        errors.append("no MathType objects found")
    if ole_objects > mathtype_objects:
        warnings.append(
            f"{ole_objects - mathtype_objects} non-MathType OLE object(s) present")
    if omath > 0 and not allow_omath:
        errors.append(f"{omath} Word built-in equation(s) remain")
    if fallback_omath > 0:
        warnings.append(
            f"{fallback_omath} OMML equation(s) kept inside mc:Fallback")
    if markers > 0:
        errors.append(f"{markers} LaTeX text marker(s) remain")
    if residue > 0:
        errors.append(f"{residue} LaTeX command(s) left in visible text "
                      f"(failed conversions)")
    if red_errors["count"] > 0:
        samples = ", ".join(
            (d["text"] or d["media"]) for d in red_errors["details"][:3]
        )
        errors.append(
            f"{red_errors['count']} MathType object(s) contain red error text "
            f"(unrecognized LaTeX): {samples}"
        )
    if red_errors["colored_count"] > 0:
        samples = ", ".join(
            (d["text"] or d["media"]) for d in red_errors["colored_details"][:3]
        )
        warnings.append(
            f"{red_errors['colored_count']} MathType object(s) contain red-colored "
            f"text without backslash (possibly intentional \\color{{red}}; check visually): {samples}"
        )
    if red_errors["mojibake_count"] > 0:
        samples = ", ".join(
            (d["text"] or d["media"]) for d in red_errors["mojibake_details"][:3]
        )
        warnings.append(
            f"{red_errors['mojibake_count']} MathType preview(s) contain suspected CJK mojibake "
            f"(use --nested-cjk offline or omml): {samples}"
        )
    if numbers and numbers != list(range(1, len(numbers) + 1)):
        errors.append(f"equation numbers not sequential: {numbers}")
    errors.extend(check_text_numbers(text_numbers))
    if exact_spacing > 0:
        warnings.append(
            f"{exact_spacing} equation paragraph(s) use exact line spacing "
            "(lineRule='exact'), which may clip equations"
        )
    if cross_refs["broken"]:
        warnings.append(
            f"{cross_refs['broken']} cross-reference field(s) point to "
            f"missing bookmarks: {', '.join(cross_refs['broken_targets'])}")
    if cross_refs["mathtype_refs"] or cross_refs["gotobutton"]:
        warnings.append(
            f"{cross_refs['mathtype_refs']} MathType reference field(s) / "
            f"{cross_refs['gotobutton']} GOTOBUTTON field(s) present; "
            "update fields (Ctrl+A, F9) and inspect references after conversion")
    if tb_eqs["total"] > 0:
        warnings.append(
            f"{tb_eqs['total']} unconverted equation(s) found inside text boxes "
            "(not converted automatically by Word COM)"
        )
    if hf_eqs["total"] > 0:
        warnings.append(
            f"{hf_eqs['total']} unconverted equation(s) found in headers/footers "
            "(only word/document.xml is converted automatically)"
        )
    if notes_eqs["total"] > 0:
        warnings.append(
            f"{notes_eqs['total']} unconverted equation(s) found in footnotes/endnotes "
            "(only word/document.xml is converted automatically)"
        )

    return {
        "ok": not errors,
        "mathtype_objects": mathtype_objects,
        "ole_objects": ole_objects,
        "word_omath": omath,
        "fallback_omath": fallback_omath,
        "latex_markers_left": markers,
        "latex_residue": residue,
        "red_error_objects": red_errors["count"],
        "red_error_details": red_errors["details"],
        "red_colored_objects": red_errors["colored_count"],
        "suspected_mojibake_objects": red_errors["mojibake_count"],
        "missing_previews": red_errors["missing_previews"],
        "unsupported_previews": red_errors["unsupported_previews"],
        "unchecked_previews": red_errors["unchecked_previews"],
        "exact_spacing_equations": exact_spacing,
        "number_fields": fields,
        "numbers": numbers,
        "text_numbers": text_numbers,
        "cross_references": cross_refs,
        "textbox_equations": tb_eqs,
        "header_footer_equations": hf_eqs,
        "notes_equations": notes_eqs,
        "errors": errors,
        "warnings": warnings,
    }


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("docx")
    ap.add_argument("--allow-omath", action="store_true")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()

    report = validate(args.docx, allow_omath=args.allow_omath)
    if args.json:
        print(json.dumps(report, ensure_ascii=False))
    else:
        print(json.dumps(report, ensure_ascii=False, indent=1))
    raise SystemExit(0 if report["ok"] else 2)


if __name__ == "__main__":
    main()
