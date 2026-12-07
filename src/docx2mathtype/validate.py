"""Validate a docx after LaTeX -> MathType conversion.

Checks:
  * MathType objects exist (``<w:object`` with ``Equation.DSMT4``);
  * no Word built-in equations remain (``m:oMath`` == 0), unless allowed;
  * no LaTeX text markers remain (``$...$`` / ``\\[...\\]``) in text nodes;
  * no MathType WMF/EMF previews contain red error text (false positives);
  * number fields are consecutive when numbering was rebuilt.

Usage:
    python validate.py out.docx [--allow-omath] [--json]
"""

from __future__ import annotations

import argparse
import json
import posixpath
import re
import struct
import zlib

from lxml import etree

from .io_utils import W_NS, is_in_table, is_likely_currency, read_docx_items

MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
O_NS = "urn:schemas-microsoft-com:office:office"
V_NS = "urn:schemas-microsoft-com:vml"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


def read_xml(docx: str) -> str:
    return read_docx_items(docx)["word/document.xml"].decode("utf-8")


def text_nodes(xml: str) -> list[str]:
    return re.findall(r"<w:t[^>]*>([^<]*)</w:t>", xml)


_FALLBACK_RE = re.compile(
    r"<(?:[A-Za-z_][\w.-]*:)?Fallback\b[^>]*>.*?</(?:[A-Za-z_][\w.-]*:)?Fallback>",
    re.S,
)
_OMATH_RE = re.compile(r"<(?:[A-Za-z_][\w.-]*:)?oMath(?=[ >/])")


def paragraph_texts(xml: str) -> list[str]:
    """Concatenate <w:t> text per paragraph, excluding Fallback subtrees."""
    cleaned = _FALLBACK_RE.sub("", xml)
    root = etree.fromstring(cleaned.encode("utf-8"))
    out: list[str] = []
    for p in root.iter(f"{{{W_NS}}}p"):
        txt = "".join(t.text or "" for t in p.iter(f"{{{W_NS}}}t"))
        if txt:
            out.append(txt)
    return out


_DISPLAY_DOLLAR_RE = re.compile(r"\$\$[^$]+\$\$", re.S)
_DISPLAY_BRACKET_RE = re.compile(r"\\\[.+?\\\]", re.S)
_INLINE_DOLLAR_RE = re.compile(r"(?<!\\)\$(?!\$)[^$]+?(?<!\\)\$", re.S)


def count_latex_markers(xml: str) -> int:
    n = 0
    for text in paragraph_texts(xml):
        dd = _DISPLAY_DOLLAR_RE.findall(text)
        n += len(dd)
        text_no_dd = _DISPLAY_DOLLAR_RE.sub("", text)
        n += len(_DISPLAY_BRACKET_RE.findall(text_no_dd))
        for m in _INLINE_DOLLAR_RE.finditer(text_no_dd):
            inner = m.group(0)[1:-1]
            if not is_likely_currency(inner):
                n += 1
    return n


LATEX_RESIDUE_RE = re.compile(
    r"\\(begin|end|frac|sum|int|left|right|mathbf|mathcal|text)\b")


def count_latex_residue(xml: str) -> int:
    """LaTeX commands left in visible text (failed MathType conversion)."""
    n = 0
    for text in paragraph_texts(xml):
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


def text_equation_numbers(xml: str) -> list[str]:
    """Numbers written as plain text at the end of display-equation paragraphs.

    Supports both continuous (``1``) and chapter-based (``2-1``) labels, and
    ignores table cells or inline-equation prose paragraphs ending in ``(1)``.
    """
    root = etree.fromstring(xml.encode("utf-8"))
    nums = []
    for p in root.iter("{%s}p" % W_NS):
        if is_in_table(p):
            continue
        if not p.findall(".//{%s}object" % W_NS):
            continue
        text = "".join(t.text or "" for t in p.iter("{%s}t" % W_NS)).strip()
        m = re.search(r"\((\d+(?:-\d+)?)\)\s*$", text)
        if m and not text[:m.start()].strip():
            nums.append(m.group(1))
    return nums


def check_text_numbers(nums: list[str]) -> list[str]:
    """Return error messages for non-sequential text equation numbers."""
    if not nums:
        return []
    if all("-" not in n for n in nums):
        expected = [str(i) for i in range(1, len(nums) + 1)]
        if nums != expected:
            return [f"equation numbers not sequential: {nums}"]
        return []
    if all("-" in n for n in nums):
        chapters = {}
        order = []
        for n in nums:
            ch, seq = n.split("-")
            if ch not in chapters:
                chapters[ch] = []
                order.append(ch)
            chapters[ch].append(int(seq))
        errors = []
        prev = -1
        for ch in order:
            if int(ch) <= prev:
                errors.append(f"chapter numbers not ascending: {order}")
                break
            prev = int(ch)
            want = list(range(1, len(chapters[ch]) + 1))
            if chapters[ch] != want:
                errors.append(
                    f"chapter {ch} equation numbers not sequential: "
                    f"{chapters[ch]}")
        return errors
    return ["mixed continuous and chapter-based equation numbers"]


def cross_reference_report(xml: str) -> dict:
    """Count Word REF fields and MathType reference fields.

    Word REF fields (simple or complex) point at bookmarks.  MathType equation
    references use ``MTReference`` + ``GOTOBUTTON`` and a nested ``REF`` to a
    ``ZEqnNum...`` bookmark.  Broken targets are reported as warnings: the
    converter does not rewrite field code, so stale fields need manual
    inspection after a renumbering.
    """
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
            # EMR_EXTTEXTOUT*: header(8) + rclBounds(16) + iGraphicsMode(4) + exScale(4) + eyScale(4) = 36
            # EMRTEXT starts at +36: ptlReference(8) + nChars(4) at +44 + offString(4) at +48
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


def _paeth(a: int, b: int, c: int) -> int:
    p = a + b - c
    pa, pb, pc = abs(p - a), abs(p - b), abs(p - c)
    if pa <= pb and pa <= pc:
        return a
    return b if pb <= pc else c


def inspect_png_red(data: bytes) -> bool | None:
    """Detect red pixels in standard 8-bit RGB/RGBA PNG previews.

    Returns True/False when the image was decoded, or None when the PNG format
    is outside the supported subset (palette/16-bit/interlaced).
    """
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
    missing_previews = 0
    unsupported_previews = 0
    for obj in doc_root.iter(f"{{{W_NS}}}object"):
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
        "missing_previews": missing_previews,
        "unsupported_previews": unsupported_previews,
        "unchecked_previews": missing_previews + unsupported_previews,
    }


def notes_equations_report(items: dict[str, bytes]) -> dict:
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
        latex = count_latex_markers(xml)
        counts[f"{prefix}_omath"] = omath
        counts[f"{prefix}_latex"] = latex
    counts["total"] = sum(counts.values())
    return counts


def count_omath_outside_fallback(xml: str) -> tuple[int, int]:
    """OMML equations in the body vs. kept as mc:Fallback copies."""
    fallback = len(_OMATH_RE.findall("".join(_FALLBACK_RE.findall(xml))))
    cleaned = _FALLBACK_RE.sub("", xml)
    body = len(_OMATH_RE.findall(cleaned))
    return body, fallback


def validate(docx: str, allow_omath: bool = False) -> dict:
    items = read_docx_items(docx)
    xml = items["word/document.xml"].decode("utf-8")
    ole_objects = xml.count("<w:object")
    mathtype_objects = (xml.count('ProgID="Equation.DSMT4"')
                        + xml.count('ProgID="Equation.DSMT6"'))
    omath, fallback_omath = count_omath_outside_fallback(xml)
    markers = count_latex_markers(xml)
    residue = count_latex_residue(xml)
    fields = xml.count("MTPlaceRef")
    numbers = number_values(xml)
    text_numbers = text_equation_numbers(xml)
    cross_refs = cross_reference_report(xml)
    red_errors = red_error_objects_report(items)
    notes_eqs = notes_equations_report(items)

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
    if numbers and numbers != list(range(1, len(numbers) + 1)):
        errors.append(f"equation numbers not sequential: {numbers}")
    errors.extend(check_text_numbers(text_numbers))
    if cross_refs["broken"]:
        warnings.append(
            f"{cross_refs['broken']} cross-reference field(s) point to "
            f"missing bookmarks: {', '.join(cross_refs['broken_targets'])}")
    if cross_refs["mathtype_refs"] or cross_refs["gotobutton"]:
        warnings.append(
            f"{cross_refs['mathtype_refs']} MathType reference field(s) / "
            f"{cross_refs['gotobutton']} GOTOBUTTON field(s) present; "
            "update fields (Ctrl+A, F9) and inspect references after conversion")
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
        "missing_previews": red_errors["missing_previews"],
        "unsupported_previews": red_errors["unsupported_previews"],
        "unchecked_previews": red_errors["unchecked_previews"],
        "number_fields": fields,
        "numbers": numbers,
        "text_numbers": text_numbers,
        "cross_references": cross_refs,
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
