"""Validate a docx after LaTeX -> MathType conversion.

Checks:
  * MathType objects exist (``<w:object`` with ``Equation.DSMT4``);
  * no Word built-in equations remain (``m:oMath`` == 0), unless allowed;
  * no LaTeX text markers remain (``$...$`` / ``\\[...\\]``) in text nodes;
  * number fields are consecutive when numbering was rebuilt.

Usage:
    python validate.py out.docx [--allow-omath] [--json]
"""

from __future__ import annotations

import argparse
import json
import re
import zipfile


def read_xml(docx: str) -> str:
    with zipfile.ZipFile(docx) as z:
        return z.read("word/document.xml").decode("utf-8")


def text_nodes(xml: str) -> list[str]:
    return re.findall(r"<w:t[^>]*>([^<]*)</w:t>", xml)


def count_latex_markers(xml: str) -> int:
    n = 0
    for text in text_nodes(xml):
        n += len(re.findall(r"\$\$[^$]+\$\$", text))
        n += len(re.findall(r"\\\[[^\]]+\\\]", text))
        n += len(re.findall(r"\$(?!\$)[^$]+\$", text))
    return n


LATEX_RESIDUE_RE = re.compile(
    r"\\(begin|end|frac|sum|int|left|right|mathbf|mathcal|text)\b")


def count_latex_residue(xml: str) -> int:
    """LaTeX commands left in visible text (failed MathType conversion)."""
    n = 0
    for text in text_nodes(xml):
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


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def text_equation_numbers(xml: str) -> list[str]:
    """Numbers written as plain text at the end of equation paragraphs.

    Supports both continuous (``1``) and chapter-based (``2-1``) labels.
    """
    from lxml import etree
    root = etree.fromstring(xml.encode("utf-8"))
    nums = []
    for p in root.iter("{%s}p" % W_NS):
        if not p.findall(".//{%s}object" % W_NS):
            continue
        text = "".join(t.text or "" for t in p.iter("{%s}t" % W_NS)).strip()
        m = re.search(r"\((\d+(?:-\d+)?)\)\s*$", text)
        if m:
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


def count_omath_outside_fallback(xml: str) -> tuple[int, int]:
    """OMML equations in the body vs. kept as mc:Fallback copies."""
    fallback = len(re.findall(r"<m:oMath[ >/]",
                              "".join(re.findall(r"<mc:Fallback>.*?</mc:Fallback>",
                                                 xml, flags=re.S))))
    cleaned = re.sub(r"<mc:Fallback>.*?</mc:Fallback>", "", xml, flags=re.S)
    body = len(re.findall(r"<m:oMath[ >/]", cleaned))
    return body, fallback


def validate(docx: str, allow_omath: bool = False) -> dict:
    xml = read_xml(docx)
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

    return {
        "ok": not errors,
        "mathtype_objects": mathtype_objects,
        "ole_objects": ole_objects,
        "word_omath": omath,
        "fallback_omath": fallback_omath,
        "latex_markers_left": markers,
        "latex_residue": residue,
        "number_fields": fields,
        "numbers": numbers,
        "text_numbers": text_numbers,
        "cross_references": cross_refs,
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
