"""Environment diagnostics (``docx2mt doctor``) and read-only docx preflight (``--dry-run``)."""

from __future__ import annotations

import argparse
import importlib.util
import json
import os
import shutil
import subprocess
import sys

from lxml import etree

from . import fallback_omml, omml2tex, sanitize_latex, validate
from .io_utils import (
    M_NS,
    W_NS,
    is_in_table,
    is_likely_currency,
    para_w_text,
    read_docx_items,
)


def _has_module(name: str) -> bool:
    return importlib.util.find_spec(name) is not None


def _windows_process_pids(image_name: str) -> list[int]:
    if sys.platform != "win32":
        return []
    try:
        proc = subprocess.run(
            ["tasklist", "/FI", f"IMAGENAME eq {image_name}", "/FO", "CSV", "/NH"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=5,
        )
    except Exception:
        return []
    pids: list[int] = []
    for line in proc.stdout.splitlines():
        line = line.strip()
        if not line or not line.startswith('"'):
            continue
        cols = [c.strip('"') for c in line.split('","')]
        if len(cols) >= 2 and cols[0].lower() == image_name.lower():
            try:
                pids.append(int(cols[1]))
            except ValueError:
                pass
    return pids


def _try_find(fn) -> str | None:
    try:
        return fn()
    except FileNotFoundError:
        return None


def run_doctor() -> dict:
    """Inspect local environment readiness for Word and offline conversion paths."""
    pkg_dir = os.path.dirname(os.path.abspath(__file__))
    convert_ps1 = os.path.join(pkg_dir, "convert.ps1")
    export_pdf_ps1 = os.path.join(pkg_dir, "export_pdf.ps1")
    scripts_ok = os.path.isfile(convert_ps1) and os.path.isfile(export_pdf_ps1)

    py_ok = sys.version_info >= (3, 12)
    packages = {
        "lxml": _has_module("lxml"),
        "latex2mathml": _has_module("latex2mathml"),
        "omml_converter": _has_module("omml_converter"),
        "python_docx": _has_module("docx"),
        "pymupdf": _has_module("fitz"),
    }

    ps_path = shutil.which("pwsh") or shutil.which("powershell")
    omml2mml = _try_find(omml2tex.find_omml2mml_xsl)
    mml2omml = _try_find(fallback_omml.find_mml2omml_xsl)

    word_pids = _windows_process_pids("WINWORD.EXE")
    mt_pids = _windows_process_pids("MathType.exe")

    offline_ready = py_ok and packages["lxml"] and packages["latex2mathml"] and packages["omml_converter"]
    word_ready = (
        sys.platform == "win32"
        and offline_ready
        and scripts_ok
        and bool(ps_path)
        and not word_pids
    )

    advice: list[str] = []
    if not py_ok:
        advice.append("Upgrade Python to >= 3.12 (required by omml-converter).")
    if not scripts_ok:
        advice.append("PowerShell scripts missing from package directory; reinstall docx2mathtype.")
    if sys.platform != "win32":
        advice.append("Non-Windows platform detected: use `docx2mt convert --offline` (pure Python).")
    else:
        if word_pids:
            advice.append(
                f"Close Microsoft Word (PID {', '.join(map(str, word_pids))}) before running the Word path."
            )
        if mt_pids:
            advice.append(
                f"Desktop MathType is running (PID {', '.join(map(str, mt_pids))}); "
                "close it if Word COM calls hang or fail with RPC_E_CALL_REJECTED."
            )
        if not ps_path:
            advice.append("PowerShell was not found on PATH; Word path unavailable.")
    if not omml2mml or not mml2omml:
        advice.append(
            "Office XSL stylesheet(s) not found; pure-Python OMML<->MathML fallback will be used automatically."
        )

    return {
        "ok": offline_ready,
        "python": {
            "version": f"{sys.version_info.major}.{sys.version_info.minor}.{sys.version_info.micro}",
            "ok": py_ok,
        },
        "platform": sys.platform,
        "packages": packages,
        "scripts_packaged": {
            "ok": scripts_ok,
            "convert_ps1": os.path.isfile(convert_ps1),
            "export_pdf_ps1": os.path.isfile(export_pdf_ps1),
        },
        "office_xsl": {
            "omml2mml": omml2mml,
            "mml2omml": mml2omml,
            "pure_python_fallback": not (omml2mml and mml2omml),
        },
        "powershell": ps_path,
        "running_word_pids": word_pids,
        "running_mathtype_pids": mt_pids,
        "word_path_ready": word_ready,
        "offline_path_ready": offline_ready,
        "recommended_mode": "word" if word_ready else "offline",
        "advice": advice,
    }


def inspect_docx(path: str) -> dict:
    """Read-only preflight scan of a .docx before running conversion."""
    abs_path = os.path.abspath(path)
    items = read_docx_items(abs_path)
    xml = items["word/document.xml"].decode("utf-8")
    root = etree.fromstring(items["word/document.xml"])

    mathtype_objects = (
        xml.count('ProgID="Equation.DSMT4"') + xml.count('ProgID="Equation.DSMT6"')
    )
    word_omath, fallback_omath = validate.count_omath_outside_fallback(xml)
    cross_refs = validate.cross_reference_report(xml)
    notes_eqs = validate.notes_equations_report(items)

    body_inline = body_display = table_latex = 0
    bare_envs = multiline_bare_envs = cjk_in_formulas = 0
    unsupported: list[dict] = []

    body = root.find(f"{{{W_NS}}}body")
    if body is not None:
        children = list(body)
        i = 0
        while i < len(children):
            el = children[i]
            if el.tag == f"{{{W_NS}}}p" and not (
                el.findall(f".//{{{W_NS}}}object") or el.findall(f".//{{{M_NS}}}oMath")
            ):
                txt = para_w_text(el)
                if "$" not in txt and "\\[" not in txt:
                    om = sanitize_latex.BARE_OPEN_RE.match(txt.strip())
                    if om:
                        end_tok = f"\\end{{{om.group(1)}}}"
                        if end_tok not in txt:
                            for j in range(i + 1, min(len(children), i + 31)):
                                pj = children[j]
                                if pj.tag != f"{{{W_NS}}}p" or (
                                    pj.findall(f".//{{{W_NS}}}object")
                                    or pj.findall(f".//{{{M_NS}}}oMath")
                                ):
                                    break
                                tj = para_w_text(pj)
                                if "$" in tj or "\\[" in tj:
                                    break
                                if end_tok in tj:
                                    multiline_bare_envs += 1
                                    if len(unsupported) < 50:
                                        merged_txt = " ".join(
                                            para_w_text(children[k]).strip()
                                            for k in range(i, j + 1)
                                        )
                                        for u in sanitize_latex.detect_unsupported_latex(merged_txt):
                                            if len(unsupported) < 50:
                                                unsupported.append(u)
                                    i = j
                                    break
            i += 1

    for p in root.iter(f"{{{W_NS}}}p"):
        text = para_w_text(p)
        in_tbl = is_in_table(p)

        existing = [(fm.start(), fm.end()) for fm in sanitize_latex.FORMULA_RE.finditer(text)]
        if r"\begin{" in text:
            for bm in sanitize_latex.BARE_ENV_RE.finditer(text):
                if not any(not (bm.end() <= s or bm.start() >= e) for s, e in existing):
                    bare_envs += 1
                    if len(unsupported) < 50:
                        for u in sanitize_latex.detect_unsupported_latex(bm.group(0)):
                            if len(unsupported) < 50:
                                unsupported.append(u)

        if "$" not in text and "\\[" not in text:
            continue
        for m in sanitize_latex.FORMULA_RE.finditer(text):
            is_display = m.group(1) is not None or m.group(2) is not None
            raw_inner = m.group(1) or m.group(2) or m.group(3) or ""
            if not is_display and is_likely_currency(raw_inner):
                continue
            inner = raw_inner.strip()
            if in_tbl:
                table_latex += 1
            elif is_display:
                body_display += 1
            else:
                body_inline += 1
            if sanitize_latex.CJK_TEXT_RE.search(inner):
                cjk_in_formulas += 1
            if len(unsupported) < 50:
                for u in sanitize_latex.detect_unsupported_latex(m.group(0)):
                    if len(unsupported) < 50:
                        unsupported.append(u)

    recommended_steps: list[str] = []
    if word_omath > 0:
        recommended_steps.append("omml2tex")
    if (
        body_inline
        or body_display
        or table_latex
        or bare_envs
        or multiline_bare_envs
        or word_omath
    ):
        recommended_steps.append("sanitize_latex")
        recommended_steps.append("convert (word or offline)")
    if table_latex > 0:
        recommended_steps.append("offline (table cells)")
    recommended_steps.append("fix_numbering")
    recommended_steps.append("validate")

    warnings: list[str] = []
    if unsupported:
        cmds = sorted({u["command"] for u in unsupported})
        warnings.append(
            f"{len(unsupported)} formula(s) use unsupported LaTeX ({', '.join(cmds)})"
        )
    if notes_eqs["total"] > 0:
        warnings.append(
            f"{notes_eqs['total']} equation(s) found in footnotes/endnotes "
            "(not converted automatically)"
        )
    if cross_refs["broken"]:
        warnings.append(
            f"{cross_refs['broken']} broken cross-reference field(s) already present"
        )

    total_to_convert = (
        word_omath + body_inline + body_display + table_latex + bare_envs + multiline_bare_envs
    )

    return {
        "ok": True,
        "dry_run": True,
        "input": abs_path,
        "existing_mathtype_objects": mathtype_objects,
        "word_omath": word_omath,
        "fallback_omath": fallback_omath,
        "body_latex_inline": body_inline,
        "body_latex_display": body_display,
        "table_latex": table_latex,
        "bare_envs": bare_envs,
        "multiline_bare_envs": multiline_bare_envs,
        "total_to_convert": total_to_convert,
        "cjk_in_formulas": cjk_in_formulas,
        "unsupported_latex": unsupported,
        "notes_equations": notes_eqs,
        "cross_references": cross_refs,
        "recommended_steps": recommended_steps,
        "warnings": warnings,
    }


def main(argv: list[str] | None = None) -> None:
    ap = argparse.ArgumentParser(
        description="Check docx2mathtype environment or run a read-only docx preflight"
    )
    ap.add_argument("docx", nargs="?", help="Optional .docx file to inspect (dry-run preflight)")
    ap.add_argument("--json", action="store_true", help="Compact JSON output")
    args = ap.parse_args(argv)
    report = inspect_docx(args.docx) if args.docx else run_doctor()
    print(json.dumps(report, ensure_ascii=False, indent=None if args.json else 1))
    raise SystemExit(0 if report["ok"] else 2)


if __name__ == "__main__":
    main()
