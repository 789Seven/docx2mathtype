"""Unified CLI entrypoint (``docx2mt``) orchestrating the full conversion pipeline."""

from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import sys
import tempfile

from . import (
    doctor,
    fallback_omml,
    fix_numbering,
    mt_prefs,
    offline,
    omml2tex,
    postprocess,
    renumber_chapters,
    sanitize_latex,
    table_transplant,
    validate,
)
from .io_utils import read_docx_items, write_docx_atomic


def _find_powershell() -> str:
    for candidate in ("pwsh", "powershell"):
        path = shutil.which(candidate)
        if path:
            return path
    raise FileNotFoundError("Neither pwsh nor powershell was found on PATH")


def _script_path(name: str) -> str:
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), name)


def _run_ps_convert(
    input_docx: str,
    output_docx: str,
    *,
    renumber_chapter: int = 0,
    strip_numbering: bool = False,
    chunk_size: int = 50,
    resume: bool = False,
    skip_cjk: bool = False,
    update_fields: bool = False,
) -> dict:
    ps = _find_powershell()
    cmd = [
        ps,
        "-NoProfile",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        _script_path("convert.ps1"),
        "-InputPath",
        os.path.abspath(input_docx),
        "-OutputPath",
        os.path.abspath(output_docx),
        "-ChunkSize",
        str(chunk_size),
    ]
    if renumber_chapter > 0:
        cmd.extend(["-RenumberChapter", str(renumber_chapter)])
    if strip_numbering:
        cmd.append("-StripNumbering")
    if resume:
        cmd.append("-Resume")
    if skip_cjk:
        cmd.append("-SkipCjk")
    if update_fields:
        cmd.append("-UpdateFields")

    proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    last_json = None
    for line in reversed(proc.stdout.splitlines()):
        line = line.strip()
        if line.startswith("{") and line.endswith("}"):
            try:
                last_json = json.loads(line)
                break
            except json.JSONDecodeError:
                pass
    if proc.returncode != 0 and (last_json is None or not last_json.get("ok")):
        detail = (last_json or {}).get("message") or proc.stderr.strip() or proc.stdout.strip()
        raise RuntimeError(f"convert.ps1 failed (exit {proc.returncode}): {detail}")
    return last_json or {"ok": True}


def _run_ps_export_pdf(input_docx: str, output_pdf: str) -> str:
    ps = _find_powershell()
    cmd = [
        ps,
        "-NoProfile",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        _script_path("export_pdf.ps1"),
        "-InputPath",
        os.path.abspath(input_docx),
        "-OutputPath",
        os.path.abspath(output_pdf),
    ]
    proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    if proc.returncode != 0:
        raise RuntimeError(f"export_pdf.ps1 failed: {proc.stderr.strip() or proc.stdout.strip()}")
    return os.path.abspath(output_pdf)


def _convert_tables_word_mode(
    out_abs: str,
    table_mode: str,
    chunk_size: int,
    steps: dict,
    *,
    skip_cjk: bool = False,
    offline_font_size: float | None = 12.0,
    omit_explicit_size: bool = False,
) -> tuple[int, bool]:
    """Convert table formulas in Word mode.

    Returns ``(skipped_cjk_count, ran_offline)``.
    """
    if table_mode == "transplant":
        tb_rep = table_transplant.transplant_table_formulas(
            out_abs,
            lambda donor_in, donor_out: _run_ps_convert(
                donor_in, donor_out, chunk_size=chunk_size
            ),
            skip_cjk=skip_cjk,
        )
        steps["table_transplant"] = tb_rep
        ran_offline = False
        if tb_rep.get("failed", 0) > 0:
            steps["offline_tables"] = offline.offline_convert(
                out_abs,
                font_size=offline_font_size,
                omit_explicit_size=omit_explicit_size,
            )
            ran_offline = True
        return tb_rep.get("skipped_cjk", 0), ran_offline
    else:
        steps["offline_tables"] = offline.offline_convert(
            out_abs,
            font_size=offline_font_size,
            omit_explicit_size=omit_explicit_size,
        )
        return 0, True


def _handle_skipped_cjk_word_mode(
    out_abs: str,
    nested_cjk: str,
    steps: dict,
    *,
    offline_font_size: float | None = 12.0,
    omit_explicit_size: bool = False,
) -> bool:
    """Handle CJK formulas skipped by Word TeXToggle. Returns True if offline ran."""
    if nested_cjk == "offline":
        steps["nested_cjk_offline"] = offline.offline_convert(
            out_abs,
            font_size=offline_font_size,
            omit_explicit_size=omit_explicit_size,
        )
        return True
    elif nested_cjk == "omml":
        steps["nested_cjk_omml"] = fallback_omml.fallback(out_abs, include_tables=True)
    return False


def _extract_full_pt_from_eqp(eqp_path: str) -> float | None:
    try:
        cp = mt_prefs.parse_eqp(mt_prefs.load_eqp_file(eqp_path))
        raw = cp.get("Sizes", "Full", fallback="").strip()
        if raw.lower().endswith("pt"):
            return float(raw[:-2].strip())
    except Exception:
        pass
    return None


def run_pipeline(
    input_docx: str,
    output_docx: str,
    *,
    use_offline: bool = False,
    chapters: bool = False,
    number_style: str = "dash",
    auto_number: bool = False,
    link_refs: bool = False,
    update_fields: bool = False,
    renumber_chapter: int = 0,
    strip_numbering: bool = False,
    tables: bool = True,
    table_mode: str = "transplant",
    nested_cjk: str = "offline",
    split_display_cjk: bool = False,
    eqp_path: str | None = None,
    font_size: float | None = None,
    keep_line_spacing: bool = False,
    fallback_on_fail: bool = False,
    chunk_size: int = 50,
    resume: bool = False,
    pdf_path: str | None = None,
    run_validate: bool = True,
) -> dict:
    """Run the end-to-end docx -> MathType conversion pipeline."""
    in_abs = os.path.abspath(input_docx)
    out_abs = os.path.abspath(output_docx)
    out_dir = os.path.dirname(out_abs) or "."
    os.makedirs(out_dir, exist_ok=True)

    num_modes = sum([bool(chapters), renumber_chapter > 0, bool(strip_numbering)])
    if num_modes > 1:
        raise ValueError(
            "--chapters, --renumber-chapter, and --strip-numbering are mutually exclusive"
        )
    if number_style not in ("dash", "dot"):
        raise ValueError(f"Unsupported --number-style {number_style!r}; expected 'dash' or 'dot'")
    if auto_number and not chapters:
        raise ValueError("--auto-number requires --chapters")
    if link_refs and not chapters:
        raise ValueError("--link-refs requires --chapters")
    if table_mode not in ("transplant", "offline"):
        raise ValueError(f"Unsupported --table-mode {table_mode!r}; expected 'transplant' or 'offline'")
    if nested_cjk not in ("offline", "omml", "mathtype"):
        raise ValueError(f"Unsupported --nested-cjk {nested_cjk!r}; expected 'offline', 'omml', or 'mathtype'")
    if eqp_path is not None:
        eqp_path = os.path.abspath(eqp_path)
        if not os.path.isfile(eqp_path):
            raise ValueError(f"--eqp file not found: {eqp_path}")
    if font_size is not None and not (4.0 <= font_size <= 72.0):
        raise ValueError(f"--font-size must be between 4 and 72 pt, got {font_size}")

    is_offline = use_offline or (sys.platform != "win32")
    if is_offline and resume:
        raise ValueError("--resume is only supported in Word mode")
    if is_offline and (renumber_chapter > 0 or strip_numbering):
        raise ValueError(
            "--renumber-chapter and --strip-numbering are not supported in offline mode "
            "(use --chapters or Word mode)"
        )

    progress_doc = out_abs + ".progress.docx"
    progress_json = out_abs + ".progress.json"
    if resume and (not os.path.isfile(progress_doc) or not os.path.isfile(progress_json)):
        raise ValueError(f"resume files not found: {progress_doc} / {progress_json}")

    xml = read_docx_items(in_abs)["word/document.xml"].decode("utf-8")
    omath_body, _ = validate.count_omath_outside_fallback(xml)
    has_doc_prefs, doc_prefs_text = mt_prefs.extract_docx_mt_prefs(in_abs)
    skip_cjk_in_word = (not is_offline) and (nested_cjk != "mathtype")
    has_mt6 = (not is_offline) and (mt_prefs.find_mt6_dll() is not None)
    explicit_offline_size = font_size
    if explicit_offline_size is None and eqp_path:
        explicit_offline_size = _extract_full_pt_from_eqp(eqp_path)
    effective_offline_size = explicit_offline_size if explicit_offline_size is not None else 12.0

    report: dict = {
        "input": in_abs,
        "output": out_abs,
        "mode": "offline" if is_offline else "word",
        "steps": {},
    }

    skipped_cjk_count = 0
    ran_offline_in_word = False
    if resume:
        report["steps"]["resume"] = {"progress_doc": progress_doc}
        ps_rep = _run_ps_convert(
            in_abs,
            out_abs,
            renumber_chapter=renumber_chapter,
            strip_numbering=strip_numbering,
            chunk_size=chunk_size,
            resume=True,
            skip_cjk=skip_cjk_in_word,
        )
        report["steps"]["convert"] = ps_rep
        skipped_cjk_count += ps_rep.get("skipped_cjk", 0)
        if tables and ps_rep.get("skipped_in_table", 0) > 0:
            tbl_sk, tbl_off = _convert_tables_word_mode(
                out_abs,
                table_mode,
                chunk_size,
                report["steps"],
                skip_cjk=skip_cjk_in_word,
                offline_font_size=effective_offline_size,
                omit_explicit_size=has_mt6,
            )
            skipped_cjk_count += tbl_sk
            ran_offline_in_word |= tbl_off
        if skipped_cjk_count > 0:
            ran_offline_in_word |= _handle_skipped_cjk_word_mode(
                out_abs,
                nested_cjk,
                report["steps"],
                offline_font_size=effective_offline_size,
                omit_explicit_size=has_mt6,
            )
        if fallback_on_fail and ps_rep.get("failed", 0) > 0:
            report["steps"]["fallback"] = fallback_omml.fallback(out_abs)
    else:
        tmp_dir = tempfile.mkdtemp(prefix="docx2mt_cli_")
        try:
            stage = os.path.join(tmp_dir, "stage.docx")
            if not is_offline and omath_body > 0:
                report["steps"]["omml2tex"] = omml2tex.convert_docx(in_abs, stage)
            else:
                shutil.copy2(in_abs, stage)

            report["steps"]["sanitize"] = sanitize_latex.sanitize(
                stage, split_display_cjk=split_display_cjk
            )

            if is_offline:
                shutil.copy2(stage, out_abs)
                report["steps"]["offline"] = offline.offline_convert(
                    out_abs,
                    font_size=effective_offline_size,
                    omml_font_size=explicit_offline_size,
                )
            else:
                ps_rep = _run_ps_convert(
                    stage,
                    out_abs,
                    renumber_chapter=renumber_chapter,
                    strip_numbering=strip_numbering,
                    chunk_size=chunk_size,
                    resume=False,
                    skip_cjk=skip_cjk_in_word,
                )
                report["steps"]["convert"] = ps_rep
                skipped_cjk_count += ps_rep.get("skipped_cjk", 0)
                if tables and ps_rep.get("skipped_in_table", 0) > 0:
                    tbl_sk, tbl_off = _convert_tables_word_mode(
                        out_abs,
                        table_mode,
                        chunk_size,
                        report["steps"],
                        skip_cjk=skip_cjk_in_word,
                        offline_font_size=effective_offline_size,
                        omit_explicit_size=has_mt6,
                    )
                    skipped_cjk_count += tbl_sk
                    ran_offline_in_word |= tbl_off
                if skipped_cjk_count > 0:
                    ran_offline_in_word |= _handle_skipped_cjk_word_mode(
                        out_abs,
                        nested_cjk,
                        report["steps"],
                        offline_font_size=effective_offline_size,
                        omit_explicit_size=has_mt6,
                    )
                if fallback_on_fail and ps_rep.get("failed", 0) > 0:
                    report["steps"]["fallback"] = fallback_omml.fallback(out_abs)
        finally:
            shutil.rmtree(tmp_dir, ignore_errors=True)

    # Apply MathType 7 preferences (--eqp / --font-size / inherited doc prefs) or upgrade
    # preview-less offline/nested-CJK OLEs with crisp vector WMF previews via MT6.dll.
    if not is_offline and has_mt6:
        if eqp_path is not None or font_size is not None:
            report["steps"]["format_equations"] = mt_prefs.format_docx_equations(
                out_abs,
                eqp_path=eqp_path,
                font_size=font_size,
                save_doc_prefs=True,
            )
        elif has_doc_prefs and doc_prefs_text:
            report["steps"]["format_equations"] = mt_prefs.format_docx_equations(
                out_abs,
                prefs_text=doc_prefs_text,
            )
        elif ran_offline_in_word:
            report["steps"]["format_equations"] = mt_prefs.format_docx_equations(
                out_abs,
                only_missing_previews=True,
            )

    if renumber_chapter > 0 and not is_offline:
        items = read_docx_items(out_abs)
        doc_xml = items["word/document.xml"].decode("utf-8")
        doc_xml, n_sec, n_norm = postprocess.normalize_all(doc_xml, renumber_chapter)
        doc_xml, n_cent = postprocess.center_unnumbered(doc_xml)
        doc_xml, n_fix, n_tabs = postprocess.fix_tabs(doc_xml)
        items["word/document.xml"] = doc_xml.encode("utf-8")
        write_docx_atomic(out_abs, items)
        report["steps"]["postprocess"] = {
            "section_markers_removed": n_sec,
            "number_fields_normalized": n_norm,
            "unnumbered_centered": n_cent,
            "tab_fixed_paragraphs": n_fix,
            "tabs_removed": n_tabs,
        }
        if not keep_line_spacing:
            report["steps"]["line_spacing"] = fix_numbering.fix_exact_line_spacing(out_abs)
    elif not strip_numbering and renumber_chapter == 0:
        fix_rep = fix_numbering.fix(out_abs)
        tab_rep = fix_numbering.ensure_number_tabs(out_abs)
        fix_rep.update(tab_rep)
        if not keep_line_spacing:
            fix_rep.update(fix_numbering.fix_exact_line_spacing(out_abs))
        report["steps"]["fix_numbering"] = fix_rep
    elif not keep_line_spacing:
        report["steps"]["line_spacing"] = fix_numbering.fix_exact_line_spacing(out_abs)

    need_word_field_update = update_fields
    if chapters:
        rc_rep = renumber_chapters.renumber(
            out_abs,
            style=number_style,
            auto_number=auto_number,
            link_refs=link_refs,
        )
        report["steps"]["renumber_chapters"] = rc_rep
        if rc_rep.get("ref_fields_updated", 0) > 0 or rc_rep.get("linked_refs_created", 0) > 0:
            need_word_field_update = True

    if need_word_field_update and not is_offline:
        report["steps"]["update_fields"] = _run_ps_convert(
            out_abs, out_abs, update_fields=True
        )

    if run_validate:
        allow_omath_flag = fallback_on_fail or (nested_cjk == "omml" and skipped_cjk_count > 0)
        val_rep = validate.validate(out_abs, allow_omath=allow_omath_flag)
        report["validation"] = val_rep
        report["ok"] = val_rep["ok"]
    else:
        report["ok"] = True

    if pdf_path:
        report["pdf"] = _run_ps_export_pdf(out_abs, pdf_path)

    return report


def _build_parser() -> argparse.ArgumentParser:
    ap = argparse.ArgumentParser(prog="docx2mt", description="docx2mathtype CLI")
    sub = ap.add_subparsers(dest="command", required=True)

    c = sub.add_parser("convert", help="Run full LaTeX/OMML -> MathType pipeline")
    c.add_argument("input", help="Input .docx file")
    c.add_argument("-o", "--output", default=None, help="Output .docx file (required unless --dry-run)")
    c.add_argument("--dry-run", action="store_true", help="Read-only preflight scan without converting")
    c.add_argument("--offline", action="store_true", help="Force pure-Python offline path")
    num_group = c.add_mutually_exclusive_group()
    num_group.add_argument("--chapters", action="store_true", help="Auto-renumber equations by chapter (2-1 / 2.1 / A-1)")
    num_group.add_argument("--renumber-chapter", type=int, default=0, help="Single-chapter renumber N (N-1, ...)")
    num_group.add_argument("--strip-numbering", action="store_true", help="Strip display equation numbers")
    c.add_argument("--number-style", choices=("dash", "dot"), default="dash", help="Chapter separator: dash (2-1) or dot (2.1)")
    c.add_argument("--auto-number", action="store_true", help="With --chapters, also number unnumbered display equations")
    c.add_argument("--link-refs", action="store_true", help="With --chapters, wrap equation numbers in Word bookmarks and convert matched text refs to clickable Word REF fields")
    c.add_argument("--update-fields", action="store_true", help="In Word mode, refresh all Word REF/SEQ fields via Word COM after conversion")
    c.add_argument("--no-tables", action="store_true", help="Skip converting table-cell formulas")
    c.add_argument("--table-mode", choices=("transplant", "offline"), default="transplant", help="Word-mode table strategy: real MathType transplant (default) or offline fallback")
    c.add_argument("--nested-cjk", choices=("offline", "omml", "mathtype"), default="offline", help="Word-mode handling for CJK formulas (e.g. P_{\\text{总}}, cases, display CJK): offline MathType OLE + MT6.dll Songti preview (default, zero mojibake), Word OMML, or force MathType TeXToggle")
    c.add_argument("--split-display-cjk", action="store_true", help="Demote display equations with top-level \\text{中文} to inline prose + math")
    c.add_argument("--eqp", default=None, help="Path to a MathType .eqp preference file to format all equations uniformly")
    c.add_argument("--font-size", type=float, default=None, help="Target equation full font size in pt (e.g. 10.5 or 12; works in both Word and offline mode)")
    c.add_argument("--keep-line-spacing", action="store_true", help="Do not relax lineRule='exact' on equation paragraphs")
    c.add_argument("--fallback", action="store_true", help="Fallback failed formulas to Word OMML")
    c.add_argument("--chunk-size", type=int, default=50, help="Snapshot interval in Word mode")
    c.add_argument("--resume", action="store_true", help="Resume an interrupted Word conversion")
    c.add_argument("--pdf", default=None, help="Export PDF for visual inspection")
    c.add_argument("--no-validate", action="store_true", help="Skip final validation")
    c.add_argument("--json", action="store_true", help="Compact JSON output")

    d = sub.add_parser("doctor", help="Check local environment readiness (Word/MathType/Python)")
    d.add_argument("docx", nargs="?", help="Optional .docx file for read-only preflight scan")
    d.add_argument("--json", action="store_true", help="Compact JSON output")

    for name, help_text in (
        ("omml", "Convert OMML equations to LaTeX text"),
        ("sanitize", "Sanitize LaTeX text inside a .docx"),
        ("offline", "Run pure-Python offline conversion"),
        ("fallback", "Convert leftover LaTeX text to OMML"),
        ("fix-numbering", "Merge split equation numbers, fix tabs, and relax exact spacing"),
        ("renumber-chapters", "Renumber equations by chapter and update references"),
        ("postprocess", "Post-process single-chapter MathType number fields"),
        ("validate", "Validate MathType objects, OMML/LaTeX residue, and numbering"),
    ):
        p = sub.add_parser(name, help=help_text, add_help=False)
        p.add_argument("rest", nargs=argparse.REMAINDER)

    return ap


def main(argv: list[str] | None = None) -> None:
    ap = _build_parser()
    args = ap.parse_args(argv)

    if args.command == "doctor":
        rep = doctor.inspect_docx(args.docx) if args.docx else doctor.run_doctor()
        print(json.dumps(rep, ensure_ascii=False, indent=None if args.json else 1))
        raise SystemExit(0 if rep["ok"] else 2)

    if args.command == "convert":
        if args.dry_run:
            rep = doctor.inspect_docx(args.input)
            print(json.dumps(rep, ensure_ascii=False, indent=None if args.json else 1))
            raise SystemExit(0)
        if not args.output:
            ap.error("the following arguments are required: -o/--output (unless --dry-run is set)")
        try:
            rep = run_pipeline(
                args.input,
                args.output,
                use_offline=args.offline,
                chapters=args.chapters,
                number_style=args.number_style,
                auto_number=args.auto_number,
                link_refs=args.link_refs,
                update_fields=args.update_fields,
                renumber_chapter=args.renumber_chapter,
                strip_numbering=args.strip_numbering,
                tables=not args.no_tables,
                table_mode=args.table_mode,
                nested_cjk=args.nested_cjk,
                split_display_cjk=args.split_display_cjk,
                eqp_path=args.eqp,
                font_size=args.font_size,
                keep_line_spacing=args.keep_line_spacing,
                fallback_on_fail=args.fallback,
                chunk_size=args.chunk_size,
                resume=args.resume,
                pdf_path=args.pdf,
                run_validate=not args.no_validate,
            )
        except ValueError as exc:
            ap.error(str(exc))
        print(json.dumps(rep, ensure_ascii=False, indent=None if args.json else 1))
        raise SystemExit(0 if rep["ok"] else 2)

    dispatch = {
        "omml": omml2tex.main,
        "sanitize": sanitize_latex.main,
        "offline": offline.main,
        "fallback": fallback_omml.main,
        "fix-numbering": fix_numbering.main,
        "renumber-chapters": renumber_chapters.main,
        "postprocess": postprocess.main,
        "validate": validate.main,
    }
    old_argv = sys.argv
    try:
        sys.argv = [f"docx2mt {args.command}", *args.rest]
        dispatch[args.command]()
    finally:
        sys.argv = old_argv


if __name__ == "__main__":
    main()
