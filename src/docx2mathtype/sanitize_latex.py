"""Pre-sanitize LaTeX text in a docx before MathType conversion.

Operations:
  * ``aligned`` / ``split`` / ``gather`` / ``align`` / ``multline`` / ``eqnarray``
    (and ``*`` variants) -> ``matrix`` (MathType's TeX toggle cannot parse
    those multi-line environments; alignment is lost but the formula renders),
    and ``equation`` / ``displaymath`` wrappers are unwrapped;
  * bare display environments without ``$...$``/``\\[...\\]`` delimiters are
    wrapped as ``$$...$$`` even when the same paragraph also has inline math;
  * strip non-visual ``\\label{...}``, ``\\nonumber``, ``\\notag`` inside
    formulas;
  * full-width formula delimiters (``＄`` -> ``$``, ``\\［`` / ``\\］`` ->
    ``\\[`` / ``\\]``) normalized without touching Chinese prose brackets
    such as ``［1］``;
  * ``\\text{中文}`` inside a formula -> the Chinese text is moved OUT of the
    formula in original reading order (MathType mis-encodes CJK inside
    equations).  Example: ``$\\text{电压}=\\frac{U}{I}$`` -> ``电压 $=\\frac{U}{I}$``.
    Formulas inside environments like ``cases``/``matrix`` are left untouched
    to avoid breaking ``\\begin``/``\\end`` balance;
  * ``\\mid`` -> ``|`` inside formulas (MathType renders ``\\mid`` as a bar
    followed by an unbalanced space, e.g. ``P(A| B)``);
  * preflight warning for unsupported macros/packages such as ``\\ce{}``,
    ``\\SI{}``, ``\\newcommand``, ``\\def``, ``\\tag{}``, and ``alignat``.

Usage:
    python -m docx2mathtype.sanitize_latex document.docx [--json]
"""

from __future__ import annotations

import argparse
import json
import re

from lxml import etree

from .io_utils import (W_NS, is_likely_currency, para_w_text,
                       read_docx_items, replace_para_span, write_docx_atomic)

W = W_NS

MULTILINE_ENV_RE = re.compile(
    r"\\(begin|end)\{(?:aligned\*?|split|gather\*?|align\*?|multline\*?|eqnarray\*?)\}"
)
EQUATION_WRAPPER_RE = re.compile(r"\\(?:begin|end)\{(?:equation\*?|displaymath)\}")
BARE_ENV_RE = re.compile(
    r"\\begin\{(aligned\*?|align\*?|gather\*?|split|multline\*?|eqnarray\*?|equation\*?|displaymath)\}"
    r".*?\\end\{\1\}", re.S)
STRIP_CMD_RE = re.compile(r"\\label\{[^}]*\}|\\(?:nonumber|notag)(?![A-Za-z])")

UNSUPPORTED_PATTERNS = (
    (r"\ce{}", re.compile(r"\\ce\s*\{")),
    (r"\SI{}", re.compile(r"\\(?:SI|si|num)\s*\{")),
    (r"\newcommand", re.compile(r"\\(?:re)?newcommand\b")),
    (r"\def", re.compile(r"\\def\s*\\")),
    (r"\tag{}", re.compile(r"\\tag\s*\{")),
    ("alignat", re.compile(r"\\begin\{alignat\*?\}")),
)

DELIM_RE = re.compile(r"\uff04|[\\\uff3c]\uff3b|[\\\uff3c]\uff3d")
CJK_TEXT_RE = re.compile(r"\\text\{([^}]*[\u4e00-\u9fa5][^}]*)\}")
FORMULA_RE = re.compile(r"\$\$(.+?)\$\$|\\\[(.+?)\\\]|(?<!\\)\$(?!\$)([^$]+?)(?<!\\)\$", re.S)
MID_RE = re.compile(r"\\mid(?![A-Za-z])")
ENV_RE = re.compile(r"\\begin\{([^}]+)\}")
EDGE_SPACE_LEFT_RE = re.compile(r"(?:\\qquad|\\quad|\\[,;: ]|\s)+$")
EDGE_SPACE_RIGHT_RE = re.compile(r"^(?:\\qquad|\\quad|\\[,;: ]|\s)+")


def _formula_parts(m):
    if m.group(1) is not None:
        return "$$", m.group(1), "$$", True
    if m.group(2) is not None:
        return "\\[", m.group(2), "\\]", True
    return "$", m.group(3), "$", False


def _has_cjk_inside_env(inner: str) -> bool:
    """Return True if CJK \\text{} appears inside a \\begin{...} environment."""
    if not ENV_RE.search(inner):
        return False
    for m in re.finditer(r"\\begin\{([^}]+)\}(.*?)\\end\{\1\}", inner, re.S):
        if CJK_TEXT_RE.search(m.group(2)):
            return True
    return False


def _trim_math_fragment(frag: str, trim_left: bool, trim_right: bool) -> str:
    if trim_left:
        frag = EDGE_SPACE_RIGHT_RE.sub("", frag)
    if trim_right:
        frag = EDGE_SPACE_LEFT_RE.sub("", frag)
    return frag.strip()


def detect_unsupported_latex(formula: str) -> list[dict]:
    """Return unsupported LaTeX command descriptors found inside ``formula``."""
    found: list[dict] = []
    snippet = formula.strip()
    if len(snippet) > 80:
        snippet = snippet[:77] + "..."
    for cmd_name, pat in UNSUPPORTED_PATTERNS:
        if pat.search(formula):
            found.append({"command": cmd_name, "snippet": snippet})
    return found


def split_cjk_formulas(text: str) -> tuple[str, int]:
    """Move ``\\text{中文}`` out of formulas in original reading order.

    Display formulas are demoted to inline so the Chinese text and the
    remaining formula segments stay on one line.  Formulas containing CJK
    inside environments (e.g. ``cases``) are left untouched to preserve
    environment balance.
    """
    n = 0

    def repl(m):
        nonlocal n
        open_, inner, close, display = _formula_parts(m)
        if not CJK_TEXT_RE.search(inner):
            return m.group(0)
        if _has_cjk_inside_env(inner):
            return m.group(0)

        parts = CJK_TEXT_RE.split(inner)
        tokens: list[tuple[str, str]] = []
        last_idx = len(parts) - 1
        for idx, part in enumerate(parts):
            if idx % 2 == 1:
                cjk = part.strip()
                if cjk:
                    tokens.append(("cjk", cjk))
            else:
                frag = _trim_math_fragment(
                    part,
                    trim_left=(idx > 0),
                    trim_right=(idx < last_idx),
                )
                if frag:
                    tokens.append(("math", frag))

        n += 1
        if not tokens:
            return ""
        math_open = "$" if display else open_
        math_close = "$" if display else close
        rendered: list[str] = []
        for kind, val in tokens:
            if kind == "cjk":
                rendered.append(val)
            else:
                rendered.append(f"{math_open}{val}{math_close}")
        return " ".join(rendered)

    return FORMULA_RE.sub(repl, text), n


def normalize_mid(text: str) -> tuple[str, int]:
    """MathType renders ``\\mid`` as ``|`` plus an unbalanced trailing space.

    Replace it with a plain ``|`` inside formulas only (``\\|`` for norms and
    ``\\middle|`` are left alone because the regex requires a non-letter after
    ``\\mid``).
    """
    n = 0

    def repl(m):
        nonlocal n
        open_, inner, close, _display = _formula_parts(m)
        new_inner, k = MID_RE.subn("|", inner)
        if not k:
            return m.group(0)
        n += k
        return open_ + new_inner + close

    return FORMULA_RE.sub(repl, text), n


def _normalize_delimiters_in_para(p) -> dict[str, int]:
    """Normalize full-width formula delimiters in a paragraph via spans."""
    text = para_w_text(p)
    matches = list(DELIM_RE.finditer(text))
    counts: dict[str, int] = {}
    for m in reversed(matches):
        ch = m.group(0)
        if ch == "\uff04":
            repl = "$"
        elif ch.endswith("\uff3b"):
            repl = r"\["
        else:
            repl = r"\]"
        if replace_para_span(p, m.start(), m.end(), repl):
            counts[ch] = counts.get(ch, 0) + 1
    return counts


def _wrap_bare_envs(p, text: str) -> int:
    """Wrap bare display environments (no ``$...$``/``\\[...\\]``) as display math."""
    existing = [(fm.start(), fm.end()) for fm in FORMULA_RE.finditer(text)]
    n = 0
    for m in reversed(list(BARE_ENV_RE.finditer(text))):
        if any(not (m.end() <= s or m.start() >= e) for s, e in existing):
            continue
        inner = STRIP_CMD_RE.sub("", m.group(0))
        inner = EQUATION_WRAPPER_RE.sub("", inner)
        body = MULTILINE_ENV_RE.sub(
            lambda em: f"\\{em.group(1)}{{matrix}}", inner).strip()
        if replace_para_span(p, m.start(), m.end(), f"$${body}$$"):
            n += 1
    return n


def sanitize(docx: str) -> dict:
    items = read_docx_items(docx)
    root = etree.fromstring(items["word/document.xml"])

    counts: dict[str, int] = {}
    cjk_moved = mid_replaced = cjk_skipped_in_env = cjk_only_formula = 0
    bare_env_wrapped = 0
    unsupported: list[dict] = []
    warnings: list[str] = []

    for p in root.iter(f"{{{W}}}p"):
        delim_counts = _normalize_delimiters_in_para(p)
        for k, v in delim_counts.items():
            counts[k] = counts.get(k, 0) + v

        text = para_w_text(p)
        if r"\begin{" in text:
            wrapped = _wrap_bare_envs(p, text)
            if wrapped:
                bare_env_wrapped += wrapped
                text = para_w_text(p)
        if "$" not in text and "\\[" not in text:
            continue

        matches = list(FORMULA_RE.finditer(text))
        for m in reversed(matches):
            raw_formula = m.group(0)
            is_display = m.group(1) is not None or m.group(2) is not None
            if not is_display and is_likely_currency((m.group(3) or "").strip()):
                continue
            updated = raw_formula

            def _env_repl(em):
                tok = em.group(0)
                counts[tok] = counts.get(tok, 0) + 1
                return f"\\{em.group(1)}{{matrix}}"

            updated = MULTILINE_ENV_RE.sub(_env_repl, updated)

            def _strip_repl(sm):
                tok = sm.group(0)
                counts[tok] = counts.get(tok, 0) + 1
                return ""

            updated = EQUATION_WRAPPER_RE.sub(_strip_repl, updated)
            updated = STRIP_CMD_RE.sub(_strip_repl, updated)

            updated, n_mid = normalize_mid(updated)
            mid_replaced += n_mid

            before_cjk = updated
            updated, n_cjk = split_cjk_formulas(updated)
            cjk_moved += n_cjk
            if n_cjk == 0 and CJK_TEXT_RE.search(before_cjk):
                cjk_skipped_in_env += 1
            elif n_cjk > 0 and is_display and "$" not in updated and "\\[" not in updated:
                cjk_only_formula += 1
                warnings.append(
                    f"display formula became plain text after removing CJK (check orphan number): {updated[:60]}"
                )

            if len(unsupported) < 50:
                for item in detect_unsupported_latex(updated):
                    if len(unsupported) < 50:
                        unsupported.append(item)

            if updated != raw_formula:
                replace_para_span(p, m.start(), m.end(), updated)

    if unsupported:
        cmds = sorted({u["command"] for u in unsupported})
        warnings.append(
            f"{len(unsupported)} formula(s) use unsupported LaTeX ({', '.join(cmds)}) "
            "that MathType renders as red error text"
        )

    if bare_env_wrapped:
        warnings.append(
            f"{bare_env_wrapped} bare LaTeX environment(s) wrapped as display math "
            "(no $...$/\\[...\\] delimiters found)")

    items["word/document.xml"] = etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True)
    write_docx_atomic(docx, items)
    return {
        "replacements": counts,
        "cjk_out_of_formula": cjk_moved,
        "cjk_skipped_in_env": cjk_skipped_in_env,
        "cjk_only_formula": cjk_only_formula,
        "bare_env_wrapped": bare_env_wrapped,
        "mid_normalized": mid_replaced,
        "unsupported_latex": unsupported,
        "warnings": warnings,
        "total": sum(counts.values()) + cjk_moved + mid_replaced + bare_env_wrapped,
    }


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("docx")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()
    print(json.dumps(sanitize(args.docx), ensure_ascii=False))


if __name__ == "__main__":
    main()
