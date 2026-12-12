"""Pre-sanitize LaTeX text in a docx before MathType conversion.

Operations:
  * ``aligned`` / ``split`` / ``gather`` / ``align`` / ``multline`` / ``eqnarray``
    / ``flalign`` (and ``*`` variants) -> ``matrix`` (MathType's TeX toggle
    cannot parse those multi-line environments; alignment is lost but the
    formula renders), and ``equation`` / ``displaymath`` / ``subequations``
    wrappers are unwrapped;
  * bare display environments without ``$...$``/``\\[...\\]`` delimiters are
    wrapped as ``$$...$$`` (including multi-paragraph bare environments split
    across lines, with unescaped ``%`` line comments stripped);
  * inline ``\\(...\\)`` formulas are normalized to ``$...$``;
  * ``\\bm{...}`` -> ``\\mathbf{...}`` and ``\\operatorname[*]{...}`` ->
    ``\\mathrm{...}`` (avoiding MathType red error text);
  * common Unicode math/unit symbols inside formulas (outside ``\\text{}``),
    such as ``℃``, ``°``, ``×``, ``≤``, ``≥``, ``α``–``ω``, are converted to
    standard LaTeX commands;
  * strip non-visual ``\\label{...}``, ``\\nonumber``, ``\\notag`` inside
    formulas;
  * full-width formula delimiters (``＄`` -> ``$``, ``\\［`` / ``\\］`` ->
    ``\\[`` / ``\\]``) normalized without touching Chinese prose brackets
    such as ``［1］``;
  * ``\\text{中文}`` inside a formula -> the Chinese text is moved OUT of the
    formula in original reading order;
  * ``\\mid`` -> ``|`` inside formulas;
  * code-styled paragraphs (``Code``, ``SourceCode``, ``代码块``) and
    ``mc:Fallback`` duplicates are skipped untouched;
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

from .io_utils import (
    FORMULA_RE,
    M_NS,
    W_NS,
    XML_SPACE,
    collect_style_metadata,
    has_direct_omath,
    has_mathtype_object,
    in_mc_fallback,
    is_code_paragraph,
    is_likely_currency,
    para_w_text,
    read_docx_items,
    replace_para_span,
    write_docx_atomic,
)

W = W_NS
M = M_NS

MULTILINE_ENV_RE = re.compile(
    r"\\(begin|end)\{(?:aligned\*?|split|gather\*?|align\*?|multline\*?|eqnarray\*?|flalign\*?)\}"
)
EQUATION_WRAPPER_RE = re.compile(
    r"\\(?:begin|end)\{(?:equation\*?|displaymath|subequations)\}"
)
_BARE_ENV_NAMES = (
    r"aligned\*?|align\*?|gather\*?|split|multline\*?|eqnarray\*?|"
    r"flalign\*?|equation\*?|displaymath|subequations"
)
BARE_ENV_RE = re.compile(
    rf"\\begin\{{({_BARE_ENV_NAMES})\}}.*?\\end\{{\1\}}", re.S)
BARE_OPEN_RE = re.compile(rf"^\\begin\{{({_BARE_ENV_NAMES})\}}")
STRIP_CMD_RE = re.compile(r"\\label\{[^}]*\}|\\(?:nonumber|notag)(?![A-Za-z])")
_LINE_COMMENT_RE = re.compile(r"(?<!\\)%.*$")

_BM_CMD_RE = re.compile(r"\\bm(?=\s*\{)")
_OPERATORNAME_RE = re.compile(r"\\operatorname\*?\s*\{")
_TEXT_SPAN_RE = re.compile(r"(\\text\{[^}]*\})")

_UNICODE_MATH_MAP = {
    "\u2103": r"^{\circ}\mathrm{C}",
    "\u2109": r"^{\circ}\mathrm{F}",
    "\u00b0": r"^{\circ}",
    "\u00d7": r"\times",
    "\u00f7": r"\div",
    "\u00b1": r"\pm",
    "\u2213": r"\mp",
    "\u2264": r"\le",
    "\u2265": r"\ge",
    "\u2260": r"\ne",
    "\u2248": r"\approx",
    "\u2261": r"\equiv",
    "\u221e": r"\infty",
    "\u2192": r"\to",
    "\u2190": r"\leftarrow",
    "\u2194": r"\leftrightarrow",
    "\u21d2": r"\Rightarrow",
    "\u21d0": r"\Leftarrow",
    "\u21d4": r"\Leftrightarrow",
    "\u2208": r"\in",
    "\u2209": r"\notin",
    "\u2202": r"\partial",
    "\u2207": r"\nabla",
    "\u2211": r"\sum",
    "\u220f": r"\prod",
    "\u222b": r"\int",
    "\u00b7": r"\cdot",
    "\u22c5": r"\cdot",
    "\u2212": "-",
    "\u2032": "'",
    # Greek letters
    "\u03b1": r"\alpha", "\u03b2": r"\beta", "\u03b3": r"\gamma",
    "\u03b4": r"\delta", "\u03b5": r"\varepsilon", "\u03f5": r"\epsilon",
    "\u03b6": r"\zeta", "\u03b7": r"\eta", "\u03b8": r"\theta",
    "\u03d1": r"\vartheta", "\u03b9": r"\iota", "\u03ba": r"\kappa",
    "\u03bb": r"\lambda", "\u03bc": r"\mu", "\u03bd": r"\nu",
    "\u03be": r"\xi", "\u03c0": r"\pi", "\u03d6": r"\varpi",
    "\u03c1": r"\rho", "\u03f1": r"\varrho", "\u03c3": r"\sigma",
    "\u03c2": r"\varsigma", "\u03c4": r"\tau", "\u03c5": r"\upsilon",
    "\u03c6": r"\varphi", "\u03d5": r"\phi", "\u03c7": r"\chi",
    "\u03c8": r"\psi", "\u03c9": r"\omega",
    "\u0393": r"\Gamma", "\u0394": r"\Delta", "\u0398": r"\Theta",
    "\u039b": r"\Lambda", "\u039e": r"\Xi", "\u03a0": r"\Pi",
    "\u03a3": r"\Sigma", "\u03a5": r"\Upsilon", "\u03a6": r"\Phi",
    "\u03a8": r"\Psi", "\u03a9": r"\Omega",
}
_UNICODE_MATH_RE = re.compile(
    "[" + "".join(re.escape(k) for k in _UNICODE_MATH_MAP) + "]"
)
_ENDS_CTRL_WORD_RE = re.compile(r"\\[A-Za-z]+$")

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
MID_RE = re.compile(r"\\mid(?![A-Za-z])")
ENV_RE = re.compile(r"\\begin\{([^}]+)\}")
EDGE_SPACE_LEFT_RE = re.compile(r"(?:\\qquad|\\quad|\\[,;: ]|\s)+$")
EDGE_SPACE_RIGHT_RE = re.compile(r"^(?:\\qquad|\\quad|\\[,;: ]|\s)+")


def _formula_parts(m):
    if m.group(1) is not None:
        return "$$", m.group(1), "$$", True
    if m.group(2) is not None:
        return "\\[", m.group(2), "\\]", True
    if m.group(3) is not None:
        return "\\(", m.group(3), "\\)", False
    return "$", m.group(4), "$", False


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


def normalize_macros(formula: str) -> tuple[str, int]:
    """Rewrite common LLM macros that trigger MathType red error text."""
    total = 0
    out, n1 = _BM_CMD_RE.subn(r"\\mathbf", formula)
    total += n1
    out, n2 = _OPERATORNAME_RE.subn(r"\\mathrm{", out)
    total += n2
    return out, total


def normalize_unicode_math(formula: str) -> tuple[str, int]:
    """Replace Unicode math/unit symbols inside a formula (outside ``\\text{}``)."""
    total = 0
    chunks = _TEXT_SPAN_RE.split(formula)
    for idx in range(0, len(chunks), 2):
        seg = chunks[idx]
        if not _UNICODE_MATH_RE.search(seg):
            continue
        out_parts: list[str] = []
        last = 0
        for m in _UNICODE_MATH_RE.finditer(seg):
            out_parts.append(seg[last:m.start()])
            repl = _UNICODE_MATH_MAP[m.group(0)]
            nxt = seg[m.end():m.end() + 1]
            if nxt and nxt.isascii() and nxt.isalpha() and _ENDS_CTRL_WORD_RE.search(repl):
                repl = repl + " "
            out_parts.append(repl)
            total += 1
            last = m.end()
        out_parts.append(seg[last:])
        chunks[idx] = "".join(out_parts)
    return "".join(chunks), total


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
        math_open = "$" if (display or open_ == "\\(") else open_
        math_close = "$" if (display or close == "\\)") else close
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


def _has_eq_object(p) -> bool:
    return has_mathtype_object(p) or has_direct_omath(p)


def _strip_latex_comment(line: str) -> str:
    return _LINE_COMMENT_RE.sub("", line).strip()


def _merge_multiline_bare_envs(body, style_meta: dict | None = None) -> int:
    """Merge bare display environments split across consecutive paragraphs.

    When multi-line LaTeX (e.g. ``\\begin{align}`` ... ``\\end{align}``) is
    pasted into Word with Enter between lines, each line becomes a separate
    ``<w:p>``.  Joining them into one paragraph lets ``_wrap_bare_envs`` wrap
    and degrade the environment cleanly while stripping unescaped ``%`` line
    comments and keeping any trailing ``(n)`` number on the closing paragraph.
    """
    if body is None:
        return 0
    merged = 0
    children = list(body)
    i = 0
    while i < len(children):
        p = children[i]
        if p.tag != f"{{{W}}}p" or _has_eq_object(p) or is_code_paragraph(p, style_meta):
            i += 1
            continue
        text0 = para_w_text(p)
        if "$" in text0 or "\\[" in text0 or "\\(" in text0:
            i += 1
            continue
        om = BARE_OPEN_RE.match(text0.strip())
        if not om:
            i += 1
            continue
        env_name = om.group(1)
        end_tok = f"\\end{{{env_name}}}"
        if end_tok in text0:
            i += 1
            continue

        # Look ahead for matching \end{env_name} across up to 30 consecutive paragraphs
        close_idx = None
        for j in range(i + 1, min(len(children), i + 31)):
            pj = children[j]
            if pj.tag != f"{{{W}}}p" or _has_eq_object(pj) or is_code_paragraph(pj, style_meta):
                break
            tj = para_w_text(pj)
            if "$" in tj or "\\[" in tj or "\\(" in tj:
                break
            if end_tok in tj:
                close_idx = j
                break
        if close_idx is None:
            i += 1
            continue

        open_line = _strip_latex_comment(para_w_text(children[i]))
        formula_lines = [
            ln for ln in (_strip_latex_comment(para_w_text(children[k])) for k in range(i + 1, close_idx))
            if ln
        ]
        close_text = para_w_text(children[close_idx])
        end_pos = close_text.find(end_tok) + len(end_tok)
        close_head = _strip_latex_comment(close_text[:end_pos])
        close_tail = close_text[end_pos:].strip()
        # Word stores each pasted line as its own paragraph; restore the
        # LaTeX line breaks that the Enter key replaced.
        joined: list[str] = []
        for idx, part in enumerate(formula_lines):
            joined.append(part)
            if idx < len(formula_lines) - 1 and not part.rstrip().endswith(r"\\"):
                joined.append(r"\\")
        combined = " ".join(
            part for part in (open_line, *joined, close_head) if part
        )

        # Put combined LaTeX into paragraph i's first w:t, clear rest, keep tail
        t_nodes = list(p.iter(f"{{{W}}}t"))
        if not t_nodes:
            i += 1
            continue
        t_nodes[0].text = combined
        t_nodes[0].set(XML_SPACE, "preserve")
        for extra_t in t_nodes[1:]:
            extra_t.text = ""
        if close_tail:
            tail_r = etree.SubElement(p, f"{{{W}}}r")
            etree.SubElement(tail_r, f"{{{W}}}tab")
            tail_t = etree.SubElement(tail_r, f"{{{W}}}t")
            tail_t.set(XML_SPACE, "preserve")
            tail_t.text = close_tail

        for k in range(close_idx, i, -1):
            body.remove(children[k])
        merged += 1
        children = list(body)
        i += 1
    return merged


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
    style_meta = collect_style_metadata(items)
    root = etree.fromstring(items["word/document.xml"])

    counts: dict[str, int] = {}
    cjk_moved = mid_replaced = cjk_skipped_in_env = cjk_only_formula = 0
    bare_env_wrapped = paren_inline_normalized = 0
    unicode_normalized = macros_normalized = code_paragraphs_skipped = 0
    unsupported: list[dict] = []
    warnings: list[str] = []

    multiline_bare_env_merged = _merge_multiline_bare_envs(
        root.find(f"{{{W}}}body"), style_meta
    )

    for p in root.iter(f"{{{W}}}p"):
        if in_mc_fallback(p):
            continue
        if is_code_paragraph(p, style_meta):
            code_paragraphs_skipped += 1
            continue

        delim_counts = _normalize_delimiters_in_para(p)
        for k, v in delim_counts.items():
            counts[k] = counts.get(k, 0) + v

        text = para_w_text(p)
        if r"\begin{" in text:
            wrapped = _wrap_bare_envs(p, text)
            if wrapped:
                bare_env_wrapped += wrapped
                text = para_w_text(p)
        if "$" not in text and "\\[" not in text and "\\(" not in text:
            continue

        matches = list(FORMULA_RE.finditer(text))
        for m in reversed(matches):
            raw_formula = m.group(0)
            is_display = m.group(1) is not None or m.group(2) is not None
            is_paren_inline = m.group(3) is not None
            if not is_display and not is_paren_inline and is_likely_currency(m.group(4) or ""):
                continue

            if is_paren_inline:
                inner_trimmed = (m.group(3) or "").strip()
                if not inner_trimmed:
                    continue
                updated = f"${inner_trimmed}$"
                paren_inline_normalized += 1
                counts[r"\(...\)"] = counts.get(r"\(...\)", 0) + 1
            else:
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

            updated, n_mac = normalize_macros(updated)
            macros_normalized += n_mac

            updated, n_uni = normalize_unicode_math(updated)
            unicode_normalized += n_uni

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

    if multiline_bare_env_merged:
        warnings.append(
            f"{multiline_bare_env_merged} multi-paragraph bare LaTeX environment(s) "
            "merged before wrapping"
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
        "multiline_bare_env_merged": multiline_bare_env_merged,
        "bare_env_wrapped": bare_env_wrapped,
        "paren_inline_normalized": paren_inline_normalized,
        "unicode_normalized": unicode_normalized,
        "macros_normalized": macros_normalized,
        "mid_normalized": mid_replaced,
        "code_paragraphs_skipped": code_paragraphs_skipped,
        "unsupported_latex": unsupported,
        "warnings": warnings,
        "total": (
            sum(counts.values())
            + cjk_moved
            + mid_replaced
            + bare_env_wrapped
            + multiline_bare_env_merged
            + unicode_normalized
            + macros_normalized
        ),
    }


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("docx")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()
    print(json.dumps(sanitize(args.docx), ensure_ascii=False))


if __name__ == "__main__":
    main()
