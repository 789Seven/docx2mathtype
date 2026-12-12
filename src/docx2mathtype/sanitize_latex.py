"""Pre-sanitize LaTeX text in a docx before MathType conversion.

Operations:
  * ``aligned`` / ``split`` / ``align`` / ``flalign`` (and ``*`` variants) ->
    ``\\begin{array}{rcl}`` with relation operators (``=``, ``\\le``, ``\\ge``,
    etc.) split into their own aligned column (``x & = & 1``) so operators align
    vertically in both Word MathType 7 and offline mode; ``eqnarray`` ->
    ``array{rcl}``, ``gather`` -> ``array{c}``, ``multline`` -> ``array{l}``;
    ``equation`` / ``displaymath`` / ``subequations`` wrappers are unwrapped;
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
  * top-level ``\\text{中文}`` (outside braces/environments) is moved OUT of the
    formula in original reading order, while nested CJK such as ``P_{\\text{总}}``,
    ``\\frac{\\text{输出}}{\\text{输入}}``, or ``cases`` conditions is preserved
    intact (counted in ``cjk_nested_preserved``) without breaking braces;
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
CJK_CHAR_RE = re.compile(r"[\u4e00-\u9fa5]")
CJK_TEXT_RE = re.compile(r"\\text\{([^}]*[\u4e00-\u9fa5][^}]*)\}")
MID_RE = re.compile(r"\\mid(?![A-Za-z])")
ENV_RE = re.compile(r"\\begin\{([^}]+)\}")
_BEGIN_ENV_AT_RE = re.compile(r"\\begin\{([^}]+)\}")
_END_ENV_AT_RE = re.compile(r"\\end\{([^}]+)\}")
_MULTILINE_BLOCK_RE = re.compile(
    r"\\begin\{(aligned\*?|split|gather\*?|align\*?|multline\*?|eqnarray\*?|flalign\*?)\}"
    r"(.*?)\\end\{\1\}",
    re.S,
)
_RELOP_AFTER_AMP_RE = re.compile(
    r"^\s*(=|\\le(?![A-Za-z])|\\ge(?![A-Za-z])|\\ne(?![A-Za-z])|"
    r"\\approx(?![A-Za-z])|\\equiv(?![A-Za-z])|\\sim(?![A-Za-z])|"
    r"\\simeq(?![A-Za-z])|\\cong(?![A-Za-z])|\\to(?![A-Za-z])|"
    r"\\Rightarrow(?![A-Za-z])|\\Leftrightarrow(?![A-Za-z])|"
    r"\\propto(?![A-Za-z])|\\in(?![A-Za-z])|\\subset(?![A-Za-z])|"
    r"\\subseteq(?![A-Za-z])|<|>)(?!\s*&)"
)
EDGE_SPACE_LEFT_RE = re.compile(r"(?:\\qquad|\\quad|\\[,;: ]|\s)+$")
EDGE_SPACE_RIGHT_RE = re.compile(r"^(?:\\qquad|\\quad|\\[,;: ]|\s)+")


def _top_level_amp_positions(text: str) -> list[int]:
    """Return indices of unescaped ``&`` at brace depth 0 and environment depth 0."""
    positions: list[int] = []
    brace = 0
    env = 0
    i = 0
    n = len(text)
    while i < n:
        ch = text[i]
        if ch == "\\":
            mb = _BEGIN_ENV_AT_RE.match(text, i)
            if mb:
                env += 1
                i = mb.end()
                continue
            me = _END_ENV_AT_RE.match(text, i)
            if me:
                env = max(0, env - 1)
                i = me.end()
                continue
            i += 2
            continue
        if ch == "{":
            brace += 1
        elif ch == "}":
            brace = max(0, brace - 1)
        elif ch == "&" and brace == 0 and env == 0:
            positions.append(i)
        i += 1
    return positions


def _split_top_level_rows(body: str) -> list[str]:
    """Split an environment body on top-level ``\\\\`` row breaks."""
    rows: list[str] = []
    start = 0
    brace = 0
    env = 0
    i = 0
    n = len(body)
    while i < n:
        ch = body[i]
        if ch == "\\":
            if i + 1 < n and body[i + 1] == "\\" and brace == 0 and env == 0:
                rows.append(body[start:i])
                i += 2
                # Skip optional [spacing] after \\
                if i < n and body[i] == "[":
                    end_br = body.find("]", i + 1)
                    if end_br > i:
                        i = end_br + 1
                start = i
                continue
            mb = _BEGIN_ENV_AT_RE.match(body, i)
            if mb:
                env += 1
                i = mb.end()
                continue
            me = _END_ENV_AT_RE.match(body, i)
            if me:
                env = max(0, env - 1)
                i = me.end()
                continue
            i += 2
            continue
        if ch == "{":
            brace += 1
        elif ch == "}":
            brace = max(0, brace - 1)
        i += 1
    rows.append(body[start:])
    return rows


def _rewrite_align_body(body: str) -> tuple[str, str]:
    """Rewrite aligned/align/split body into an ``array`` body + column spec.

    When rows use ``&=`` / ``&\\le`` / etc., split the relation operator into
    its own column (``x & = & 1``) with ``rcl`` alignment so operators line up
    vertically in both MathType 7 TeXToggle and offline MathML/OMML.
    """
    rows = _split_top_level_rows(body)
    has_relop = False
    for row in rows:
        for pos in _top_level_amp_positions(row):
            if _RELOP_AFTER_AMP_RE.match(row[pos + 1:]):
                has_relop = True
                break
        if has_relop:
            break

    new_rows: list[str] = []
    max_cols = 1
    for row in rows:
        if has_relop:
            amps = _top_level_amp_positions(row)
            parts: list[str] = []
            last = 0
            for pos in amps:
                rm = _RELOP_AFTER_AMP_RE.match(row[pos + 1:])
                if rm:
                    lhs = row[last:pos].rstrip()
                    op = rm.group(1)
                    if lhs:
                        parts.append(lhs + " & " + op + " & ")
                    else:
                        parts.append("& " + op + " & ")
                    last = pos + 1 + rm.end()
                    while last < len(row) and row[last] == " ":
                        last += 1
                else:
                    parts.append(row[last:pos + 1])
                    last = pos + 1
            parts.append(row[last:])
            rewritten = "".join(parts)
        else:
            rewritten = row
        cols = 1 + len(_top_level_amp_positions(rewritten))
        max_cols = max(max_cols, cols)
        new_rows.append(rewritten.strip())

    joined = r" \\ ".join(new_rows)
    if has_relop:
        colspec = ("rcl" * ((max_cols + 2) // 3))[:max_cols]
    elif max_cols == 1:
        colspec = "l"
    elif max_cols == 3:
        colspec = "rcl"
    else:
        colspec = ("rl" * ((max_cols + 1) // 2))[:max_cols]
    return joined, colspec


def rewrite_multiline_envs(formula: str) -> tuple[str, dict[str, int]]:
    """Rewrite unsupported AMS multi-line environments into aligned ``array`` blocks."""
    counts: dict[str, int] = {}

    def _repl(m):
        env = m.group(1)
        body = m.group(2)
        base = env.rstrip("*")
        b_tok = f"\\begin{{{env}}}"
        e_tok = f"\\end{{{env}}}"
        counts[b_tok] = counts.get(b_tok, 0) + 1
        counts[e_tok] = counts.get(e_tok, 0) + 1
        if base == "gather":
            return f"\\begin{{array}}{{c}}{body.strip()}\\end{{array}}"
        if base == "multline":
            return f"\\begin{{array}}{{l}}{body.strip()}\\end{{array}}"
        if base == "eqnarray":
            return f"\\begin{{array}}{{rcl}}{body.strip()}\\end{{array}}"
        aligned_body, colspec = _rewrite_align_body(body)
        return f"\\begin{{array}}{{{colspec}}}{aligned_body}\\end{{array}}"

    out = formula
    for _ in range(4):
        nxt, k = _MULTILINE_BLOCK_RE.subn(_repl, out)
        out = nxt
        if not k:
            break
    # Safety fallback for any unmatched orphan begin/end tag
    def _orphan(om):
        tok = om.group(0)
        counts[tok] = counts.get(tok, 0) + 1
        return f"\\{om.group(1)}{{matrix}}"

    out = MULTILINE_ENV_RE.sub(_orphan, out)
    return out, counts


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


_BOLD_ACCENT_RE = re.compile(r"\\(widehat|widetilde|hat|tilde|bar|vec|ddot|dot)\s*\{")
_BOLD_INNER_RE = re.compile(r"^\\(boldsymbol|mathbf|bm)\s*\{")
_SINGLE_SYM_RE = re.compile(r"^(?:\\[A-Za-z]+|[A-Za-z0-9])$")


def _find_matching_brace(s: str, open_idx: int) -> int:
    """Return index of matching ``}`` for ``s[open_idx] == '{'``, or -1."""
    depth = 0
    i = open_idx
    n = len(s)
    while i < n:
        ch = s[i]
        if ch == "\\":
            i += 2
            continue
        if ch == "{":
            depth += 1
        elif ch == "}":
            depth -= 1
            if depth == 0:
                return i
        i += 1
    return -1


def normalize_bold_accents(formula: str) -> tuple[str, int]:
    """Swap ``\\accent{\\boldsymbol{X}}`` -> ``\\boldsymbol{\\accent{X}}`` (and
    ``\\mathbf``) because MathType 7 ``TeXToggle`` silently drops ``\\hat`` /
    ``\\tilde`` (and misplaces ``\\bar``/``\\dot``/``\\vec``) when wrapping
    ``\\boldsymbol`` or ``\\mathbf``."""
    out: list[str] = []
    pos = 0
    total = 0
    n = len(formula)
    while pos < n:
        m = _BOLD_ACCENT_RE.search(formula, pos)
        if not m:
            out.append(formula[pos:])
            break
        open_idx = m.end() - 1
        close_idx = _find_matching_brace(formula, open_idx)
        if close_idx < 0:
            out.append(formula[pos:m.end()])
            pos = m.end()
            continue
        inner = formula[open_idx + 1:close_idx].strip()
        bm = _BOLD_INNER_RE.match(inner)
        if bm:
            inner_open = bm.end() - 1
            inner_close = _find_matching_brace(inner, inner_open)
            if inner_close == len(inner) - 1:
                accent = m.group(1)
                bold_cmd = bm.group(1)
                arg = inner[inner_open + 1:inner_close].strip()
                if accent == "widehat" and _SINGLE_SYM_RE.match(arg):
                    accent = "hat"
                elif accent == "widetilde" and _SINGLE_SYM_RE.match(arg):
                    accent = "tilde"
                out.append(formula[pos:m.start()])
                out.append(rf"\{bold_cmd}{{\{accent}{{{arg}}}}}")
                total += 1
                pos = close_idx + 1
                continue
        out.append(formula[pos:m.end()])
        pos = m.end()
    return "".join(out), total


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


def _find_top_level_cjk_spans(inner: str) -> list[tuple[int, int, str]]:
    """Find ``\\text{中文}`` spans at brace depth 0 and environment depth 0.

    Nested CJK inside subscripts/fractions (``P_{\\text{总}}``,
    ``\\frac{\\text{输出}}{\\text{输入}}``) or environments (``cases``) is
    never returned so braces and environments cannot be broken.
    """
    spans: list[tuple[int, int, str]] = []
    brace = 0
    env = 0
    i = 0
    n = len(inner)
    while i < n:
        ch = inner[i]
        if ch == "\\":
            mb = _BEGIN_ENV_AT_RE.match(inner, i)
            if mb:
                env += 1
                i = mb.end()
                continue
            me = _END_ENV_AT_RE.match(inner, i)
            if me:
                env = max(0, env - 1)
                i = me.end()
                continue
            if brace == 0 and env == 0:
                mc = CJK_TEXT_RE.match(inner, i)
                if mc:
                    spans.append((i, mc.end(), mc.group(1)))
                    i = mc.end()
                    continue
            i += 2
            continue
        if ch == "{":
            brace += 1
        elif ch == "}":
            brace = max(0, brace - 1)
        i += 1
    return spans


def split_cjk_formulas(text: str, *, split_display: bool = False) -> tuple[str, int]:
    """Move top-level ``\\text{中文}`` out of inline formulas in original reading order.

    Display formulas (``$$...$$`` / ``\\[...\\]``) that contain real math
    alongside top-level ``\\text{中文}`` (e.g. ``$$\\text{效率} = P_1/P_2$$``)
    are kept intact by default so they remain centered display equations and
    route through the non-mojibake ``--nested-cjk`` path.  Pass
    ``split_display=True`` to demote them to inline.  CJK-only display formulas
    with no math tokens are still unwrapped to plain text.  Nested CJK inside
    braces (e.g. ``P_{\\text{总}}``, ``\\frac{\\text{输出}}{\\text{输入}}``) or
    environments (e.g. ``cases``) is always preserved intact.
    """
    n = 0

    def repl(m):
        nonlocal n
        open_, inner, close, display = _formula_parts(m)
        if not CJK_TEXT_RE.search(inner):
            return m.group(0)
        spans = _find_top_level_cjk_spans(inner)
        if not spans:
            return m.group(0)

        tokens: list[tuple[str, str]] = []
        pos = 0
        for idx, (s, e, cjk_raw) in enumerate(spans):
            if s > pos:
                frag = _trim_math_fragment(
                    inner[pos:s],
                    trim_left=(idx > 0),
                    trim_right=True,
                )
                if frag:
                    tokens.append(("math", frag))
            cjk = cjk_raw.strip()
            if cjk:
                tokens.append(("cjk", cjk))
            pos = e
        if pos < len(inner):
            frag = _trim_math_fragment(
                inner[pos:],
                trim_left=True,
                trim_right=False,
            )
            if frag:
                tokens.append(("math", frag))

        has_math = any(kind == "math" for kind, _ in tokens)
        if display and not split_display and has_math:
            return m.group(0)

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
        body, _ = rewrite_multiline_envs(inner)
        body = body.strip()
        if replace_para_span(p, m.start(), m.end(), f"$${body}$$"):
            n += 1
    return n


def sanitize(docx: str, *, split_display_cjk: bool = False) -> dict:
    items = read_docx_items(docx)
    style_meta = collect_style_metadata(items)
    root = etree.fromstring(items["word/document.xml"])

    counts: dict[str, int] = {}
    cjk_moved = mid_replaced = cjk_skipped_in_env = cjk_nested_preserved = cjk_display_preserved = cjk_only_formula = 0
    bare_env_wrapped = paren_inline_normalized = 0
    unicode_normalized = macros_normalized = bold_accents_normalized = code_paragraphs_skipped = 0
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

            updated, env_counts = rewrite_multiline_envs(updated)
            for k, v in env_counts.items():
                counts[k] = counts.get(k, 0) + v

            def _strip_repl(sm):
                tok = sm.group(0)
                counts[tok] = counts.get(tok, 0) + 1
                return ""

            updated = EQUATION_WRAPPER_RE.sub(_strip_repl, updated)
            updated = STRIP_CMD_RE.sub(_strip_repl, updated)

            updated, n_mac = normalize_macros(updated)
            macros_normalized += n_mac

            updated, n_ba = normalize_bold_accents(updated)
            bold_accents_normalized += n_ba

            updated, n_uni = normalize_unicode_math(updated)
            unicode_normalized += n_uni

            updated, n_mid = normalize_mid(updated)
            mid_replaced += n_mid

            updated, n_cjk = split_cjk_formulas(updated, split_display=split_display_cjk)
            cjk_moved += n_cjk
            if n_cjk > 0 and is_display and "$" not in updated and "\\[" not in updated:
                cjk_only_formula += 1
                warnings.append(
                    f"display formula became plain text after removing CJK (check orphan number): {updated[:60]}"
                )
            else:
                # Check if CJK remains inside any formula segment (nested or preserved display)
                for fm in FORMULA_RE.finditer(updated):
                    seg_inner = fm.group(1) or fm.group(2) or fm.group(3) or fm.group(4) or ""
                    if CJK_CHAR_RE.search(seg_inner):
                        cjk_nested_preserved += 1
                        if is_display and _find_top_level_cjk_spans(seg_inner):
                            cjk_display_preserved += 1
                        if _has_cjk_inside_env(seg_inner):
                            cjk_skipped_in_env += 1
                        break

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

    if cjk_nested_preserved:
        warnings.append(
            f"{cjk_nested_preserved} formula(s) keep nested CJK (e.g. subscript/fraction/cases); "
            "Word mode automatically routes these through the non-mojibake path (--nested-cjk)"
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
        "cjk_nested_preserved": cjk_nested_preserved,
        "cjk_display_preserved": cjk_display_preserved,
        "cjk_only_formula": cjk_only_formula,
        "multiline_bare_env_merged": multiline_bare_env_merged,
        "bare_env_wrapped": bare_env_wrapped,
        "paren_inline_normalized": paren_inline_normalized,
        "unicode_normalized": unicode_normalized,
        "macros_normalized": macros_normalized,
        "bold_accents_normalized": bold_accents_normalized,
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
            + bold_accents_normalized
        ),
    }


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("docx")
    ap.add_argument("--split-display-cjk", action="store_true",
                    help="demote display formulas with top-level CJK to inline")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()
    print(json.dumps(sanitize(args.docx, split_display_cjk=args.split_display_cjk), ensure_ascii=False))


if __name__ == "__main__":
    main()
