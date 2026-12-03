# Equation conventions

## Recognized input

- `$...$` inline LaTeX text.
- `$$...$$` display LaTeX text.
- `\[...\]` display LaTeX text.
- Word built-in equations (OMML) — convert with `omml2tex` first.
- Existing MathType objects — skipped (not touched).

## TeX subset

Supported by MathType TeXToggle: fractions, roots, sub/superscripts,
`\sum`/`\int` with limits, `\left...\right`, `\mathbf`, `\mathcal`, `\mathrm`,
`\boldsymbol`, simple `\begin{matrix}`/`aligned`.

Avoid:
- `\text{中文}` — run `sanitize_latex` first; it moves the CJK text out of the
  formula (MathType mis-encodes CJK inside `\text{}`).
- `\!` negative spacing (may break the toggle parser).
- `$` inside an equation.
- Display equations inside table cells — the Word path skips them; run the
  offline path afterwards to fill the table.

## Numbering

- Default: keep whatever numbering the document already has (text like
  `(3-1)` or Word fields). `convert.ps1` does not renumber.
- `-RenumberChapter N`: display equations get fresh MathType fields; inline
  formulas get none; `postprocess N` rewrites `(1.1)` → `(N-1)`.
- Multi-chapter: `renumber_chapters` rewrites text numbers to `(chapter-seq)`
  and updates `式 (n)` references (no Word needed).
- Number fields are Word fields (`MACROBUTTON MTPlaceRef` + `SEQ MTEqn`);
  update with `Ctrl+A` → `F9`.
- Do not type numbers manually.

## Formatting

- Display equations: their own paragraph, centered (MathType `MTDisplayEquation`).
- Inline equations: stay in the running text; tall fractions increase line
  spacing (Word behaviour, not a bug).
- Very wide equations: split them; otherwise the number wraps to the next line.
