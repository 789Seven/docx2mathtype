# Equation conventions

## Recognized input

- `$...$` inline LaTeX text (currency prose such as `$100 to $200` and escaped `\$` are ignored).
- `$$...$$` display LaTeX text.
- `\[...\]` display LaTeX text.
- Bare display environments (`align`, `aligned`, `gather`, `split`, `multline`, `eqnarray`, `equation`, `displaymath` and `*` variants), including multi-paragraph pasted blocks — merged and wrapped as `$$...$$` by `sanitize_latex`.
- Word built-in equations (OMML) — converted with `omml2tex` (or automatically by `docx2mt convert`).
- Existing MathType objects (`Equation.DSMT4`) — skipped (not touched).

## TeX subset

Supported by MathType TeXToggle:
- Fractions, roots, sub/superscripts, `\sum`/`\int`/`\prod` with limits, `\left...\right`, norms.
- Matrices (`matrix`, `bmatrix`, `pmatrix`, `vmatrix`), `cases`, `array`.
- Accents & stacking (`\hat`, `\bar`, `\vec`, `\dot`, `\ddot`, `\overset`, `\underset`, `\substack`).
- Font commands (`\mathbf`, `\mathcal`, `\mathrm`, `\boldsymbol`), `\mid` (normalized to `|`).

Automatically degraded by `sanitize_latex`:
- `aligned` / `split` / `gather` / `align` / `multline` / `eqnarray` (and `*` variants) → `matrix` (alignment semantics lost); `equation` / `displaymath` wrappers unwrapped.
- `\label{...}`, `\nonumber`, `\notag` → stripped.
- `\text{中文}` → moved out of formulas in original reading order (skipped inside `\begin{...}` environments; CJK-only display formulas emit `cjk_only_formula` warning).

Unsupported (flagged by `sanitize_latex` `unsupported_latex` and caught by `validate` `red_error_objects`):
- `\ce{}` (`mhchem`), `\SI{}` / `\si{}` / `\num{}` (`siunitx`), `\newcommand`, `\def`, `\tag{}`, `alignat`.
- `\!` negative spacing or literal `$` inside an equation.
- Display equations inside table cells — skipped by the Word path; filled automatically by the offline path (`docx2mt convert` runs this unless `--no-tables` is set).

## Workflow commands

- Environment check: `docx2mt doctor --json`
- Read-only preflight: `docx2mt convert in.docx --dry-run --json`
- One-command pipeline: `docx2mt convert in.docx -o out.docx [--chapters] [--offline] [--pdf out.pdf]`

## Numbering

- Default: keep whatever numbering the document already has (text like `(1)` or Word fields). `convert.ps1` does not renumber.
- `--renumber-chapter N` / `-RenumberChapter N`: display equations get fresh MathType fields (`MACROBUTTON MTPlaceRef` + `SEQ MTEqn`); inline formulas get none; `postprocess N` rewrites `(1.1)` → `(N-1)`.
- `--chapters` / `renumber_chapters`: rewrites display text numbers to `(chapter-seq)` using level-1 headings (`2  标题`, `第2章`, `Heading 1`) and updates in-text references (`式 (n)`, `式（n）`, `公式 (n)`, `Eq. (n)`, `Equation (n)`).
- `--strip-numbering` / `-StripNumbering`: removes display equation numbers.
- `--chapters`, `--renumber-chapter`, and `--strip-numbering` are mutually exclusive.

## Formatting & Validation

- Display equations: centered via per-section dynamic tab stops (`<w:sectPr>` page width, margins, and columns), numbers right-aligned.
- Inline equations: stay in running text; tall fractions increase line spacing (normal Word behavior).
- Very wide equations: split them; otherwise the number wraps to the next line.
- Validation (`validate.py`) checks object count, OMML/LaTeX residue, WMF/EMF/PNG red-error previews (`red_error_objects`), numbering sequence, cross-reference bookmarks (`cross_references`), and footnote/endnote leftovers (`notes_equations`).
