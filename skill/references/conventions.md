# Equation conventions

## Recognized input

- `$...$` and `\(...\)` inline LaTeX text (currency prose such as `$100 to $200`, escaped `\$`, and code-styled paragraphs like `SourceCode` are ignored).
- `$$...$$` display LaTeX text.
- `\[...\]` display LaTeX text.
- Bare display environments (`align`, `aligned`, `gather`, `split`, `multline`, `eqnarray`, `flalign`, `equation`, `displaymath`, `subequations` and `*` variants), including multi-paragraph pasted blocks — merged (`%` comments stripped, `\\` restored) and wrapped as `$$...$$` by `sanitize_latex`.
- Word built-in equations (OMML) — converted with `omml2tex` (or automatically by `docx2mt convert`).
- Existing MathType objects (`Equation.DSMT4`) — skipped (not touched).

## TeX subset

Supported by MathType TeXToggle:
- Fractions, roots, sub/superscripts, `\sum`/`\int`/`\prod` with limits, `\left...\right`, norms.
- Matrices (`matrix`, `bmatrix`, `pmatrix`, `vmatrix`), `cases`, `array`.
- Accents & stacking (`\hat`, `\bar`, `\vec`, `\dot`, `\ddot`, `\overset`, `\underset`, `\substack`).
- Font commands (`\mathbf`, `\mathcal`, `\mathrm`, `\boldsymbol`), `\mid` (normalized to `|`).

Automatically degraded by `sanitize_latex`:
- `aligned` / `split` / `align` / `flalign` (and `*` variants) → `\begin{array}{rcl}` with relation operators (`=`, `\le`, `\ge`, etc.) split into their own column so operators align vertically in both MathType 7 and offline mode; `eqnarray` → `array{rcl}`, `gather` → `array{c}`, `multline` → `array{l}`; `equation` / `displaymath` / `subequations` wrappers unwrapped.
- `\(...\)` → `$...$`, `\bm{}` → `\mathbf{}`, `\operatorname[*]{}` → `\mathrm{}`, and common Unicode math/unit symbols (`℃`, `°`, `≤`, `×`, Greek letters) outside `\text{}` → standard LaTeX.
- `\label{...}`, `\nonumber`, `\notag` → stripped.
- Top-level `\text{中文}` → moved out of formulas in original reading order; nested CJK (subscripts like `P_{\text{总}}`, fractions, `cases` conditions) is preserved intact (`cjk_nested_preserved`) and routed automatically in Word mode via `--nested-cjk offline` (zero mojibake; `--nested-cjk omml|mathtype` optional).

Unsupported (flagged by `sanitize_latex` `unsupported_latex` and caught by `validate` `red_error_objects`):
- `\ce{}` (`mhchem`), `\SI{}` / `\si{}` / `\num{}` (`siunitx`), `\newcommand`, `\def`, `\tag{}`, `alignat`.
- `\!` negative spacing or literal `$` inside an equation.
- Table-cell formulas: in Word mode, `docx2mt convert` defaults to `--table-mode transplant` (renders via real MathType in a temporary donor document and transplants OLE + WMF previews back into table cells, falling back to `offline.py` only for leftovers).

## Workflow commands

- Environment check: `docx2mt doctor --json`
- Read-only preflight: `docx2mt convert in.docx --dry-run --json`
- One-command pipeline: `docx2mt convert in.docx -o out.docx [--chapters [--number-style dash|dot] [--auto-number]] [--table-mode transplant|offline] [--offline] [--pdf out.pdf]`

## Numbering

- Default: keep whatever numbering the document already has (text like `(1)` or Word fields). `convert.ps1` does not renumber.
- `--renumber-chapter N` / `-RenumberChapter N`: display equations get fresh MathType fields (`MACROBUTTON MTPlaceRef` + `SEQ MTEqn`); inline formulas and embedded images get none; `postprocess N` rewrites `(1.1)` → `(N-1)`.
- `--chapters` / `renumber_chapters`: TOC-safe idempotent chapter/appendix numbering (`(2-1)`, `(2.1)`, `(A-1)`) using `word/styles.xml` `outlineLvl=0` and Chinese/English chapter/appendix headings, with optional `--auto-number` and body/table range-reference sync (`式 (1)-(3)`, `方程 (2)`, `Eqs. (1) and (2)`).
- `--strip-numbering` / `-StripNumbering`: removes display equation numbers (ignores embedded images).
- `--chapters`, `--renumber-chapter`, and `--strip-numbering` are mutually exclusive; `--auto-number` requires `--chapters`.

## Formatting & Validation

- Display equations: centered via per-section dynamic tab stops (`<w:sectPr>` page width, margins, and columns), numbers right-aligned.
- Line spacing: `fix_numbering` relaxes `w:lineRule="exact"` → `"atLeast"` on equation paragraphs (including inherited `styles.xml` fixed spacing) unless `--keep-line-spacing` is set.
- Validation (`validate.py`) checks object count, OMML/LaTeX residue, WMF/EMF/PNG red-error previews (`red_error_objects`), numbering sequence (dash/dot/appendix), exact line spacing (`exact_spacing_equations`), cross-reference bookmarks (`cross_references`), and non-body leftovers (`textbox_equations`, `header_footer_equations`, `notes_equations`).
