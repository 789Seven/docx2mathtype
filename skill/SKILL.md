---
name: docx2mathtype
description: Convert equations inside an existing Word document into real MathType objects — Word built-in equations (OMML) or LaTeX text ($...$, $$...$$, \[...\]) — with optional chapter-based numbering such as (3-1). Use when a .docx contains equations that must become MathType (theses, journal or technical-report submissions), when AI-generated docx equations are Word's built-in OMML or plain LaTeX text, or when an existing Word document must be migrated to MathType without rewriting it in Markdown.
---

# docx2mathtype workflow

Operate on an existing .docx. Do not rebuild the document from Markdown.

## Preconditions

1. Word path: Windows + Microsoft Word + MathType 7 (Word add-in providing
   `MTCommand_TeXToggle` / `MTCommand_InsertEqnNum`).
2. Offline path: Python ≥ 3.12 with `lxml`, `latex2mathml`, `omml-converter`
   (installed by `pip install -e .`); includes pure-Python OMML↔MathML fallback
   so no Office/MathType is required. Install `pip install -e ".[examples]"`
   only when regenerating `examples/`.
3. No Word window is open before any step that starts Word
   (`Get-Process WINWORD` must be empty).

## Quick unified CLI

```bash
docx2mt doctor --json
docx2mt convert in.docx --dry-run --json
docx2mt convert in.docx -o out.docx [--chapters [--number-style dash|dot] [--auto-number] [--link-refs]] [--eqp style.eqp] [--font-size 12] [--table-mode transplant|offline] [--nested-cjk offline|omml|mathtype] [--offline] [--pdf out.pdf]
```

Run `docx2mt doctor --json` first to verify Word/offline readiness, and
`--dry-run` for a read-only formula & risk inventory before modifying anything.
`--chapters`, `--renumber-chapter`, and `--strip-numbering` are mutually
exclusive; `--offline` does not support `--renumber-chapter`,
`--strip-numbering`, or `--resume`. Individual steps are below for
fine-grained control.

## Steps

### 0. Pre-sanitize unsupported LaTeX (recommended)

```bash
python -m docx2mathtype.sanitize_latex stage1.docx --json
```

Rewrites `aligned` / `split` / `align` / `flalign` / `eqnarray` (and `*`
variants) to 3-column aligned `\begin{array}{rcl}` (keeping `=`/`\le`/`\ge`
vertically aligned), `gather` → `array{c}`, `multline` → `array{l}`, unwraps
`equation` / `displaymath` / `subequations`, normalizes `\(...\)` inline math
to `$...$`, rewrites `\bm{}` → `\mathbf{}`, `\operatorname[*]{}` → `\mathrm{}`,
and Unicode math/unit symbols (`℃`, `°`, `≤`, `×`, Greek letters) outside
`\text{}`, strips `\label{...}` / `\nonumber` / `\notag` and `%` comments in
merged multi-paragraph bare environments, wraps bare display environments
(`bare_env_wrapped` / `multiline_bare_env_merged`), moves top-level Chinese
`\text{中文}` out in reading order while preserving nested CJK (`P_{\text{总}}`,
fractions, `cases`) intact (`cjk_nested_preserved`, auto-routed in Word mode via
`--nested-cjk offline` to prevent TeXToggle mojibake), skips code-styled
paragraphs (`code_paragraphs_skipped`), normalizes full-width `＄`, replaces
`\mid` with `|`, and flags unsupported macros in `unsupported_latex`.

### 1. Inspect the input

- Word built-in equations (`m:oMath`) → step 2 first; this is the most common
  case for Word- or AI-generated documents.
- LaTeX text formulas (`$...$`, `$$...$$`, `\[...\]`) → go to step 3.
- Already-MathType objects → they are skipped automatically.

### 2. OMML → LaTeX text (only if the document has Word equations)

```bash
python -m docx2mathtype.omml2tex in.docx stage1.docx
```

Expected JSON: `omml_total` = converted + failed; `failed` should be 0.
If some fail, the equation stays as OMML; report them and let the user
decide (they can convert those manually in Word → MathType → Convert Equations).

### 3. LaTeX text → MathType (Word + MathType)

```powershell
powershell -ExecutionPolicy Bypass -File src\docx2mathtype\convert.ps1 `
  -InputPath stage1.docx -OutputPath out.docx
```

Expected: `{"ok":true, "converted":N, "failed":0}`. The script:
- refuses to run if Word is already open;
- converts `$$...$$` / `\[...\]` first, then `$...$`;
- retries a failed inline formula wrapped in braces (`${tex}$`, fixing plain ASCII identifiers like `$ij$` or `$RPVS$`), then once as a display equation;
- kills only the Word instance it started.

Long documents: `-ChunkSize 50` saves a snapshot every 50 paragraphs; if the
run is interrupted, rerun with `-Resume` (progress files are
`<OutputPath>.progress.docx/.json`).

### 3b. Fallback for failed formulas (optional)

```bash
python -m docx2mathtype.fallback_omml out.docx --json
```

If `failed > 0`, leftover `$...$` / `\[...\]` fragments are replaced with
Word's native OMML equations (degraded but readable). Check with
`validate --allow-omath` afterwards.

### 3c. Offline mode (no Word, no MathType)
```bash
python -m docx2mathtype.offline in.docx
python -m docx2mathtype.validate in.docx --json
```

Pure Python: LaTeX text → OMML → genuine `Equation.DSMT4` MathType OLE (`omml-converter` enhanced with `TF_TEXT_FE` CJK encoding, centered `tmSUM`/`tmPROD` limits, fixed `tmSUP` slot order, and configurable `--font-size`, default 12 pt). Table-cell formulas are converted too. In Word mode when `MT6.dll` is installed, offline/CJK equations are automatically upgraded with crisp Songti vector WMF previews matching `--eqp` / `--font-size`.

### 4a. Keep original numbering (default)

```bash
python -m docx2mathtype.fix_numbering out.docx --json
```

Merges number paragraphs that MathType pushed after display equations
(`(1)`, `(2)`) back into the equation paragraph, removes stray dots, and
rebuilds a right-aligned number tab (`tabs_added`) when the tab was lost.
Paragraphs that still hold OMML are never merged (they are not number-only
paragraphs) — this guards against three equations collapsing into one line.

### 4b. Single-chapter renumbering (optional)

```powershell
powershell -ExecutionPolicy Bypass -File src\docx2mathtype\convert.ps1 `
  -InputPath stage1.docx -OutputPath out.docx -RenumberChapter 3
python -m docx2mathtype.postprocess out.docx 3 --json
```

Renumbers display equations only; inline formulas keep no number.
`postprocess` turns MathType's `(1.1)` into `(3-1)`.

### 4c. Strip numbering (optional)

```powershell
powershell -ExecutionPolicy Bypass -File src\docx2mathtype\convert.ps1 `
  -InputPath stage1.docx -OutputPath out.docx -StripNumbering
```

Removes trailing number text from display-equation paragraphs (including
number paragraphs pushed out by MathType) without adding new numbers.
Inline formulas are unaffected.

### 4d. Chapter-based numbering (multi-chapter & appendix documents)

```bash
python -m docx2mathtype.renumber_chapters out.docx [--style dash|dot] [--auto-number] --json
```

Scans level-1 headings (including `word/styles.xml` `outlineLvl=0`, `第2章`,
`第二章`, `Chapter 2`, `附录 A` / `Appendix A`) while ignoring TOC controls,
`TOC*` styles, lower headings, and body prose sentences. Supports idempotent
re-numbering after incremental edits, optional `--auto-number` for unnumbered
display equations, and updates single & range references (`式 (1)-(3)`,
`方程 (2)`, `Eqs. (1) and (2)`) across both body paragraphs and table cells.

### 5. Validate

```bash
python -m docx2mathtype.validate out.docx --json
```

Acceptance:
- `ok: true`
- `mathtype_objects > 0` and equals the expected formula count
- `word_omath == 0` (or `--allow-omath` if the user accepts leftovers)
- `latex_markers_left == 0`
- `red_error_objects == 0` (WMF/EMF/PNG red error detection; non-zero fails
  `ok`); `red_colored_objects` are non-fatal warnings; `unchecked_previews`
  counts objects without a preview or PNGs outside 8-bit RGB/RGBA
- `numbers` consecutive when renumbering (field-based numbers)
- `text_numbers` consecutive (continuous `1..N` or per-chapter `2-1, 2-2, …`)
- `cross_references.broken == 0`; broken targets are warnings — refresh fields
  (`Ctrl+A`, `F9`) and reconnect stale references after renumbering

### 6. Visual check

```powershell
powershell -ExecutionPolicy Bypass -File src\docx2mathtype\export_pdf.ps1 `
  -InputPath out.docx -OutputPath out.pdf
```

Confirm: MathType objects render, numbers right-aligned on the same line,
inline formulas on the text baseline, no visible field codes. In the PDF an
OLE object is drawn from MathType's cached metafile — a blank box means a
broken cache, not a missing object. Also check equation size against body
text and that multi-line formulas (matrix/cases) are not clipped.

## Failure handling (short)

- `Word is running` → close all Word windows, retry.
- `RPC_E_CALL_REJECTED` → kill `WINWORD`/`MathType`, delete `~$*.docx`,
  retry.
- `object count mismatch; tex=...` → one formula did not convert; the script
  retried as display; if it still fails, inspect that formula's TeX or convert
  it manually.
- Number moved to the next paragraph → run `fix_numbering`.
- `word_omath > 0` → some OMML remained (omml2tex failed, or the equation
  sits in a table cell). Run the offline path (`docx2mt-offline`) to fill
  table cells; it only touches remaining text/OMML and keeps existing objects.

## Do not

- Do not open Word while `convert.ps1` / `export_pdf.ps1` run.
- Do not expect the Word path to convert table cells (reported as
  `skipped_in_table`); run the offline path afterwards for those.
- Do not edit the intermediate files between steps unless you rerun validation.
