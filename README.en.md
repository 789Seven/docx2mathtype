# docx2mathtype

[中文](README.md) | **English**

> **For AI agents:** install this repository into your skills directory, then read `skill/SKILL.md` and follow it.
>
> ```bash
> git clone https://github.com/789Seven/docx2mathtype \
>   ~/.config/opencode/skills/docx2mathtype
> ```
>
> Adjust the target path for Claude Code, Codex, or other agents. The skill takes an existing Word document as input; it never rebuilds the document from Markdown.

`docx2mathtype` batch-converts **equations inside an existing Word document** into genuine **MathType objects** (`Equation.DSMT4`). It accepts two common inputs:

- **Word built-in equations (OMML)**: `m:oMath` written by Word's equation editor, Office scripts, or AI generators — the most common format that must be migrated before submission;
- **LaTeX text**: `$...$`, `$$...$$`, `\[...\]`, common in Markdown- or AI-generated docx.

It is built for academic writers who must unify equation formatting before submission, and for engineering pipelines that need to handle table-cell formulas in CI or Linux environments without Word or MathType.

![Before and after: raw docx (LaTeX text + three-line table) vs MathType objects + chapter numbers (2-1), table style unchanged](docs/demo-preview.png)

## When to use it

- **Unify equation format before submission**: the paper still contains Word built-in equations (OMML) or `$...$` text, but the journal requires MathType objects.
- **Migrate an existing Word document**: replace formulas in place without rebuilding chapters, figures, headers, or footers.
- **Process long documents**: hundreds of equations, chunked snapshots, resume after an interruption.
- **Work without Word/MathType**: use the offline path on a Linux server or CI, including table-cell formulas.
- **Align numbering and references**: keep the original numbers, renumber by chapter `(2-1)`, or strip numbering, while updating in-text `式 (n)` references.

**Not for**: image or scanned formulas (OCR), PPTX (DOCX only), or workflows that require MathType-native cross-reference fields (this project syncs textual references).

## Pain points

1. **AI/Word-generated equations are not MathType**
   Word's equation editor (and many AI generators) writes OMML (`m:oMath`); LaTeX pipelines write `$...$` text. Neither is a MathType object in a submission system.

2. **OMML and MathType do not interoperate**
   Word built-in equations cannot become MathType directly; MathType's *Convert Equations* misses or misplaces formulas in complex documents, and table cells often fail.

3. **Manual conversion collapses on long documents**
   Word freezes after a few dozen formulas; an interrupted run starts over; MathType pushes numbers into the next paragraph and in-text references like `式 (3)` no longer match.

4. **Edge cases keep biting**
   Formulas in table cells, `\text{中文}` turning into mojibake, `aligned` failing, `\mid` producing an unbalanced space, and wide formulas pushing their numbers to the next line.

5. **No Word/MathType environment**
   CI, Linux servers, and machines without MathType cannot even open the document to convert manually.

`docx2mathtype` turns this into a repeatable command-line pipeline: **input is a Word document, formulas are replaced in place, layout is preserved**.

## How it works

Two conversion paths share the same numbering and validation tools:

| Path | Requires | Scope | Quality |
|---|---|---|---|
| Word path `convert.ps1` | Windows + Word + MathType 7 | Body formulas (display + inline) | Fully typeset, recommended |
| Offline path `offline.py` | Pure Python | No Word/MathType environments; **table cells** | Correct structure, fixed 10 pt |

```
input .docx
 ├─ OMML (Word equations) ──► omml2tex.py ──► LaTeX text
 ├─ LaTeX text ─────────────┐
 │                          ▼
 │                sanitize_latex.py (aligned→matrix, move CJK out, \mid→|)
 │                          ▼
 │                convert.ps1 (Word + MathType TeXToggle, in place)
 │                          ▼
 │                offline.py (optional: fill table cells, leaves existing objects alone)
 │                          ▼
 │                fix_numbering.py (merge split numbers + rebuild right-aligned tab)
 │                          ▼
 │                renumber_chapters.py (optional: chapter numbers + reference sync)
 │                          ▼
 └──────────────► validate.py (objects / OMML / LaTeX residue / numbering)
                            ▼
                  export_pdf.ps1 (visual inspection)
```

## Features

- **Input is .docx**: no Markdown, no rebuilding pages, fonts, figures, headers, or footers.
- **Formula sources**: Word built-in equations (OMML), LaTeX text (`$...$`, `$$...$$`, `\[...\]`), or a mix; OMML is rewritten via `omml2tex` into LaTeX text before the shared pipeline.
- **Inline + display**: inline formulas stay on the baseline; displays are centered with right-aligned numbers.
- **Table cells**: skipped by the Word path, filled by the offline path (12 formulas in the demo).
- **Numbering**:
  - keep the original numbers (default);
  - single-chapter renumbering `(3-1)` (`-RenumberChapter 3`);
  - automatic multi-chapter numbering `(2-1)`, `(3-1)`, … (`renumber_chapters`, updates `式 (n)` references);
  - strip numbering (`-StripNumbering`).
- **Long documents**: snapshot every 50 paragraphs; resume with `-Resume`.
- **Validation**: `validate` counts objects by ProgID, checks OMML/LaTeX residue, and verifies numbering (continuous or per chapter).
- **PDF inspection**: `export_pdf.ps1` reveals blank boxes, misplaced numbers, and flattened formulas.

## Requirements

- **Word path**: Windows + Microsoft Word + MathType 7 (the Word add-in providing `MTCommand_TeXToggle`).
- **Offline path**: Python ≥ 3.12 with `lxml`, `latex2mathml`, and `omml-converter` (installed by `pip install -e .`). Includes a pure-Python OMML↔MathML fallback so it runs cross-platform on Linux, macOS, and CI without Office XSL stylesheets (Office XSL is still used when present on Windows).
- Optional: `pip install -e ".[examples]"` (`python-docx`) if you want to regenerate demo documents under `examples/`.

> MathType is commercial software. This repository does not include or distribute it.

## Quick start

```bash
pip install -e .
```

### Unified CLI (recommended)

```powershell
# 0) Environment check (Python, dependencies, packaged scripts, Office XSL, running Word/MathType)
docx2mt doctor

# 1) Read-only preflight scan (formulas, detected chapters, tables, textboxes, headers/footers, footnotes, exact spacing)
docx2mt convert in.docx --dry-run

# 2) Standard Word + MathType pipeline (OMML, sanitize, table OLE transplant, numbering & line-spacing fix, validate)
docx2mt convert in.docx -o out.docx

# 3) Multi-chapter numbering (2-1) / (2.1) / appendix (A-1) + auto-number + reference sync + PDF export
docx2mt convert in.docx -o out.docx --chapters --number-style dot --auto-number --pdf out.pdf

# 4) Cross-platform pure-Python offline mode (Linux / macOS / CI)
docx2mt convert in.docx -o out.docx --offline --chapters
```

> Note: `--chapters`, `--renumber-chapter`, and `--strip-numbering` are mutually exclusive; `--auto-number` requires `--chapters`; Word mode uses `--table-mode transplant` by default (use `--table-mode offline` for pure-Python table fill); `--offline` does not support `--renumber-chapter`, `--strip-numbering`, or `--resume`.

Individual subcommands remain available for step-by-step control (or via `docx2mt <subcommand>`).

### A. Standard pipeline (Word + MathType)

```powershell
# 0) Rewrite OMML (Word built-in equations) as LaTeX text; skip only for pure-LaTeX documents
python -m docx2mathtype.omml2tex in.docx stage1.docx

# 0b) Pre-sanitize unsupported LaTeX (aligned → matrix, CJK out, \mid → |)
python -m docx2mathtype.sanitize_latex stage1.docx --json

# 1) Close every Word window, then convert
powershell -ExecutionPolicy Bypass -File src\docx2mathtype\convert.ps1 `
  -InputPath stage1.docx -OutputPath out.docx

# 2) Merge numbers pushed into the next paragraph and rebuild the right-aligned tab
python -m docx2mathtype.fix_numbering out.docx --json

# 2b) Optional fallback for failed formulas (Word native equations)
python -m docx2mathtype.fallback_omml out.docx --json

# 3) Validate
python -m docx2mathtype.validate out.docx --json
```

> Documents produced by Word's equation editor or AI generators usually contain OMML; this step is required, not optional.

### B. Table-cell formulas (offline fill)

The Word path skips tables (MathType raises "value out of range" inside cells). Convert the body first, then fill the tables:

```bash
python -m docx2mathtype.offline out.docx
python -m docx2mathtype.fix_numbering out.docx --json
python -m docx2mathtype.validate out.docx --json
```

`offline` only touches remaining text/OMML formulas and never modifies existing MathType objects.

### C. Multi-chapter numbering (`(2-1)`, `(3-1)`, …)

```bash
python -m docx2mathtype.renumber_chapters out.docx --json
python -m docx2mathtype.validate out.docx --json   # per-chapter text_numbers
```

```json
{"chapters": {"2": 7, "3": 3, "4": 6, "5": 1},
 "numbers": ["2-1", "...", "5-1"], "references_updated": 5}
```

Level-1 headings (`2  System modelling`) define the chapter; in-text `式 (n)` references are updated too. `convert.ps1 -RenumberChapter N` is the single-chapter variant.

### D. Strip numbering

```powershell
powershell -ExecutionPolicy Bypass -File src\docx2mathtype\convert.ps1 `
  -InputPath stage1.docx -OutputPath out.docx -StripNumbering
python -m docx2mathtype.validate out.docx --json   # number_fields = 0
```

### E. Pure offline mode (no Word / MathType)

```bash
python -m docx2mathtype.offline in.docx
python -m docx2mathtype.validate in.docx --json
```

LaTeX text → OMML → MathType OLE (`omml-converter`), ProgID normalized to `Equation.DSMT4`. Fractions, matrices, and cases render correctly; the size is fixed at 10 pt and sum/integral limits may fall to the right of the symbol. Use it for CI or as a degraded output; prefer the Word path for final typesetting.

### F. Chunking and resume

```powershell
powershell -ExecutionPolicy Bypass -File src\docx2mathtype\convert.ps1 `
  -InputPath stage1.docx -OutputPath out.docx -ChunkSize 50
# after an interruption
powershell -ExecutionPolicy Bypass -File src\docx2mathtype\convert.ps1 `
  -InputPath stage1.docx -OutputPath out.docx -Resume
```

## Demo

`examples/coursework.docx` is a realistic course assignment (inverted pendulum + LQR) produced by `examples/make_coursework.py`:

- cover, abstract, 6 chapters, 2 figures, 2 tables, 5 references;
- 17 numbered display formulas + 38 inline formulas + 12 table formulas;
- matrices, cases, integrals, norms, calligraphic letters, scripts, `rank`, `\text{}`.

| File | Contents | Result |
|---|---|---|
| `examples/coursework-out.docx` | continuous numbers `(1)`–`(17)` | 67 MathType objects (55 body + 12 table), `validate ok` |
| `examples/coursework-ch.docx` | chapter numbers `(2-1)`–`(5-1)` | 67 objects, 17 numbers per chapter, 5 references updated |
| `examples/coursework-out.pdf` | 8 pages | numbers right-aligned, captions with figures, tables not split |
| `examples/coursework-ch.pdf` | 8 pages | chapter numbering restarts at `(3-1)` |

`validate` output (chapter version):

```json
{"ok": true, "mathtype_objects": 67, "ole_objects": 67,
 "word_omath": 0, "latex_markers_left": 0, "latex_residue": 0,
 "text_numbers": ["2-1", "2-2", "...", "5-1"]}
```

### Small sample `examples/sample.docx`

- 2 inline LaTeX, 1 display LaTeX, 2 OMML, original numbers `(1)(2)`;
- default: 5 objects, numbers on the same line;
- `-RenumberChapter 3`: `(3-1)(3-2)`, inline formulas unnumbered;
- `-StripNumbering`: 5 objects, zero number fields.

## Formula compatibility matrix

| Formula feature | Word path | Offline path | Notes |
|---|---|---|---|
| Fractions, roots, scripts, sums/integrals, brackets, norms | ✅ | ✅ | Offline path may place some limits on the right |
| Matrices (`matrix` / `bmatrix` / `pmatrix` / `vmatrix`), `cases`, `array` | ✅ | ✅ | — |
| Accents & stacking (`\hat` / `\bar` / `\vec` / `\dot` / `\ddot`, `\overset` / `\underset` / `\substack`) | ✅ | ✅ | — |
| Font commands (`\mathbf` / `\mathcal` / `\mathrm` / `\boldsymbol`) | ✅ | ✅ | — |
| `\mid` conditional bar | ✅ | ✅ | Normalized to `|` by `sanitize_latex` |
| Multi-line environments (`aligned` / `split` / `gather` / `align` / `multline` / `eqnarray` / `flalign`) | ⚠️ | ⚠️ | Rewritten to `matrix`; `subequations` unwrapped; bare & multi-paragraph environments wrapped (`%` comments stripped, `\\` restored) |
| `\(...\)` inline, Unicode symbols (`℃`, `°`, `≤`, Greek), `\bm` / `\operatorname` | ✅ | ✅ | Normalized automatically by `sanitize_latex` (code-styled paragraphs skipped) |
| `\label` / `\nonumber` / `\notag` | ⚠️ | ⚠️ | Stripped before conversion |
| Chinese `\text{}` | ⚠️ | ✅ | Moved out in reading order; skipped inside environments; CJK-only display formulas trigger `cjk_only_formula` warning |
| Table cells | ✅ | ✅ | Word mode defaults to `table_transplant` (renders via real MathType in a donor doc and transplants OLE + WMF previews; leftovers fall back to offline); offline mode uses 10 pt OLE |
| Numbering & layout protection | ✅ | ✅ | Keep / single / multi-chapter `(2-1)`, `(2.1)`, appendix `(A-1)` / `--auto-number` / idempotent re-run / range & table refs; relaxes `lineRule="exact"` → `atLeast` on equation paragraphs; ignores TOC & code blocks |
| Unsupported macros/packages (`\ce{}`, `\SI{}`, `\newcommand`, `\def`, `\tag{}`, `alignat`) | ❌ | ❌ | Flagged by preflight `unsupported_latex`; MathType renders red error text, caught by `red_error_objects` (`ok: false`) |

## Validation and visual check

`validate.py` inspects XML and MathType preview metafiles: object count, OMML residue, LaTeX residue, **WMF/EMF red error text detection (`red_error_objects`)**, numbering, and cross-reference fields. **Visual layout should still be verified in PDF**:

```powershell
powershell -ExecutionPolicy Bypass -File src\docx2mathtype\export_pdf.ps1 `
  -InputPath out.docx -OutputPath out.pdf
python -c "import fitz; d=fitz.open('out.pdf'); d[0].get_pixmap(dpi=140).save('out-p1.png')"
```

Validation report highlights:

- `red_error_objects` / `red_error_details`: scans `.wmf` / `.emf` / `.png` preview images linked to MathType OLE objects for red draws (WMF/EMF decode drawn text and fail `ok: false` when a backslash command such as `\ce{}` or `\SI{}` appears). Verified against real MathType 7 samples: `\ce{H2O}` and `\SI{10}{\metre}` are caught, while a normal fraction is not misreported.
- `red_colored_objects`: WMF/EMF red text without a backslash (possibly intentional `\color{red}`); emits a **warning** only.
- `missing_previews` / `unsupported_previews` (total `unchecked_previews`): separates objects without preview images (such as offline table OLEs) from unsupported preview formats (e.g. palette/16-bit/interlaced PNGs).
- `exact_spacing_equations`: flags equation paragraphs whose effective spacing (direct or inherited from `styles.xml`) is `lineRule="exact"` (clipping risk); `fix_numbering` relaxes these to `atLeast` by default (`--keep-line-spacing` opts out).
- `textbox_equations` / `header_footer_equations` / `notes_equations`: scans text boxes, headers/footers, and footnotes/endnotes for unconverted equations and emits warnings if present.
- `cross_references`: counts `word_ref_fields`, `resolved` / `broken` (`broken_targets`), and `mathtype_refs` / `gotobutton`. Broken references emit warnings; refresh with `Ctrl+A → F9` after conversion.

`sanitize_latex` also reports `paren_inline_normalized`, `unicode_normalized`, `macros_normalized`, `code_paragraphs_skipped`, `cjk_skipped_in_env`, `cjk_only_formula`, `multiline_bare_env_merged`, `bare_env_wrapped`, and `unsupported_latex`.

An OLE object in the PDF is drawn from MathType's cached metafile: a blank box means a broken cache. Check centering, right-aligned numbers, flattened fractions/limits, and equation size against body text.

## Limitations

1. The Word path is Windows-only; Word must not be open during conversion (single instance).
2. The Word path does not convert table cells (MathType raises "value out of range"); use the offline path afterwards.
3. `aligned` is converted to `matrix`; alignment semantics are lost.
4. Offline formulas are fixed at 10 pt; some structures (sum limits) degrade to right-side scripts.
5. OMML → LaTeX is a simplified in-house converter; always run `validate` and inspect the PDF.
6. MathType may split display equations into their own paragraph; use `fix_numbering`. Wide equations can still push numbers to the next line — split or scale them.
7. Existing Word `REF` / MathType reference fields are not rewritten or rebuilt; `validate` reports broken targets. Refresh with `Ctrl+A → F9`, then reconnect stale references manually.

## FAQ

### Do I need MathType installed?

The Word path requires Windows + Word + MathType 7. The offline path needs neither — pure Python is enough.

### Does it work on Linux or macOS?

The offline path is cross-platform (Python ≥ 3.12). The Word path is Windows-only because it drives Word over COM.

### Can it convert formulas inside table cells?

Yes. With `docx2mt convert`, Word mode defaults to `table_transplant` — rendering table formulas via real MathType in a temporary donor document and transplanting genuine OLE objects + WMF previews back into table cells (with automatic `offline.py` fallback for any leftovers). You can also pass `--table-mode offline` or run `offline.py` directly. Existing body MathType objects are untouched.

### Will it break my document layout?

No. Formulas are replaced in place; body text, figures, headers, and footers are untouched. When MathType splits a number into its own paragraph, `fix_numbering` merges it back. `renumber_chapters` rewrites chapter numbers and updates `式 (n)` references.

### How is it different from MathType's built-in Convert Equations?

This tool is built for batch processing existing DOCX files: chunked resume, OMML pre-conversion, table-cell fill, an offline path, and structural validation. No clicking through menus document by document, and no silent stalls on long files.

### Does it support PPTX?

No. The current scope is DOCX; MathType objects and numbering in PPTX follow a different mechanism.

## How it compares

- **MathType's Convert Equations**: GUI-driven, one document at a time, prone to stalls on long files. This tool is batch-oriented, resumable, and validated, and it also handles OMML and table cells.
- **pandoc and Markdown toolchains**: great for generating a new document from Markdown. This tool targets an existing DOCX and replaces formulas in place without touching the layout.
- **The same-named `markpolyak/docx-mathtype`**: it converts OMML into Equation 3.0 (opened by MathType 6.8) and depends on LibreOffice/pandoc/xelatex. This project produces `Equation.DSMT4` (MathType 7), offers a high-quality Word path plus a pure-Python offline path, and covers numbering, references, tables, and validation.

## Design choices

| Approach | Status | Reason |
|---|---|---|
| MathType official *Convert Equations* | not used | manual, unpredictable on long documents |
| Word COM macro `MTCommand_TeXToggle` | ✅ main path | in-place replacement, keeps numbering, best quality |
| Pure-Python OLE injection | ✅ degraded path | works without Word, handles tables |
| In-house OMML → LaTeX | ✅ | avoids depending on Word to convert OMML; covers common structures |
| `latex2mathml` + Office XSL | ✅ offline path | mature library + official XSL, stable |

## Layout

```
src/docx2mathtype/
  omml2tex.py           OMML → LaTeX text
  sanitize_latex.py     aligned→matrix, CJK out, \mid→|, full-width symbols
  convert.ps1           Word COM + MathType: text formulas → MathType objects
  offline.py            offline: LaTeX/OMML → MathType OLE (pure Python)
  fallback_omml.py      failed formulas → Word native equations (fallback)
  fix_numbering.py      merge split numbers + rebuild right-aligned tab
  renumber_chapters.py  chapter numbering (chapter-seq) + reference sync
  postprocess.py        single-chapter (1.1) → (N-1)
  validate.py           objects / OMath / markers / numbering
  export_pdf.ps1        docx → PDF (visual check)
skill/SKILL.md          AI agent workflow
skill/references/       troubleshooting and conventions
examples/               coursework (source/output/PDF), sample, generators
tests/                  pure-Python unit tests
```

## License

MIT.
