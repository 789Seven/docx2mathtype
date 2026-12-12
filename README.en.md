# docx2mathtype

[中文](README.md) | **English**

Batch-convert **Word built-in equations (OMML)** and **LaTeX text formulas** inside an existing `.docx` into genuine **MathType objects** (`Equation.DSMT4`) — in place, without rebuilding layout, tables, or figures.

> **For AI agents:** clone this repository into your agent's skills directory and follow [`skill/SKILL.md`](skill/SKILL.md).
> ```bash
> git clone https://github.com/789Seven/docx2mathtype <your-agent-skills-dir>/docx2mathtype
> ```

![Before and after: raw docx (LaTeX text + three-line table) vs MathType objects + chapter numbers (2-1), table style unchanged](docs/demo-preview.png)

## What it does

- **In-place, dual-input conversion**: handles Word built-in equations (`m:oMath`) and LaTeX text (`$...$`, `\(...\)`, `$$...$$`, `\[...\]`, bare and multi-paragraph environments) while preserving styles, figures, headers/footers, and existing MathType objects; skips code-styled blocks and currency `$`.
- **Two execution paths**:
  - **Word path (Windows + Word + MathType 7)**: full MathType typesetting via `MTCommand_TeXToggle`; table formulas default to donor-document rendering and OLE + WMF preview transplant (`--table-mode transplant`); supports chunked snapshots and `--resume`.
  - **Offline path (pure Python, cross-platform)**: runs on Linux / macOS / CI with no Word, MathType, or Office XSL required, and supports safe incremental re-runs.
- **Automatic LaTeX sanitization**: normalizes `\(...\)`, `\bm` → `\mathbf`, `\operatorname` → `\mathrm`, `\mid` → `|`, inline Unicode math/unit symbols (`℃`/`°`/`≤`/`×`/Greek), and bold+accent order (`\hat{\boldsymbol{\theta}}` → `\boldsymbol{\hat{\theta}}`) so MathType 7 never drops accents; rewrites `aligned`/`align`/`split`/`flalign`/`eqnarray` to 3-column `array{rcl}` (keeping `=`/`\le`/`\ge` vertically aligned) and `gather`/`multline` to `array{c}`/`array{l}`; handles `\text{CJK}` depth-aware (moves inline top-level prose out while keeping display CJK and nested CJK intact); flags unsupported macros upfront.
- **Uniform sizing (`.eqp` / `--font-size`), chapter numbering & cross-references**: format all equations uniformly via `--eqp style.eqp` or `--font-size 12` (using `MT6.dll` in Word mode with vector WMF preview refresh and donor `MTPreferences` inheritance, and MTEF `SIZE` + centered big-op limits in offline mode); run TOC-safe idempotent chapter/appendix numbering (`(2-1)`, `(2.1)`, `(A-1)`, `--auto-number`) with text reference sync plus existing Word `REF`/`GOTOBUTTON` field sync (and optional `--link-refs` to create clickable Word `REF` fields refreshed via Word COM).
- **Layout protection & strict validation**: relaxes `lineRule="exact"` → `atLeast` on equation paragraphs to prevent vertical clipping; routes CJK formulas in Word mode through a non-mojibake `Equation.DSMT4` OLE + Songti vector WMF preview path by default (`--nested-cjk offline|omml|mathtype`); checks object counts, WMF/EMF/PNG red error text (`red_error_objects`), font-aware WMF CJK mojibake (`suspected_mojibake_objects`), broken cross-references, and unconverted equations in text boxes, headers/footers, and footnotes/endnotes.

> **Not for**: image/scanned equations (OCR) or PPTX.

## Installation & requirements

```bash
pip install -e .
```

- **Offline path**: Python ≥ 3.12 (`lxml`, `latex2mathml`, `omml-converter` installed automatically).
- **Word path**: additionally requires Windows + Microsoft Word + MathType 7 (close Word before running; MathType is commercial software and not bundled here).

## Quick start

```powershell
# 0) Check environment (Python, deps, packaged scripts, Office XSL, running Word/MathType)
docx2mt doctor

# 1) Read-only preflight (formulas, detected chapters, tables, textboxes, footnotes, exact spacing)
docx2mt convert in.docx --dry-run

# 2) Standard Word + MathType pipeline (OMML, sanitize, table OLE transplant, numbering/spacing fix, validate)
docx2mt convert in.docx -o out.docx

# 3) Complex report: dot chapter/appendix numbering + auto-number + 12pt uniform sizing + clickable REF fields + PDF
docx2mt convert in.docx -o out.docx --chapters --number-style dot --auto-number --font-size 12 --link-refs --pdf out.pdf

# 4) Cross-platform pure-Python offline mode (Linux / macOS / CI, supports --font-size)
docx2mt convert in.docx -o out.docx --offline --chapters --font-size 12

# 5) Resume an interrupted long document (snapshots every 50 paragraphs by default)
docx2mt convert in.docx -o out.docx --chunk-size 50 --resume
```

> Flag notes: `--chapters`, `--renumber-chapter N`, and `--strip-numbering` are mutually exclusive; `--auto-number` and `--link-refs` require `--chapters`; pass `--eqp style.eqp` or `--font-size 10.5` for uniform equation styling; use `--table-mode offline` to bypass Word donor transplant; pass `--keep-line-spacing` to preserve `lineRule="exact"`.

<details>
<summary>Step-by-step subcommands (for fine-grained control)</summary>

Every stage can be invoked individually via `docx2mt <subcommand>` or `python -m docx2mathtype.<module>`:
`omml` (OMML→LaTeX) → `sanitize` → `convert.ps1` / `offline` → `fix-numbering` (merge numbers, tabs, line spacing) → `renumber-chapters` / `postprocess` → `validate` → `export_pdf.ps1`. See [`skill/SKILL.md`](skill/SKILL.md).

</details>

## Paths & formula compatibility

| Path | Requires | Table formulas | Output quality & previews |
|---|---|---|---|
| **Word path** (default) | Windows + Word + MathType 7 | Real MathType donor transplant (`transplant`, inherits doc prefs), offline fallback for leftovers | Full typesetting + vector WMF previews + `--eqp`/`--font-size` formatting |
| **Offline path** (`--offline`) | Pure Python (≥ 3.12) | Direct pure-Python conversion | Genuine `Equation.DSMT4` CLSID, centered big-op limits, configurable `--font-size` (default 12 pt), `mc:Fallback` kept |

| Feature | Status | Notes |
|---|---|---|
| Core math, matrices, `cases`, `array`, accents, `\mathbf`/`\mathcal`/`\mathrm` | ✅ Supported | Rewrites `\hat{\boldsymbol{\theta}}` → `\boldsymbol{\hat{\theta}}` so MathType 7 preserves accents; offline mode emits centered `\sum`/`\prod` limits |
| `\(...\)`, Unicode (`℃`/`°`/`≤`/`×`/Greek), `\bm`, `\operatorname`, `\mid` | ✅ Auto-normalized | Handled by `sanitize_latex`; skips code styles and currency `$` |
| `aligned`/`split`/`gather`/`align`/`multline`/`eqnarray`/`flalign`, `subequations` | ✅ Auto-aligned | Splits relation operators into 3-col `array{rcl}` for vertical `=`/`\le` alignment (`gather`→`array{c}`, `multline`→`array{l}`); wraps bare & multi-paragraph blocks with `\\` restored |
| CJK `\text{}`, `\label`/`\nonumber`/`\notag` | ✅ Depth-aware | Moves inline top-level CJK out in reading order; preserves display CJK (`$$\text{效率}=\dots$$`) and nested CJK (`P_{\text{总}}`, fractions, `cases`) with zero-mojibake Songti WMF previews via `MT6.dll`; strips non-visual tags |
| `\ce{}`, `\SI{}`, `\newcommand`, `\def`, `\tag{}`, `alignat` | ❌ Unsupported | Flagged in preflight `unsupported_latex`; MathType red text caught by `red_error_objects` |

## Demo

`examples/coursework.docx` is a 6-chapter control-theory report with 2 figures, 2 three-line tables, and 67 equations (17 numbered displays + 38 inline + 12 table formulas):

| Output | Contents | Validation |
|---|---|---|
| `examples/coursework-out.docx` / `.pdf` | Continuous numbers `(1)`–`(17)` | 67 objects, `red_error_objects: 0`, `validate ok` |
| `examples/coursework-ch.docx` / `.pdf` | Chapter numbers `(2-1)`–`(5-1)` + 5 synced references | 67 objects, sequential per chapter, `validate ok` |

## Limitations & comparison

- **Limitations**: Word path is Windows-only and single-instance (Word must be closed); `aligned` rewritten to `array{rcl}` aligns relation operators vertically while MathType TeXToggle centers left/right columns; equations inside text boxes, headers/footers, and footnotes/endnotes are reported as warnings rather than auto-converted; pure offline mode (without `MT6.dll`) does not generate static WMF previews (`mc:Fallback` displays in Word).
- **How it compares**: unlike MathType's GUI *Convert Equations* (manual, stalls on long docs), this tool is batchable, resumable, and validated; unlike Pandoc Markdown toolchains, it edits existing `.docx` files in place; unlike the same-named `markpolyak/docx-mathtype` (Equation 3.0 via LibreOffice/XeLaTeX), this project emits `Equation.DSMT4` (MathType 7) with both a Word path and a pure-Python offline path.

## Docs & license

- Agent workflow & references: [`skill/SKILL.md`](skill/SKILL.md) · [`skill/references/conventions.md`](skill/references/conventions.md) · [`skill/references/troubleshooting.md`](skill/references/troubleshooting.md)
- Release history: [`CHANGELOG.md`](CHANGELOG.md) · License: MIT
