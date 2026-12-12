# Changelog

All notable changes to `docx2mathtype` are documented here.

## [Unreleased]

### Added
- **Uniform equation formatting & preferences (`mt_prefs.py`, `cli.py`, `table_transplant.py`)**:
  - New `--eqp <file.eqp>` and `--font-size <pt>` flags on `docx2mt convert` (plus `--font-size` on `offline.py`) to format all equations uniformly across body, tables, and CJK formulas.
  - Windows `MT6.dll` bridge (`format_docx_equations`) re-formats MathType OLE MTEF binaries, regenerates vector WMF previews (injecting `META_SETWINDOWORG`/`META_SETWINDOWEXT` for Word compatibility), updates `<v:shape>`/`dxaOrig`/`dyaOrig` and `<w:position>` baseline offsets, and writes genuine 4-stream `Equation.DSMT4` CFB binaries (never blocked `Equation.3`).
  - Table-transplant donor `.docx` automatically inherits document-level `docProps/custom.xml` (`MTPreferences`).
- **Display CJK preservation (`sanitize_latex.py`)**: display equations with top-level Chinese nouns (e.g. `$$\text{效率} = \dots$$`) now stay intact centered display equations by default (`cjk_display_preserved`) instead of demoting to inline prose (`--split-display-cjk` opts into legacy demotion); in Word mode they render via `MT6.dll` with crisp 宋体 vector WMF previews and zero mojibake.
- **Native Word `REF` / `GOTOBUTTON` cross-reference sync & `--link-refs` (`renumber_chapters.py`, `fix_numbering.py`, `convert.ps1`, `cli.py`)**:
  - Preserves and tightens existing bookmarks around equation numbers (excluding tabs/objects), automatically updates cached display text of existing `fldSimple`/`fldChar` `REF` and `GOTOBUTTON` fields (`ref_fields_updated`), and runs Word COM field refresh (`convert.ps1 -UpdateFields`, skipping `wdFieldEmbed=58`).
  - New `--link-refs` flag (with `--chapters`) wraps equation numbers in Word bookmarks and converts matched plain-text references into clickable Word `REF` fields.

### Fixed
- **Bold + accent MathType 7 workaround (`sanitize_latex.py`)**: rewrites `\hat{\boldsymbol{\theta}}`, `\widehat{\boldsymbol{\theta}}`, `\tilde{\boldsymbol{x}}`, `\hat{\mathbf{w}}`, `\bar`/`\vec`/`\dot`/`\ddot` wrapping `\boldsymbol`/`\mathbf` into `\boldsymbol{\hat{\theta}}` / `\mathbf{\hat{w}}` (`bold_accents_normalized`) so MathType 7 never drops accents.
- **Enhanced offline OMML fallback & MTEF v5 rendering (`fallback_omml.py`, `offline.py`, `cli.py`)**:
  - **OMML `<mc:Fallback>` rendering**: pre-normalizes `latex2mathml` accents (`\dot`/`\ddot`/`\tilde`/`\vec`) to `accent="true"` with combining Unicode diacritics so Word renders true `<m:acc>` (never floating `<m:limUpp>`), wraps `bmatrix`/`pmatrix`/`vmatrix`/`Bmatrix`/`Vmatrix` in stretchy `<m:d>` fences, keeps multi-letter operators (`\det`, `\lim`, etc.) upright (`<m:sty m:val="p"/>`), uses `display="block"` for display equations (centered `\sum`/`\prod` limits), and stamps explicit `--font-size` (`<w:sz>`) onto `<m:r>`/`<m:ctrlPr>` so Word/LibreOffice visibly respects `--font-size` in offline mode.
  - **MTEF v5 binary encoding (`oleObject*.bin`)**: fixes upstream `omml-converter` ECMA-376 `<m:mr><m:e>` matrix reading (preventing empty `[;;;]` matrices/cases), emits genuine MTEF v5 `MATRIX (0x05)` + expanding fence templates (`tmPAREN`/`tmBRACE`/`tmBRACK`/`tmBAR`/`tmDBAR`), true `EMBELL (0x06)` accents (`emb1DOT`/`emb2DOT`/`embHAT`/`embTILDE`/`embRARROW`/`embOBAR`) + `tmOBAR`/`tmUBAR`, full Windows Symbol 8-bit glyph codes (`xfENC_CHAR_8 = 0x04`, eliminating `♦` missing-glyph diamonds on `−`/`∂`/`≈`/`≤`/`≥`/`×`/`∞`), correct `tmINTEG` `tvINT_1|tvBO_LOWER|tvBO_UPPER` limits, full SMP `\mathcal`/`\mathbb`/Greek decoding, CJK `TF_TEXT_FE=12`, fixed `tmSUP` slot order + `FULL` size reset, proportional `<v:shape>` dimensions (replacing hardcoded `72pt×36pt`), and genuine `Equation.DSMT4` CLSID.
- **OMML → LaTeX Microsoft `OMML2MML.XSL` bug workarounds (`omml2tex.py`)**:
  - Pre-convert `<m:sty m:val="b"|"bi"/>` and `<m:scr>` runs to true Unicode Mathematical Alphanumeric codepoints before XSLT so `OMML2MML.XSL` under `libxslt` never drops or garbles bold/bold-italic variables (e.g. `w` → empty, `W` → `𝐬𝐭`).
  - Flatten multi-`<m:e>` `<m:d>` delimiters into a single `<m:e>` with explicit separator runs before XSLT so `OMML2MML.XSL` never replaces true separators (`,`, `−`, `≤`, `>`, `‖`, `+`) with `|`.
  - Map full Unicode Mathematical Alphanumeric Symbols (`\mathbf`, `\boldsymbol`, `\mathcal`, `\mathbb`, bold/italic Greek & variants), additional math operators (`\|`, `\top`, `\longrightarrow`, `\setminus`, `\ell`, `\{`, `\}`, `~` → `\sim`), and collapse consecutive `<mi mathvariant="normal">` letters back to `\arg`/`\min`/`\max`/`\log`/`\exp`/`\mathrm{...}`.
- **LaTeX → OMML normalization & `MML2OMML.XSL` norm guard (`fallback_omml.py`)**: normalize `\arg`, `\operatorname`, and `\big`/`\Big` delimiters before `latex2mathml`; detect `MML2OMML.XSL`'s empty `<m:d><m:e/></m:d>` bug on subscripted norms (`\|x\|_2`, `|x|_2`) and fall back to pure-Python `mathml_to_omml`; preserve `mathvariant` bold/bold-italic in pure-Python OMML.
- **Plain-ASCII inline MathType retry (`convert.ps1`)**: retry failed inline equations as `${tex}$` before falling back to display `\[tex\]` (fixing MathType 7 refusing bare identifiers such as `$ij$` or `$RPVS$`), and restore original delimiters if all retries fail.
- **Word teardown race in PDF export (`convert.ps1`, `export_pdf.ps1`)**: wait for spawned/windowless `WINWORD` processes to finish exiting between conversion and `--pdf` export while still refusing to touch visible user Word windows.
- **WMF mojibake false positives on CJK system fonts (`validate.py`)**: decode GBK font face names (`宋体`, `黑体`, etc.) in `META_CREATEFONTINDIRECT`, exclude CJK system fonts from GBK-as-Latin-1 mojibake heuristics, and require at least 2 distinct accented glyphs.

## [0.3.0] - 2026-12-12

### Added
- **Aligned multi-line equations (`sanitize_latex.py`)**: `aligned`/`align`/`split`/`flalign` now split relation operators (`=`, `\le`, `\ge`, `\ne`, `\approx`, etc.) into a dedicated center column inside `\begin{array}{rcl}` (`x & = & 1`) so operators align vertically in both Word MathType 7 and offline mode (`eqnarray` → `array{rcl}`, `gather` → `array{c}`, `multline` → `array{l}`).
- **Depth-aware CJK handling & non-mojibake routing (`sanitize_latex.py`, `convert.ps1`, `table_transplant.py`, `cli.py`)**: `split_cjk_formulas` tracks brace and environment depth so only top-level `\text{中文}` is moved out while nested CJK (`P_{\text{总}}`, `\frac{\text{输出}}{\text{输入}}`, `cases` conditions) is preserved intact (`cjk_nested_preserved`). Word mode defaults to `--nested-cjk offline` (skipping nested-CJK formulas in `MTCommand_TeXToggle` via `-SkipCjk` and converting them via offline MathType OLE with zero mojibake; `--nested-cjk omml|mathtype` also supported).
- **Font-aware WMF CJK mojibake detection (`validate.py`)**: tracks WMF GDI font selection (`META_CREATEFONTINDIRECT`/`META_SELECTOBJECT`) to flag GBK-as-Latin-1 mojibake in text fonts (`suspected_mojibake_objects`) without false positives on `Symbol`/`Euclid` math-glyph fonts.
- **Table-cell MathType OLE transplant (`table_transplant.py`)**: in Word mode, `docx2mt convert` now defaults to `--table-mode transplant`, rendering table-cell formulas via Word + MathType in a temporary donor document and transplanting genuine MathType OLE objects (with WMF previews and `<w:position>` baseline offsets) back into table cells, falling back to `offline.py` only for any leftovers.
- **Full `\(...\)` inline LaTeX & Agent formula normalization**: end-to-end support for `\(...\)` across `sanitize_latex`, `convert.ps1`, `fallback_omml`, `table_transplant`, `doctor`, and `validate`; automatic Unicode math/unit conversion (`℃`, `℉`, `°`, `×`, `≤`, `≥`, `α`–`ω`, etc. outside `\text{}`), `\bm{}` → `\mathbf{}`, `\operatorname[*]{}` → `\mathrm{}`, `subequations` unwrapping, `flalign` → `matrix`, and `%` line-comment stripping when merging multi-paragraph bare environments.
- **Upgraded multi-chapter numbering engine (`renumber_chapters.py`)**:
  - `--number-style dash|dot` (`(2-1)` vs `(2.1)`), `--auto-number` (assigns chapter numbers to unnumbered display equations), and appendix chapter numbering (`附录 A` / `Appendix A` → `(A-1)` / `(A.1)`).
  - Idempotent incremental re-numbering: safely re-runs on documents that already contain `(2-1)` / `(2.1)` / `（1）` / `[1]` plus newly inserted equations.
  - Chained/range reference synchronization (`式 (1)-(3)`, `式 (1)~(3)`, `方程 (2)`, `Eqs. (1) and (2)`) across both body paragraphs and table cells.
- **Exact line-spacing protection (`fix_numbering.py`, `validate.py`)**: detects and automatically relaxes `w:lineRule="exact"` → `"atLeast"` on equation paragraphs (including style-inherited fixed spacing from `word/styles.xml`, opt-out via `--keep-line-spacing`) to prevent vertical clipping of inline/display equations.
- **Non-body equation & code-block inventory (`doctor.py`, `validate.py`, `io_utils.py`)**: scans text boxes (`textbox_equations`) and headers/footers (`header_footer_equations`), previews detected chapters (`chapters_detected`) in `--dry-run`, and skips code-styled paragraphs (`Code`, `SourceCode`, `代码块`) and `mc:Fallback` duplicates.

### Fixed
- **Image vs. MathType isolation (`convert.ps1`, `fix_numbering.py`, `renumber_chapters.py`)**: `convert.ps1` now verifies `OLEFormat.ProgID -like 'Equation.DSMT*'` instead of counting all `InlineShapes`, preventing embedded PNG/JPG figures from being treated as display equations during `-RenumberChapter` / `-StripNumbering`.
- **TOC & body-prose chapter guard (`renumber_chapters.py`)**: parses `word/styles.xml` (`outlineLvl=0` / TOC / lower-level headings) and ignores `<w:sdt>` Table of Contents blocks, `TOC*` styles, leader lines, and body sentences starting with `"第N章..."`.
- **Incremental offline conversion & XML-safe fallback parsing (`offline.py`, `validate.py`)**: stashes existing `mc:Fallback` subtrees across `omml-converter` so incremental offline re-runs never duplicate or nest fallback OMML; replaced regex `mc:Fallback` stripping in `validate.py` with XML tree traversal.
- **Pure-Python OMML matrix & `cases` ECMA-376 compliance (`fallback_omml.py`)**: fixed `<m:mr>` to emit `<m:e>` directly (preventing Word "file corrupted" errors on offline matrices/cases when Office XSL is absent), added `<m:mPr><m:mcs><m:mcJc>` column alignment, and mapped `cases` fences to `<m:d>`.
- **Display tab detection across `mc:Fallback` (`fix_numbering.py`)**: `para_text` now skips `<m:t>` inside `mc:Fallback` so offline/nested-CJK display equations receive center + right-aligned number tabs properly.
- **Windows atomic write resilience (`io_utils.py`)**: retries transient `PermissionError` on `os.replace`.

## [0.2.0] - 2026-12-07

### Added
- Unified `docx2mt` CLI (`convert`, `doctor`, plus pass-through subcommands) with mutually exclusive numbering flags and `--offline` guards.
- `docx2mt doctor` environment diagnostics (Python version, dependencies, packaged `.ps1` scripts, Office XSL detection, running `WINWORD`/`MathType` process check) and `docx2mt convert --dry-run` read-only preflight scan.
- Pure-Python OMML ↔ MathML fallback in `fallback_omml.py` and `omml2tex.py` so the offline pipeline runs cross-platform without Microsoft Office XSL stylesheets.
- WMF / EMF / PNG preview red-error false-positive detection (`red_error_objects`) with WMF/EMF text decoding separating unrecognized LaTeX errors (`\command`) from intentional colored math (`red_colored_objects`).
- Split preview reporting (`missing_previews`, `unsupported_previews`) and footnotes/endnotes equation scanning (`notes_equations`).
- Bare display LaTeX environment wrapping (`bare_env_wrapped`) and multi-paragraph bare environment merging (`multiline_bare_env_merged`), plus `split`/`gather`/`align`/`multline`/`eqnarray` → `matrix` degradation and `\label`/`\nonumber`/`\notag` stripping.
- Shared atomic `.docx` writer and cross-run span helpers (`io_utils.py`).
- Before/after demo visual preview (`docs/demo-preview.png`), `.gitattributes`, and Windows + Ubuntu CI matrix verifying non-editable wheel packaging.

### Fixed
- Packaged `convert.ps1` and `export_pdf.ps1` via `[tool.setuptools.package-data]` so non-editable `pip install .` / wheel installs include both PowerShell scripts.
- `omml2tex.py`: prevent LaTeX control words from swallowing following letters (`\times b`, `\partial x`), skip `<m:oMath>` inside `<mc:Fallback>`, fix 2-child `<mover>`/`<munder>` (`\overset`/`\underset`) and `msubsup` brace stripping.
- `sanitize_latex.py`: paragraph-level cross-run processing, reading-order CJK extraction, skip CJK inside environments (`cases`), preserve prose full-width brackets `［1］`, and restore missing `\\` line breaks when merging multi-paragraph bare environments.
- `fallback_omml.py`: preserve existing MathType objects, `<w:tab>`, `<w:bookmarkStart>`/`<w:bookmarkEnd>`, per-run `<w:rPr>` formatting, and formulas spanning `<w:proofErr/>`.
- `fix_numbering.py`: per-section dynamic tab stops from `<w:sectPr>`, split-run equation numbers, and inline-equation prose guard.
- `renumber_chapters.py`: broadened chapter heading and reference formats; fixed early `break` when encountering unknown `式 (99)` before valid references.
- `convert.ps1` / `export_pdf.ps1`: absolute path resolution, atomic `-Resume` checkpoints, fixed `-StripNumbering`/`-RenumberChapter` display-check ordering, fixed failed `\[...\]` retry loop, currency `$` guard, and `-ChunkSize` floor.

## [0.1.0] - 2026-12-03

- Initial release with Word COM (`convert.ps1`) + offline (`offline.py`) paths, `omml2tex`, `sanitize_latex`, `fix_numbering`, `renumber_chapters`, `postprocess`, `validate`, and coursework demo.
