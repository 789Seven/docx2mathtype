# Changelog

All notable changes to `docx2mathtype` are documented here.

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
