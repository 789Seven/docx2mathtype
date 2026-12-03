# Troubleshooting

## Word is single-instance

Symptom: equations or numbers appear in another document; the script fails
with `object count mismatch` or COM errors.

Cause: `Word.Application` provides the running instance; MathType commands act
on the active document.

Fix: close every Word window (including Zotero/other add-ins) and retry.
`convert.ps1` refuses to start when `WINWORD` is running.

## RPC_E_CALL_REJECTED / COM call rejected

```powershell
Get-Process WINWORD, MathType -ErrorAction SilentlyContinue | Stop-Process -Force
Get-ChildItem . -Filter "~`$*.docx" -Force | Remove-Item -Force
Get-ChildItem . -Filter "*.tmp.docx" -Force | Remove-Item -Force
```

Also clear `%APPDATA%\Microsoft\Word\~*.wbk` / `~*.tmp` recovery files.

## Object count mismatch on one formula

Symptom: `{"failed":1, "errors":["object count mismatch; tex=..."]}`

Cause: MathType refused that TeX construct in inline mode.

Handling: `convert.ps1` retries once as a display equation. If it still fails:
- check the TeX (unsupported commands, Chinese inside `\text{}`);
- convert that formula manually: select `$...$` → MathType → Toggle TeX;
- or rewrite it in a simpler form.

## Number moves to a separate paragraph

Symptom: `(1)` appears below the equation, or the equation paragraph is
followed by a paragraph containing only the number.

Cause: MathType converts display equations into their own paragraph and pushes
trailing content out.

Fix: `python -m docx2mathtype.fix_numbering out.docx` merges the number back
into the equation paragraph and deletes stray dots.

## Numbers show as (1.1) instead of (3-1)

Cause: MathType section numbering `(section.equation)`.

Fix: `python -m docx2mathtype.postprocess out.docx 3`.

If `number_fields_normalized = 0`, inspect `word/document.xml` for
`MTPlaceRef`; different MathType versions may use a different field layout.
Adapt `normalize_number_field` accordingly.

## Right-aligned number still wraps

If the formula is wider than the space between the center and right tab
stops, Word pushes the number to the next line. `fix_numbering` removes
duplicate tabs (including the `lastRenderedPageBreak` case) and rebuilds the
tab stops, but an extremely wide equation still needs to be split or scaled
down — the converter does not change page geometry.

## Numbering by chapter

- Single chapter: `convert.ps1 -RenumberChapter N` + `postprocess N`.
- Multi-chapter: `python -m docx2mathtype.renumber_chapters out.docx` — it
  tracks level-1 headings (`2  System modelling`), rewrites numbers to
  `(2-1)`, `(2-2)`, … and updates `式 (n)` references.

## Equations in table cells stay as text/OMML

MathType's TeX toggle is unstable inside table cells; `convert.ps1` reports
them in `skipped_in_table` and leaves them unchanged. After the Word path,
run `python -m docx2mathtype.offline out.docx` — it converts only the remaining
text/OMML formulas (including table cells) and never touches existing MathType
objects. Quality is the offline MTEF level (10 pt, occasional right-side
limits).

## OMML → LaTeX conversion is imperfect

The built-in MathML→LaTeX converter covers fractions, roots, scripts,
n-ary sums/integrals, matrices and fences. Complex constructs (e.g. equation
arrays, chem/braille markup) may lose formatting. Always run `validate.py` and
inspect the PDF; for a few problematic equations, use Word's MathType
"Convert Equations" dialog manually.

## Merging an existing document with MathType already present

`convert.ps1` skips `Equation.DSMT4` objects, so a mixed document can be
processed safely; only text/OMML equations are touched.
