# Reference cases for the built-in functions

Each `.tsv` file holds formulas and the values they must return. The expected values come from outside this code base, so a case can prove the implementation wrong. `cargo test -p rspreadsheet-calc --test function_conformance` runs them all.

## Format

Fields are separated by tabs. Lines that start with `# ` are comments.

```
[grid]
A1	10
A2:B3	{1,"two";TRUE,#N/A}
C1	=A1*2
Sheet2!A1	5
@name	Rate	=Sheet1!$A$1
[cases]
SUM	=SUM(A1:A2)	11	MS
```

- `[grid]` starts an empty workbook. Every case below it, until the next `[grid]`, runs in its own copy, with the formula in `AA1` of `Sheet1`.
- Grid settings: `@name`, `@locale` (`en-US` by default, `vi-VN`, `zh-CN`), `@date1904 TRUE`, `@clock` (Unix milliseconds; 2026-01-15 10:30 UTC by default) and `@legacy TRUE` (implicit intersection, as in files from before dynamic arrays).
- Text is quoted, with `""` for a quote and `\n`, `\t` for a line break and a tab.
- A case is `function(s)`, `formula`, `expected`, `source` and an optional note.

Expected values:

| Written | Matches |
|---|---|
| `12.5` | the number, to 12 significant digits |
| `~0.2051` | any number that rounds to these digits (documentation often prints rounded results) |
| `0.2051±1e-6` | the number, to an absolute tolerance |
| `"text"`, `TRUE`, `#N/A`, `EMPTY` | the text, boolean, error or blank |
| `{1,2;3,4}` | a spilled array of exactly this size |

Sources:

| Tag | Meaning |
|---|---|
| `MS` | an example or rule on the function's page at support.microsoft.com |
| `GS` | an example or rule on the function's page at support.google.com |
| `XL:<workbook>!<sheet>!<cell>` | computed by Microsoft Excel and stored in a workbook of the [IronCalc](https://github.com/ironcalc/IronCalc) or [Apache POI](https://github.com/apache/poi) test suites |
| `LO` | computed by LibreOffice 24.2 |
| `WEB:<site>` | a worked example with its result on that site, for behaviour that Microsoft's page does not show (`GROUPBY`, `PIVOTBY`, references in `MAP`) |
| `DEF` | the mathematical definition, computed independently (mpmath, SciPy or by hand) |

A note that starts with `KNOWN:` marks a case the engine still gets wrong. The test then requires the mismatch, so the note has to go when the function is fixed.
