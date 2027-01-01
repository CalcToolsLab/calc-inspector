# Calc Inspector

A LibreOffice Calc extension that finds errors, broken links and
suspicious formulas in your spreadsheet and groups them by **root
cause**: one click takes you to the cell to fix.

Inspired by Excel's Spreadsheet Inquire, without being affiliated
with Microsoft. Calc Inspector only reports problems and leaves
every correction to you: you stay in control of your data. It never
modifies your document.

*Leggi in italiano: [README.it.md](README.it.md)*

## Screenshots

Choose which sheets to analyze (Ctrl+click for several):

![Select sheets](screenshots/01-select-sheets.png)

Filter findings by category:

![Filter by categories](screenshots/02-filter-by-categories.png)

Errors grouped by root cause — one click takes you to the cell:

![Progress bar with time estimate on large files](screenshots/03-analyzing.png)

![Errors by root cause](screenshots/04-errors-by-root-cause.png)

## What it checks

- Cells in error, grouped by root cause, with propagated errors and
  circular references shown under the cause
- Broken references (`#REF!`), broken external links, DDE and
  `WEBSERVICE` links
- Broken, unused, external, empty or shadowed named ranges
- Numbers and dates stored as text
- Constants embedded in formulas, inconsistent formulas in a block,
  constants inside a formula block
- `SUM`/`AVERAGE` ranges that exclude an adjacent numeric cell, or
  that already include a total (possible double counting)
- References to empty cells and whole-column references
- Volatile functions (`TODAY`, `NOW`, `RAND`, `INDIRECT`, `OFFSET`, …)
- Dependencies on hidden sheets
- Errors masked by `IFERROR`/`IFNA`, division by empty or zero cells
- Approximate lookups (`VLOOKUP`, `HLOOKUP`, `MATCH` without exact match)
- Mismatched range sizes in `SUMPRODUCT`, `MMULT`, `FILTER`, `SORTBY`
- `INDEX` out of range, fragile comparisons, formulas that include
  themselves, doubtful spill references (`A1#`)
- Possible duplicates in a key column, numeric outliers, anomalous dates
- Formula ranges including hidden rows/columns or merged cells
- Broken references in conditional formatting and data validation
- Very long formulas, deeply nested `IF`s, inconsistent mixed
  references in a copied block
- Formulas without references (`=2+2`), unlocked cells on protected
  sheets, invisible cells (hidden font, same-colour text, `;;;` format)
- Conditional formatting: complementary rules, rules that can never
  apply or are shadowed by an earlier rule
- Number-format traps in a column: a format that hides the value,
  suspect percentages (22 shown as 2200%, or 0.22 without %), mixed
  or missing currency, misleading display rounding, numbers stored
  as text that sums skip, date serials shown as plain numbers (or
  amounts shown as dates), merged cells inside data, and
  scientific/fraction formats in amount columns; weak Info signals
  for inconsistent cell styles, borders/backgrounds or format
  locales in a column, and columns too narrow for their values (###)
- A **Performance** view: volatile cascades, repeated subexpressions,
  linear exact lookups on large ranges, inflated used areas

Choose which sheets to analyze at startup. Findings are split into
**All**, **Errors**, **Suspects**, **Info** and **Performance**, with
filters and a tabbed view. The report can be exported to `.ods`.

## Install

1. Download `calc-inspector-<version>.oxt` from the
   [Releases](../../releases) page.
2. In LibreOffice: **Tools → Extensions → Add…** and select the file.
3. Restart LibreOffice when asked.

A button appears at the end of the Standard toolbar in Calc, and a
**Calc Inspector** menu offers **Analyze problems…** and a quick guide.

Requires LibreOffice 7.0 or later. Interface languages: English,
Italian, French, Spanish, German (follows the LibreOffice UI language).

## Build from source

```
python build_oxt.py
```

produces the `.oxt` package. `python tests/test_inspector_core.py` runs the
core test suite (pure Python, no LibreOffice needed); the
`tests/test_fix_*.py` files cover individual fixes.

## About this project

Calc Inspector was developed with AI assistance and tested by the
author on LibreOffice 26.8 for Windows. False-positive reports are
welcome: open an issue with a small example file if you can.

## License

Mozilla Public License 2.0 — see [LICENSE](LICENSE).
