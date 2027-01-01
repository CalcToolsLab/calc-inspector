# Calc Inspector 0.19.2 — installation

A LibreOffice Calc extension that finds errors, broken links and
suspicious formulas and groups them by root cause. It reports
problems and leaves every correction to you: it never modifies
your document.

Requires LibreOffice 7.0 or later. The interface language follows
LibreOffice's: English, Italian, French, Spanish or German.

## Installation

1. Download `calc-inspector-0.19.2.oxt` from the Releases page of
   the GitHub repository.
2. Open LibreOffice Calc.
3. **Tools → Extensions → Add…** and select the `.oxt` file.
4. Restart LibreOffice when asked.
5. In Calc you get a button at the end of the Standard toolbar and
   the **Calc Inspector** menu, with **Analyze problems…** and the
   quick guide (Calc only, not Writer).

If you previously installed a version under the old name or
identifier, remove it first from **Tools → Extensions**, so no
duplicate copies remain.

## First try

Open a sheet with a formula error (for example a cell with `=1/0`)
and choose **Calc Inspector → Analyze problems…**: the window lists
findings split into **Errors**, **Suspects** and **Info**, grouped
by root cause. Clicking a row takes you to the cell; the report
can be exported to `.ods`.

## Updates

The extension declares its update address (`update.xml` in this
repository), so **Tools → Extensions → Check for updates** reports
new versions published in the GitHub Releases.

## Removal

**Tools → Extensions → Calc Inspector → Remove**, then restart
LibreOffice if asked.
