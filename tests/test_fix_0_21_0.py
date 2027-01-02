"""0.21.0: 45 sub 1-6 display format consistency."""
import os, sys, zipfile
HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(HERE, "extension", "python"))
import inspector_core as core
from i18n import STRINGS
fails = []
def check(n, c, d=""):
    print(("OK  " if c else "FAIL"), n, d)
    if not c: fails.append(n)
def C(v, t="VALUE", f=""):
    return {"formula": f, "text": str(v),
            "value": v if isinstance(v, (int, float)) else 0,
            "type": t, "error": 0}
def run(cells, formats, extra=None, lang="it"):
    e = {"formats": formats}
    e.update(extra or {})
    return [(x[0], x[1], x[2]) for x in
            core.analyse(cells, {}, {}, e, lang=lang)]

# helpers
check("year digits", core.year_digits("DD/MM/YYYY") == 4
      and core.year_digits("DD/MM/YY") == 2
      and core.year_digits("#.##0,00") is None)
check("time style", core.time_style("HH:MM") == "24h"
      and core.time_style("H:MM AM/PM") == "ampm"
      and core.time_style("[H]:MM") == "duration"
      and core.time_style("DD/MM/YYYY") is None)
check("grouping", core.has_grouping("#.##0,00")
      and core.has_grouping("#,##0.00")
      and not core.has_grouping("0,00")
      and not core.has_grouping("0.00"))
check("negative style",
      core.negative_style("#.##0,00;[RED]-#.##0,00") == "red"
      and core.negative_style("#,##0.00_);(#,##0.00)") == "paren"
      and core.negative_style("#.##0,00") == "minus"
      and core.negative_style("#.##0,00;#.##0,00") == "unsigned")
check("fixed decimals", core.fixed_decimals("#.##0,00") == 2
      and core.fixed_decimals("0,0#") == 1
      and core.fixed_decimals("0,##") == 0
      and core.fixed_decimals("#.##0") == 0
      and core.fixed_decimals("General") is None)
check("zero pad", core.zero_pad_width("00000") == 5
      and core.zero_pad_width("#.##0,00") == 0)

# sub 1: text codes 001xx, numeric 123 lost its zeros; the
# dominant text codes themselves are not number-as-text
cells = {("S", r, 1): C(f"001{r}0", "TEXT") for r in range(2, 6)}
cells[("S", 6, 1)] = C(123)
fmts = [(("S", 6, 1), "General")]
check("sub1 text codes", run(cells, fmts) == [
    ("SOSPETTO", "S!B7", "zeri iniziali persi")],
    str(run(cells, fmts)))
# sub 1: zero-padded format column, plain shorter minority
cells = {("S", r, 1): C(100 + r) for r in range(2, 7)}
fmts = [(("S", r, 1), "00000") for r in range(2, 6)] + \
       [(("S", 6, 1), "General")]
check("sub1 padded format", run(cells, fmts) == [
    ("SOSPETTO", "S!B7", "zeri iniziali persi")],
    str(run(cells, fmts)))
# no context: 123 alone / in a plain column is legitimate
cells = {("S", r, 1): C(100 * r) for r in range(2, 7)}
check("sub1 no context no flag", run(
    cells, [(("S", r, 1), "General") for r in range(2, 7)]) == [])
# lone leading-zero code: intentional text, no finding at all
check("sub1 lone code quiet",
      run({("S", 2, 1): C("00123", "TEXT")}, []) == [])

# sub 2: YY minority in YYYY column; uniform YY never flagged
cells = {("S", r, 1): C(45658 + r) for r in range(2, 7)}
fmts = [(("S", r, 1), "DD/MM/YYYY") for r in range(2, 6)] + \
       [(("S", 6, 1), "DD/MM/YY")]
check("sub2 yy minority Info", run(cells, fmts) == [
    ("INFO", "S!B7", "anno a due cifre nella colonna")],
    str(run(cells, fmts)))
check("sub2 uniform yy no flag", run(
    cells, [(("S", r, 1), "DD/MM/YY") for r in range(2, 7)]) == [])

# sub 3: AM/PM minority Info; duration in clock column Sospetto
cells = {("S", r, 1): C(0.5 + r / 100) for r in range(2, 7)}
fmts = [(("S", r, 1), "HH:MM") for r in range(2, 6)] + \
       [(("S", 6, 1), "H:MM AM/PM")]
check("sub3 ampm minority Info", run(cells, fmts) == [
    ("INFO", "S!B7", "formato ora incoerente nella colonna")],
    str(run(cells, fmts)))
fmts = [(("S", r, 1), "HH:MM") for r in range(2, 6)] + \
       [(("S", 6, 1), "[H]:MM")]
check("sub3 duration Sospetto", run(cells, fmts) == [
    ("SOSPETTO", "S!B7", "formato ora incoerente nella colonna")],
    str(run(cells, fmts)))
check("sub3 uniform ampm no flag", run(
    cells, [(("S", r, 1), "H:MM AM/PM") for r in range(2, 7)]) == [])

# sub 4: grouping minority only when |value| >= 1000 (visible)
cells = {("S", r, 1): C(1000 * r) for r in range(2, 7)}
fmts = [(("S", r, 1), "#.##0,00") for r in range(2, 6)] + \
       [(("S", 6, 1), "0,00")]
check("sub4 grouping missing Info", run(cells, fmts) == [
    ("INFO", "S!B7", "separatore delle migliaia mancante")],
    str(run(cells, fmts)))
cells[("S", 6, 1)] = C(500)
check("sub4 small value invisible no flag", run(cells, fmts) == [],
      str(run(cells, fmts)))
check("sub4 uniform no grouping no flag", run(
    {("S", r, 1): C(1000 * r) for r in range(2, 7)},
    [(("S", r, 1), "0,00") for r in range(2, 7)]) == [])

# sub 5: minus minority in red-negatives column, negative cell
cells = {("S", r, 1): C(-100 * r) for r in range(2, 7)}
fmts = [(("S", r, 1), "#.##0,00;[RED]-#.##0,00")
        for r in range(2, 6)] + [(("S", 6, 1), "#.##0,00")]
check("sub5 negative style Info", run(cells, fmts) == [
    ("INFO", "S!B7", "negativi incoerenti nella colonna")],
    str(run(cells, fmts)))
# minority format on a positive cell: difference not visible
cells[("S", 6, 1)] = C(600)
check("sub5 positive minority no flag", run(cells, fmts) == [],
      str(run(cells, fmts)))
# no visible negatives in dominant column: no flag
cells = {("S", r, 1): C(100 * r) for r in range(2, 6)}
cells[("S", 6, 1)] = C(-600)
check("sub5 no dominant negatives no flag",
      run(cells, fmts) == [], str(run(cells, fmts)))

# sub 6: 0-decimal minority in 2-decimal column, exact value
cells = {("S", r, 1): C(100 * r + 0.5) for r in range(2, 7)}
cells[("S", 6, 1)] = C(600)
fmts = [(("S", r, 1), "#.##0,00") for r in range(2, 6)] + \
       [(("S", 6, 1), "#.##0")]
check("sub6 decimals Info", run(cells, fmts) == [
    ("INFO", "S!B7", "decimali incoerenti nella colonna")],
    str(run(cells, fmts)))
# formula total below the block at 0 decimals: legitimate
cells[("S", 6, 1)] = C(600, "FORMULA", "=SUM(B3:B6)")
check("sub6 total row no flag", run(cells, fmts) == [],
      str(run(cells, fmts)))
# hidden precision minority is 44 sub 2, not a second row
cells = {("S", r, 1): C(100 * r) for r in range(2, 7)}
cells[("S", 6, 1)] = C(123.456)
fmts = [(("S", r, 1), "#.##0,00") for r in range(2, 7)]
got = run(cells, fmts)
check("sub6 hidden precision sub2 only", got == [
    ("SOSPETTO", "S!B7", "arrotondamento visivo fuorviante")],
    str(got))
# balanced decimals: no dominant, no flag
cells = {("S", r, 1): C(100 * r) for r in range(2, 7)}
fmts = [(("S", r, 1), "#.##0,00" if r < 5 else "#.##0")
        for r in range(2, 7)]
check("sub6 balanced no flag", run(cells, fmts) == [],
      str(run(cells, fmts)))

# hierarchy: grouping + decimals on same cell, one row only
cells = {("S", r, 1): C(1000 * r) for r in range(2, 7)}
fmts = [(("S", r, 1), "#.##0,00") for r in range(2, 6)] + \
       [(("S", 6, 1), "0")]
check("sub4+6 one row", run(cells, fmts) == [
    ("INFO", "S!B7", "separatore delle migliaia mancante")],
    str(run(cells, fmts)))
# weak style signal on a 45-flagged cell: one row only
extra = {"cell_styles": [(("S", r, 1), "DataStyle")
                         for r in range(2, 6)] +
         [(("S", 6, 1), "OtherStyle")]}
check("sub4+style one row", run(cells, fmts, extra) == [
    ("INFO", "S!B7", "separatore delle migliaia mancante")],
    str(run(cells, fmts, extra)))

# field sheet 41: pure times are DATETIME cells in LibreOffice,
# but must never be anomalous dates; combined date-time can be.
check("time-only formats", all(core.is_time_only_format(f) for f in
      ("HH:MM", "H:MM AM/PM", "[H]:MM", "MM:SS", "[MM]:SS"))
      and not core.is_time_only_format("DD/MM/YYYY HH:MM")
      and not core.is_time_only_format("DD/MM/YYYY"))
cells = {}
fmts = []
for r, (v, f) in enumerate([
        (9.5 / 24, "HH:MM"), (10.5 / 24, "HH:MM"),
        (11.5 / 24, "HH:MM"), (12.5 / 24, "HH:MM"),
        (13.5 / 24, "H:MM AM/PM"), (25.5 / 24, "[H]:MM")], 2):
    cells[("S", r, 1)] = dict(C(v), is_date=True)
    fmts.append((("S", r, 1), f))
got = run(cells, fmts)
check("sheet41 times no anomalous date",
      not any(k == "data anomala" for _s, _w, k in got), str(got))
cells = {("S", 2, 1): dict(C(0.5), is_date=True),
         ("S", 3, 1): dict(C(1000), is_date=True)}
got = run(cells, [(("S", 2, 1), "DD/MM/YYYY HH:MM"),
                  (("S", 3, 1), "DD/MM/YYYY")])
check("true anomalous dates still flagged",
      sum(k == "data anomala" for _s, _w, k in got) == 2, str(got))
src = open(os.path.join(HERE, "extension", "python",
                        "calc_inspector.py"), encoding="utf-8").read()
check("extraction format replaces DATETIME flag",
      "is_date = date_formats[num_fmt]" in src
      and "is_date = is_date or date_formats" not in src)

# field resize artefacts: XWindowPeer.invalidate takes flags,
# not a Rectangle; every peer (grid included) invalidated,
# plus a deferred repaint after the resize settles.
check("peer invalidate flags not rect",
      "peer.invalidate(rect)" not in src
      and "gpeer.invalidate(rect)" not in src
      and "peer.invalidate(1)" in src
      and "invalidateRect(rect, 1)" in src)
check("all control peers invalidated",
      "self.dialog.getControls()" in src
      and "_invalidate_all" in src)
check("deferred repaint scheduled",
      "_schedule_repaint" in src and "_RepaintCallback" in src
      and "AsyncCallback" in src)

# i18n parity + categories
check("i18n parity 287", len({len(v) for v in STRINGS.values()}) == 1
      and len(STRINGS["it"]) == 287,
      str({k: len(v) for k, v in STRINGS.items()}))
for lang in STRINGS:
    for key in ("kind_leading_zeros", "kind_year_two_digits",
                "kind_time_style", "kind_grouping_missing",
                "kind_negative_style", "kind_decimals_inconsistent"):
        check(f"cat {lang} {key}",
              core._category_for(STRINGS[lang][key], lang) == "formatting")
# test sheets 39-44 separate per fix (repo root only)
ods = os.path.join(HERE, "file-test-readme.ods")
if os.path.exists(ods):
    content = zipfile.ZipFile(ods).read("content.xml").decode()
    for sheet in ("39-Leading-zeros-45-1", "40-Year-45-2",
                  "41-Time-45-3", "42-Grouping-45-4",
                  "43-Negatives-45-5", "44-Decimals-45-6"):
        check(f"sheet {sheet}", sheet in content)
print("FAILURES:", fails)
sys.exit(1 if fails else 0)
