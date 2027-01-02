"""0.20.0: 44 sub 12/8/9/7 weak signals, Info only."""
import os, sys, zipfile
HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(HERE, "extension", "python"))
import inspector_core as core
from i18n import STRINGS
fails = []
def check(n, c, d=""):
    print(("OK  " if c else "FAIL"), n, d)
    if not c: fails.append(n)
def C(v, t="VALUE"):
    return {"formula": "", "text": str(v),
            "value": v if isinstance(v, (int, float)) else 0,
            "type": t, "error": 0}
def run(cells, extra, lang="it"):
    return [(x[0], x[1], x[2]) for x in
            core.analyse(cells, {}, {}, extra, lang=lang)]

cells = {("S", r, 1): C(r * 100) for r in range(2, 7)}
# sub 12: OtherStyle minority in DataStyle column
extra = {"cell_styles": [(("S", r, 1), "DataStyle")
                         for r in range(2, 6)] +
         [(("S", 6, 1), "OtherStyle")]}
check("sub12 style minority Info", run(cells, extra) == [
    ("INFO", "S!B7", "stile cella incoerente nella colonna")],
    str(run(cells, extra)))
check("sub12 uniform no flag", run(cells, {"cell_styles": [
    (("S", r, 1), "DataStyle") for r in range(2, 7)]}) == [])
check("sub12 balanced no flag", run(cells, {"cell_styles": [
    (("S", r, 1), "A" if r < 5 else "B")
    for r in range(2, 7)]}) == [])
# sub 8: plain minority in shaded/bordered column
vis = (0xDDEBF7, (35, 35, 35, 35))
extra = {"cell_visual": [(("S", r, 1), vis) for r in range(2, 6)] +
         [(("S", 6, 1), (-1, (0, 0, 0, 0)))]}
check("sub8 visual minority Info", run(cells, extra) == [
    ("INFO", "S!B7", "bordi/sfondo incoerenti nella colonna")],
    str(run(cells, extra)))
# banded rows: no dominant, no flag
extra = {"cell_visual": [(("S", r, 1),
                          vis if r % 2 else (-1, (0, 0, 0, 0)))
                         for r in range(2, 7)]}
check("sub8 banded no flag", run(cells, extra) == [])
# style + visual same cell: one signal only
extra = {"cell_styles": [(("S", r, 1), "DataStyle")
                         for r in range(2, 6)] +
         [(("S", 6, 1), "OtherStyle")],
         "cell_visual": [(("S", r, 1), vis) for r in range(2, 6)] +
         [(("S", 6, 1), (-1, (0, 0, 0, 0)))]}
check("sub12+8 one signal", len(run(cells, extra)) == 1,
      str(run(cells, extra)))
# sub 9: en-US date format minority in it-IT column
check("locale parse", core.format_locale("[$$-409]#,##0.00") == "409"
      and core.format_locale("[$€-407]#.##0,00") == "407"
      and core.format_locale("#.##0,00") is None
      and core.format_locale("[$-x-sysdate]DD/MM/YYYY") is None)
fmts = [(("S", r, 1), "[$-410]DD/MM/YYYY") for r in range(2, 6)] + \
       [(("S", 6, 1), "[$-409]MM/DD/YYYY")]
check("sub9 locale minority Info", run(cells, {"formats": fmts}) == [
    ("INFO", "S!B7", "locale del formato diversa nella colonna")],
    str(run(cells, {"formats": fmts})))
check("sub9 lone foreign no flag", run(
    {("S", 2, 1): C(1)}, {"formats": [(("S", 2, 1),
                                        "[$-409]MM/DD/YYYY")]}) == [])
# currency locale is sub 10 territory, no second locale row
fmts = [(("S", r, 1), "[$€-410]#.##0,00") for r in range(2, 6)] + \
       [(("S", 6, 1), "[$€-409]#.##0,00")]
check("sub9 currency excluded",
      all("locale" not in k for _c, _w, k in
          run(cells, {"formats": fmts})),
      str(run(cells, {"formats": fmts})))
# field sheets 35/36: text header B2 must not vote (it diluted
# minority to 2 and suppressed the flag)
cells_h = dict(cells); cells_h[("S", 1, 1)] = C("value", "TEXT")
extra = {"cell_styles": [(("S", 1, 1), "Default")] +
         [(("S", r, 1), "DataStyle") for r in range(2, 6)] +
         [(("S", 6, 1), "OtherStyle")]}
check("sub12 header text no vote", run(cells_h, extra) == [
    ("INFO", "S!B7", "stile cella incoerente nella colonna")],
    str(run(cells_h, extra)))
extra = {"cell_visual": [(("S", 1, 1), (-1, (0, 0, 0, 0)))] +
         [(("S", r, 1), vis) for r in range(2, 6)] +
         [(("S", 6, 1), (-1, (0, 0, 0, 0)))]}
check("sub8 header text no vote", run(cells_h, extra) == [
    ("INFO", "S!B7", "bordi/sfondo incoerenti nella colonna")],
    str(run(cells_h, extra)))
# field sheet 37: real LO locale is NumberFormat.Locale, the
# FormatString is plain DD/MM/YYYY for both locales
extra = {"formats": [(("S", r, 1), "DD/MM/YYYY")
                     for r in range(2, 7)],
         "format_locales": [(("S", r, 1), "it-IT")
                            for r in range(2, 6)] +
         [(("S", 6, 1), "en-US")]}
check("sub9 locale property Info", run(cells, extra) == [
    ("INFO", "S!B7", "locale del formato diversa nella colonna")],
    str(run(cells, extra)))
# sub 7: narrow column, one Info per column
cells = {("S", r, 1): {"formula": "", "text": "1.234.567,89",
                       "value": 1234567.89, "type": "VALUE",
                       "error": 0} for r in range(2, 7)}
got = run(cells, {"col_widths": {("S", 1): 800}})
check("sub7 narrow one Info", got == [
    ("INFO", "S!B3", "colonna troppo stretta (###)")], str(got))
check("sub7 wide no flag",
      run(cells, {"col_widths": {("S", 1): 4000}}) == [])
cells_t = {("S", r, 1): C("a very long label indeed", "TEXT")
           for r in range(2, 7)}
check("sub7 text spills no flag",
      run(cells_t, {"col_widths": {("S", 1): 800}}) == [])
# i18n parity + categories
check("i18n parity", len({len(v) for v in STRINGS.values()}) == 1,
      str({k: len(v) for k, v in STRINGS.items()}))
for lang in STRINGS:
    for key in ("kind_style_inconsistent",
                "kind_border_bg_inconsistent", "kind_format_locale",
                "kind_column_narrow"):
        check(f"cat {lang} {key}",
              core._category_for(STRINGS[lang][key], lang)
              == "formatting")
# extraction wiring
src = open(os.path.join(HERE, "extension", "python",
                        "calc_inspector.py"), encoding="utf-8").read()
for token in ('"CellStyle"', '"TableBorder"', '"CharHeight"',
              'extra["col_widths"]', 'extra["cell_styles"]',
              'extra["cell_visual"]', 'format_locales', 'Locale'):
    check(f"extraction {token}", token in src)
# test sheets 35-38 separate per fix (repo root only)
ods = os.path.join(HERE, "file-test-readme.ods")
if os.path.exists(ods):
    content = zipfile.ZipFile(ods).read("content.xml").decode()
    for sheet in ("35-Style-44-12", "36-Border-bg-44-8",
                  "37-Locale-44-9", "38-Narrow-44-7"):
        check(f"sheet {sheet}", sheet in content)
print("FAILURES:", fails)
sys.exit(1 if fails else 0)
