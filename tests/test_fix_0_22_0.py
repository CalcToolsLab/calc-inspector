"""0.22.0/0.22.1: 45 sub 7/8/9 conditional format, truncated, font."""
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

# --- sub 7 helpers ---
check("cond scale thousands",
      core.conditional_format_issue(
          "[>=1000000]#,##0,;#,##0", 1500000) == ("scale", 1000))
check("cond scale millions",
      core.conditional_format_issue(
          "[>=1000000]#,##0,,;#,##0", 1500000) == ("scale", 1000000))
check("cond scale decimal comma form",
      core.conditional_format_issue(
          "[>0]#,##0,.0;-#,##0", 1500000) == ("scale", 1000))
check("cond scale unit label honest",
      core.conditional_format_issue(
          '[>=1000000]#,##0," mila";#,##0', 1500000) is None)
check("unconditional scaling deliberate, no flag",
      core.conditional_format_issue("#,##0,", 1500000) is None)
check("colour conditional never flagged",
      core.conditional_format_issue(
          "[RED][>100]#,##0;[GREEN]#,##0", 150) is None
      and core.conditional_format_issue(
          "[>100][RED]#,##0;#,##0", 150) is None)
check("cond hide future",
      core.conditional_format_issue(
          '[>1000]"";#,##0', 500) == ("hide", "[>1000]"))
check("cond hide already: sub1 territory, helper silent",
      core.conditional_format_issue('[>1000]"";#,##0', 1500) is None)
check("cond never shadowed",
      core.conditional_format_issue(
          "[>100]#,##0;[>200]0.00;#,##0", 50) == ("never", "[>200]"))
check("cond never equal after greater",
      core.conditional_format_issue(
          "[>0]#,##0;[=5]0.00;#,##0", 5) == ("never", "[=5]"))
check("cond reachable sections quiet",
      core.conditional_format_issue(
          "[>200]#,##0;[>100]0.00;#,##0", 150) is None
      and core.conditional_format_issue(
          "[<0][RED]-#,##0;#,##0", -5) is None)
# 0.22.1 field fix: Italian LibreOffice returns the scaling
# format with dot grouping, trailing dot = thousands
check("cond scale italian trailing dot",
      core.conditional_format_issue(
          "[>=1000000]#.##0.;#.##0", 1500000) == ("scale", 1000)
      and core.conditional_format_issue(
          "[>=1000000]#.##0..;#.##0", 1500000)
      == ("scale", 1000000)
      and core.conditional_format_issue(
          "[>0]#.##0.,0;-#.##0", 1500000) == ("scale", 1000))
check("cond scale italian unit label honest",
      core.conditional_format_issue(
          '[>=1000000]#.##0." mila";#.##0', 1500000) is None
      and core.conditional_format_issue(
          "#.##0.", 1500000) is None)
check("italian decimals are not scaling",
      core.conditional_format_issue(
          "[>100]#.##0,00;#.##0", 1500000) is None
      and core.conditional_format_issue(
          "[>0]0,00;0", 1500) is None
      and core.conditional_format_issue(
          "[>0]0.00;0", 1500) is None)
# 0.22.1 field fix: "1.500 mila" readable in a 19.1 mm column
# must not be flagged ###; sheet 38 narrow still flags
cells_n = {("S", 7, 1): dict(C(1500000), text="1.500 mila")}
check("narrow unit label readable quiet",
      run(cells_n, [], {"col_widths": {("S", 1): 1910},
                        "cell_font_heights": {("S", 7, 1): 11}})
      == [], str(run(cells_n, [], {"col_widths": {("S", 1): 1910}})))
cells_n = {("S", r, 1): dict(C(1234567.89), text="1.234.567,89")
           for r in range(2, 7)}
check("narrow sheet38 still flags",
      run(cells_n, [], {"col_widths": {("S", 1): 800}}) == [
          ("INFO", "S!B3", "colonna troppo stretta (###)")],
      str(run(cells_n, [], {"col_widths": {("S", 1): 800}})))
check("plain formats quiet",
      core.conditional_format_issue("#,##0.00", 1500000) is None
      and core.conditional_format_issue("General", 5) is None
      and core.conditional_format_issue("DD/MM/YYYY", 45658) is None)

# sub 7 through analyse: scale Sospetto, hide-now only 44 sub 1
cells = {("S", 2, 1): C(1500000), ("S", 3, 1): C(500),
         ("S", 4, 1): C(1500), ("S", 5, 1): C(50)}
fmts = [(("S", 2, 1), "[>=1000000]#,##0,;#,##0"),
        (("S", 3, 1), '[>1000]"";#,##0'),
        (("S", 4, 1), '[>1000]"";#,##0'),
        (("S", 5, 1), "[>100]#,##0;[>200]0.00;#,##0")]
got = run(cells, fmts)
check("sub7 scale+hide-future+never, hide-now sub1 only", got == [
    ("SOSPETTO", "S!B5", "formato che nasconde il valore"),
    ("SOSPETTO", "S!B3", "formato che scala il valore"),
    ("SOSPETTO", "S!B4", "formato che nasconderà il valore"),
    ("SOSPETTO", "S!B6", "sezione di formato mai applicabile")],
    str(got))
# colour-only conditional column: silence
cells = {("S", r, 1): C(100 * r) for r in range(2, 7)}
fmts = [((("S", r, 1)), "[RED][>100]#,##0;#,##0")
        for r in range(2, 7)]
check("sub7 colour column quiet", run(cells, fmts) == [],
      str(run(cells, fmts)))

# --- sub 8 truncated text ---
LONG = "Pagamento fornitore dicembre 2026"
def text_cells(neighbour=True, wrapped=False):
    cells = {("S", 2, 1): C(LONG, "TEXT")}
    if neighbour:
        cells[("S", 2, 2)] = C(1234)
    extra = {
        "col_widths": {("S", 1): 2200, ("S", 2): 2200},
        "cell_font_heights": {("S", 2, 1): 11},
        "text_layout": {("S", 2, 1): {
            "wrapped": wrapped, "shrink": False,
            "justify": "STANDARD"}},
        "row_heights": {("S", 2): 450},
        "row_optimal": set(),
    }
    return cells, extra
cells, extra = text_cells()
check("sub8 truncated Sospetto", run(cells, [], extra) == [
    ("SOSPETTO", "S!B3", "testo troncato")], str(run(cells, [], extra)))
cells, extra = text_cells(neighbour=False)
check("sub8 spill into empty neighbour quiet",
      run(cells, [], extra) == [], str(run(cells, [], extra)))
cells, extra = text_cells()
extra["text_layout"][("S", 2, 1)]["shrink"] = True
check("sub8 shrink-to-fit quiet", run(cells, [], extra) == [])
cells, extra = text_cells()
extra["col_widths"][("S", 1)] = 9000
check("sub8 wide column quiet", run(cells, [], extra) == [])
cells, extra = text_cells()
extra["text_layout"] = {}
check("sub8 extraction missing: silent degradation",
      run(cells, [], extra) == [])
cells, extra = text_cells(wrapped=True)
check("sub8 wrap row too short Info", run(cells, [], extra) == [
    ("INFO", "S!B3", "testo troncato")], str(run(cells, [], extra)))
cells, extra = text_cells(wrapped=True)
extra["row_heights"][("S", 2)] = 1400
check("sub8 wrap tall row quiet", run(cells, [], extra) == [])
cells, extra = text_cells(wrapped=True)
extra["row_optimal"] = {("S", 2)}
check("sub8 wrap optimal height quiet", run(cells, [], extra) == [])
cells, extra = text_cells()
cells[("S", 2, 1)] = C("short label", "TEXT")
check("sub8 short text quiet", run(cells, [], extra) == [])
cells, extra = text_cells()
cells[("S", 2, 1)] = dict(C(LONG, "TEXT"), merged=True)
check("sub8 merged quiet", run(cells, [], extra) == [])

# --- sub 9 font family/size minority, numeric column ---
cells = {("S", r, 1): C(100 * r) for r in range(2, 7)}
fmts = [((("S", r, 1)), "#,##0.00") for r in range(2, 7)]
fonts = {"cell_fonts": [((("S", r, 1)), ("Calibri", 11))
                        for r in range(2, 6)] +
         [(("S", 6, 1), ("Arial", 14))]}
check("sub9 font minority Info", run(cells, fmts, fonts) == [
    ("INFO", "S!B7", "carattere incoerente nella colonna")],
    str(run(cells, fmts, fonts)))
fonts = {"cell_fonts": [((("S", r, 1)), ("Calibri", 11))
                        for r in range(2, 7)]}
check("sub9 uniform quiet", run(cells, fmts, fonts) == [])
fonts = {"cell_fonts": [((("S", r, 1)),
                         ("Calibri", 11) if r < 5 else ("Arial", 11))
                        for r in range(2, 7)]}
check("sub9 balanced quiet", run(cells, fmts, fonts) == [])
# header in another font does not vote / is not flagged
cells_h = dict(cells)
cells_h[("S", 0, 1)] = C("value", "TEXT")
fonts_h = {"cell_fonts": [(("S", 0, 1), ("Arial", 16))] +
           [((("S", r, 1)), ("Calibri", 11)) for r in range(2, 7)]}
check("sub9 header quiet", run(cells_h, fmts, fonts_h) == [],
      str(run(cells_h, fmts, fonts_h)))
# mostly-text column: numeric minority is not censused
cells_t = {("S", r, 1): C(f"label number {r}", "TEXT")
           for r in range(2, 7)}
cells_t.update({("S", r, 1): C(100 * r) for r in range(7, 12)})
fonts_t = {"cell_fonts": [((("S", r, 1)), ("Calibri", 11))
                          for r in range(7, 11)] +
           [(("S", 11, 1), ("Arial", 14))]}
check("sub9 text column quiet", run(cells_t, [], fonts_t) == [],
      str(run(cells_t, [], fonts_t)))
# dedup: style minority + font minority same cell, one row
extra = dict(fonts)
extra = {"cell_fonts": [((("S", r, 1)), ("Calibri", 11))
                        for r in range(2, 6)] +
         [(("S", 6, 1), ("Arial", 14))],
         "cell_styles": [((("S", r, 1)), "DataStyle")
                         for r in range(2, 6)] +
         [(("S", 6, 1), "OtherStyle")]}
got = run(cells, fmts, extra)
check("sub9+style one row", got == [
    ("INFO", "S!B7", "stile cella incoerente nella colonna")],
    str(got))
# extraction source carries the new properties defensively
src = open(os.path.join(HERE, "extension", "python",
                        "calc_inspector.py"), encoding="utf-8").read()
check("extraction new props",
      '"CharFontName"' in src and '"IsTextWrapped"' in src
      and '"ShrinkToFit"' in src and '"HoriJustify"' in src
      and '"cell_fonts"' in src and '"text_layout"' in src
      and '"row_heights"' in src)

# i18n parity + categories
check("i18n parity 287", len({len(v) for v in STRINGS.values()}) == 1
      and len(STRINGS["it"]) == 287,
      str({k: len(v) for k, v in STRINGS.items()}))
for lang in STRINGS:
    for key, cat in (("kind_cond_format_scale", "condformat"),
                     ("kind_cond_format_hide", "condformat"),
                     ("kind_cond_format_never", "condformat"),
                     ("kind_text_truncated", "formatting"),
                     ("kind_font_inconsistent", "formatting")):
        check(f"cat {lang} {key}",
              core._category_for(STRINGS[lang][key], lang) == cat)
# test sheets 45-47 separate per fix (repo root only)
ods = os.path.join(HERE, "file-test-readme.ods")
if os.path.exists(ods):
    content = zipfile.ZipFile(ods).read("content.xml").decode()
    for sheet in ("45-Cond-format-45-7", "46-Truncated-45-8",
                  "47-Font-45-9"):
        check(f"sheet {sheet}", sheet in content)
print("FAILURES:", fails)
sys.exit(1 if fails else 0)
