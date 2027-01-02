"""0.23.0 point 46: reorganised category filter."""
import os, sys
HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(HERE, "extension", "python"))
import inspector_core as core
from i18n import STRINGS, tr
fails = []
def check(n, c, d=""):
    print(("OK  " if c else "FAIL"), n, d)
    if not c: fails.append(n)

EXPECTED = ("errors", "formulas", "data", "formatting",
            "condformat", "names", "links", "structure",
            "performance")
check("category order", core.CATEGORIES == EXPECTED,
      str(core.CATEGORIES))
check("no other category", "other" not in core.CATEGORIES)

# complete explicit coverage: every kind_* assigned, none extra
kinds = {k for k in STRINGS["it"] if k.startswith("kind_")}
check("75 kinds", len(kinds) == 75, str(len(kinds)))
check("coverage 75/75", set(core._KIND_CATEGORY) == kinds,
      str(sorted(kinds ^ set(core._KIND_CATEGORY))))
check("all assigned categories valid",
      set(core._KIND_CATEGORY.values()) <= set(EXPECTED),
      str(set(core._KIND_CATEGORY.values())))

# key assignments, identical in every language
KEY = {
    "kind_formatting_beyond": "formatting",
    "kind_format_hides": "formatting",
    "kind_invisible_cell": "formatting",
    "kind_font_inconsistent": "formatting",
    "kind_text_truncated": "formatting",
    "kind_cond_format_scale": "condformat",
    "kind_cond_format_hide": "condformat",
    "kind_cond_format_never": "condformat",
    "kind_merged_in_data": "structure",
    "kind_hidden_sheet_dep": "structure",
    "kind_unlocked_cells": "structure",
    "kind_dup_key": "data",
    "kind_invalid_data": "data",
    "kind_magic_number": "formulas",
    "kind_error_value": "errors",
    "kind_named_broken": "names",
    "kind_external_link": "links",
}
for lang in STRINGS:
    for key, cat in KEY.items():
        check(f"cat {lang} {key}",
              core._category_for(
                  tr(lang, key, fn="SUM", side="x",
                     what=tr(lang, "cond_format")), lang) == cat)

# every kind resolves to its explicit category in every language
for lang in STRINGS:
    for key in sorted(kinds):
        got = core._category_for(
            tr(lang, key, fn="SUM", side="x",
               what=tr(lang, "cond_format")), lang)
        if got != core._KIND_CATEGORY[key]:
            check(f"resolve {lang} {key}", False,
                  f"{got} != {core._KIND_CATEGORY[key]}")

# error cause/propagated rows are category errors, action preserved
ext = {"formula": "='file:///x.ods'#$Sheet1.A1", "text": "Err:540",
       "value": 0, "type": "FORMULA", "error": 540}
lines = core.grouped_report({("S", 2, 1): ext}, {}, {}, {}, lang="it")
cause = [l for l in lines if l.get("section") == ""
         and l.get("cat") == "ERRORE"]
check("error rows category errors",
      bool(cause) and all(l.get("category") == "errors"
                          for l in cause), str(cause))
check("error row links action kept",
      any(l.get("action") == "links" for l in cause))

# performance rows are category performance, never formulas
cells = {("S", 0, 0): {"formula": "=NOW()", "text": "1",
                       "value": 1, "type": "FORMULA", "error": 0},
         ("S", 1, 0): {"formula": "=A1+1", "text": "2",
                       "value": 2, "type": "FORMULA", "error": 0}}
perf = core.performance_report(cells, {}, {}, {}, lang="it")
prows = [l for l in perf if l.get("cat") == "PRESTAZIONI"
         and l.get("section") == ""]
check("performance rows exist", bool(prows), str(len(prows)))
check("performance rows category performance",
      all(l.get("category") == "performance" for l in prows),
      str({l.get("category") for l in prows}))

# point 46 field fix: empty cells with direct formatting stay
# on the Performance tab (cat PRESTAZIONI, click selects for
# Ctrl+M) but filter under Formatting, where the user looks
extra = {"formatting_empty": {"S": (150, ("S", 5, 2),
         [(5, 2, 20, 4, 48)], [(5, 2, 20, 4)])}}
perf = core.performance_report({}, {}, {}, extra, lang="it")
frow = [l for l in perf if "formattazione diretta" in l.get("text", "")]
check("direct formatting row exists", len(frow) == 1, str(perf))
check("direct formatting cat PRESTAZIONI",
      bool(frow) and frow[0].get("cat") == "PRESTAZIONI")
check("direct formatting category formatting",
      bool(frow) and frow[0].get("category") == "formatting",
      str(frow[0].get("category") if frow else None))
check("direct formatting select_all kept",
      bool(frow) and frow[0].get("select_all") is True
      and frow[0].get("ranges") == [(5, 2, 20, 4)])

# UI category list order + i18n parity and labels
src = open(os.path.join(HERE, "extension", "python",
                        "calc_inspector.py"), encoding="utf-8").read()
check("ui category order",
      'self.categories = ["errors", "formulas", "data", "formatting",'
      in src and '"performance"]' in src)
check("i18n parity 287",
      len({len(v) for v in STRINGS.values()}) == 1
      and len(STRINGS["it"]) == 287,
      str({k: len(v) for k, v in STRINGS.items()}))
for lang in STRINGS:
    for key in ("cat_errors", "cat_formatting", "cat_performance"):
        check(f"i18n {lang} {key}", bool(STRINGS[lang].get(key)))
    check(f"i18n {lang} no cat_other", "cat_other" not in STRINGS[lang])

print("FAILURES:", fails)
sys.exit(1 if fails else 0)
