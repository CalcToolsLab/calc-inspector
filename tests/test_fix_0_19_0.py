"""0.19.0: 44 sub 3/10/2/5/4 format heuristics, column context."""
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
def kinds(cells, formats, lang="it"):
    r = core.analyse(cells, {}, {}, {"formats": formats}, lang=lang)
    return [(x[1], x[2]) for x in r]

# helpers
check("decimals grouping it", core.decimals_shown("#.##0,00") == 2)
check("decimals grouping en", core.decimals_shown("#,##0.00") == 2)
check("decimals integer grouping", core.decimals_shown("#,##0") == 0)
check("decimals general", core.decimals_shown("General") is None)
check("currency bracket", core.currency_of_format("[$$-409]#,##0.00") == "$")
check("currency quoted", core.currency_of_format('#.##0,00 "€"') == "€")
check("currency none", core.currency_of_format("#.##0,00") is None)
check("percent fmt", core.is_percent_format("0.00%")
      and not core.is_percent_format('0.00"%"'))
check("text fmt", core.is_text_format("@")
      and not core.is_text_format("0.00"))

# sub 3 percent: B6=22 as % double, B7=0.15 plain missing
cells = {("S", r, 1): C(v) for r, v in
         [(2, .1), (3, .22), (4, .05), (5, 22), (6, .15)]}
fmts = [(("S", r, 1), "0.00%") for r in range(2, 6)] + \
       [(("S", 6, 1), "General")]
got = kinds(cells, fmts)
check("sub3 double+missing", got == [("S!B6", "percentuale sospetta"),
      ("S!B7", "percentuale sospetta")], str(got))

# field sheet30: B7 default style -> empty FormatString kept as General
cells = {("S", r, 1): C(v) for r, v in
         [(2, .1), (3, .22), (4, .05), (5, 22), (6, .15)]}
fmts = [(("S", r, 1), "0.00%") for r in range(2, 6)] + [(("S", 6, 1), "")]
check("sub3 missing empty fmt", ("S!B7", "percentuale sospetta") in kinds(cells, fmts), str(kinds(cells, fmts)))
src = open(os.path.join(HERE, "extension", "python", "calc_inspector.py")).read()
check("sub3 extraction keeps default fmt", 'fmt_cache[num_fmt] or "General"' in src)


# field sheets 30/34 again: plain cell absent from formats entirely
cells = {("S", r, 1): C(v) for r, v in [(2,.1),(3,.22),(4,.05),(5,22),(6,.15)]}
check("sub3 plain absent from formats", ("S!B7","percentuale sospetta") in kinds(cells,[ (("S",r,1),"0.00%") for r in range(2,6)]), str(kinds(cells,[ (("S",r,1),"0.00%") for r in range(2,6)])))
cells = {("S", r, 1): C(v) for r, v in [(2,45658),(3,45659),(4,45660),(5,45661)]}
check("sub4 plain absent from formats", ("S!B6","data/numero seriale travestito") in kinds(cells,[ (("S",r,1),"DD/MM/YYYY") for r in range(2,5)]))
check("extraction General fallback", 'extra["formats"].append(\n                            ((name, r, c), "General"))' in src)

# uniform big percents: no flag (legit >100% column)
cells = {("S", r, 1): C(v) for r, v in
         [(2, 15), (3, 22), (4, 30), (5, 45)]}
check("sub3 uniform big no flag",
      kinds(cells, [(("S", r, 1), "0.00%") for r in range(2, 6)]) == [])
# lone percent cell: no column context, no flag
check("sub3 lone no flag",
      kinds({("S", 2, 1): C(22)}, [(("S", 2, 1), "0.00%")]) == [])

# sub 10 currency: $ in € column, plain amount missing symbol
cells = {("S", r, 1): C(v) for r, v in
         [(2, 100), (3, 200), (4, 300), (5, 400), (6, 50), (7, 60)]}
fmts = [(("S", r, 1), '#.##0,00 "€"') for r in range(2, 6)] + \
       [(("S", 6, 1), "[$$-409]#,##0.00"), (("S", 7, 1), "#.##0,00")]
got = kinds(cells, fmts)
check("sub10 mixed+missing", got == [("S!B7", "valuta mista nella colonna"),
      ("S!B8", "valuta mista nella colonna")], str(got))
# balanced two currencies: no dominant, no flag
cells = {("S", r, 1): C(100) for r in range(2, 6)}
fmts = [(("S", 2, 1), '#.##0,00 "€"'), (("S", 3, 1), '#.##0,00 "€"'),
        (("S", 4, 1), "[$$-409]#,##0.00"),
        (("S", 5, 1), "[$$-409]#,##0.00")]
check("sub10 balanced no flag", kinds(cells, fmts) == [])

# sub 2 rounding: hidden precision + shown-as-zero
cells = {("S", r, 1): C(v) for r, v in
         [(2, 100), (3, 200), (4, 300), (5, 400),
          (6, 123.456), (7, 0.004)]}
got = kinds(cells, [(("S", r, 1), "#.##0,00") for r in range(2, 8)])
check("sub2 rounding+zero", got == [
      ("S!B7", "arrotondamento visivo fuorviante"),
      ("S!B8", "arrotondamento visivo fuorviante")], str(got))
# uniformly inexact column (formula amounts): no flag
cells = {("S", r, 1): C(v) for r, v in
         [(2, 100.111), (3, 200.222), (4, 300.333), (5, 400.444)]}
check("sub2 uniform inexact no flag",
      kinds(cells, [(("S", r, 1), "#.##0,00")
                    for r in range(2, 6)]) == [])
# shown-as-zero alone still flags (deterministic)
got = kinds({("S", 2, 1): C(0.004)}, [(("S", 2, 1), "0.00")])
check("sub2 zero alone", len(got) == 1, str(got))

# sub 5 number as text: @ format in numeric column, no generic dup
cells = {("S", r, 1): C(v) for r, v in [(2, 100), (3, 200), (4, 300)]}
cells[("S", 5, 1)] = C("150,00", "TEXT")
fmts = [(("S", r, 1), "#.##0,00") for r in range(2, 5)] + \
       [(("S", 5, 1), "@")]
got = kinds(cells, fmts)
check("sub5 text format", got == [
      ("S!B6", "numero come testo fuori dalle somme")], str(got))
# column rule without format entry still specific, not silent
got = kinds(cells, fmts[:3])
check("sub5 column rule", got == [
      ("S!B6", "numero come testo fuori dalle somme")], str(got))
# lone numeric label: generic finding only
got = kinds({("S", 2, 1): C("123", "TEXT")}, [])
check("sub5 lone generic", got == [("S!B3", "numero memorizzato come testo")],
      str(got))

# sub 4 serial in date column + amount shown as date
cells = {("S", r, 1): C(v) for r, v in
         [(2, 45658), (3, 45659), (4, 45660), (5, 45661)]}
cells.update({("S", r, 3): C(v) for r, v in
              [(2, 1000), (3, 2000), (4, 3000), (5, 4000),
               (6, 45000)]})
fmts = [(("S", r, 1), "DD/MM/YYYY") for r in range(2, 5)] + \
       [(("S", 5, 1), "General")] + \
       [(("S", r, 3), '#.##0,00 "€"') for r in range(2, 6)] + \
       [(("S", 6, 3), "DD/MM/YYYY")]
got = kinds(cells, fmts)
check("sub4 serial+amount-date", got == [
      ("S!B6", "data/numero seriale travestito"),
      ("S!D7", "data/numero seriale travestito")], str(got))
# plain serial alone / uniform dates: no flag
check("sub4 lone serial no flag",
      kinds({("S", 2, 1): C(45658)}, [(("S", 2, 1), "General")]) == [])
cells = {("S", r, 1): C(45658 + r) for r in range(2, 6)}
check("sub4 uniform dates no flag",
      kinds(cells, [(("S", r, 1), "DD/MM/YYYY")
                    for r in range(2, 6)]) == [])

# i18n parity + categories in every language
check("i18n parity", len({len(v) for v in STRINGS.values()}) == 1,
      str({k: len(v) for k, v in STRINGS.items()}))
for lang in STRINGS:
    for key in ("kind_percent_suspect", "kind_currency_mixed",
                "kind_rounding_display", "kind_number_text_format",
                "kind_date_serial"):
        check(f"cat {lang} {key}",
              core._category_for(STRINGS[lang][key], lang) == "formatting")
        check(f"i18n {lang} {key}", bool(STRINGS[lang].get(key)))

# extraction includes numeric-looking text cells (sub 5)
src = open(os.path.join(HERE, "extension", "python",
                        "calc_inspector.py"), encoding="utf-8").read()
check("extraction text formats", "NUMBER_RE.match" in src)

# test sheets 30-34 separate per fix (repo root only)
ods = os.path.join(HERE, "file-test-readme.ods")
if os.path.exists(ods):
    content = zipfile.ZipFile(ods).read("content.xml").decode()
    for sheet in ("30-Percent-44-3", "31-Currency-44-10",
                  "32-Rounding-44-2", "33-Number-text-44-5",
                  "34-Date-serial-44-4"):
        check(f"sheet {sheet}", sheet in content)

# field 0.19.1 diag fmt=5/9 plain=0: default cells DO carry a
# format entry, named "Standard" in LibreOffice; is_date_format
# matched its final D, censusing plain cells as dates, so sub 3
# B7 and sub 4 B6 were never flagged.
check("Standard not date", not core.is_date_format("Standard")
      and not core.is_date_format("General")
      and core.is_date_format("DD/MM/YYYY"))
cells = {("S", r, 1): C(v) for r, v in [(2,.1),(3,.22),(4,.05),(5,22),(6,.15)]}
fmts = [(("S",r,1),"0.00%") for r in range(2,6)] + [(("S",6,1),"Standard")]
check("sub3 B7 Standard fmt", kinds(cells, fmts) == [
      ("S!B6", "percentuale sospetta"),
      ("S!B7", "percentuale sospetta")], str(kinds(cells, fmts)))
cells = {("S", r, 1): C(v) for r, v in [(2,45658),(3,45659),(4,45660),(5,45661)]}
cells.update({("S", r, 3): C(v) for r, v in
              [(2,1000),(3,2000),(4,3000),(5,4000),(6,45000)]})
fmts = [(("S",r,1),"DD/MM/YYYY") for r in range(2,5)] + \
       [(("S",5,1),"Standard")] + \
       [(("S",r,3),'#.##0,00 "€"') for r in range(2,6)] + \
       [(("S",6,3),"DD/MM/YYYY")]
check("sub4 B6 Standard fmt", kinds(cells, fmts) == [
      ("S!B6", "data/numero seriale travestito"),
      ("S!D7", "data/numero seriale travestito")], str(kinds(cells, fmts)))
check("no diag left", "diag 0.19" not in open(os.path.join(
      HERE, "extension", "python", "inspector_core.py")).read())
print("FAILURES:", fails)
sys.exit(1 if fails else 0)
