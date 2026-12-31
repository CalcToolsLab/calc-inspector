"""0.15.5: points 36-37.

36: red negative amounts ([RED]-#.##0,00) and 0,00 in the
same format were reported as anomalous dates because the old
is_date check searched [YMD] in the raw format string and
matched the D of RED. Only date-formatted cells count now:
UNO Type DATE bit first, else a parse that ignores quoted
text and bracket sections.
37: performance "empty cells with direct formatting" says
where: first cell clickable, largest ranges with counts.
"""
import os, sys
HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(HERE, "extension", "python"))
import inspector_core as ic
fails = []
def check(n, c, d=""):
    print(("OK  " if c else "FAIL"), n, d)
    if not c:
        fails.append(n)

# --- 36: format classification ---
# amounts: never dates, whatever the colour/section spelling
for fmt in ("[RED]-#.##0,00", "[RED]\\-#,##0.00",
            "#.##0,00;[RED]-#.##0,00", "#.##0,00 [$€-x-euro]",
            "[$$-409]#,##0.00;[RED]-[$$-409]#,##0.00",
            "0,00", "General", "0.00E+00", "0%", "@",
            '#.##0,00 "days"', "HH:MM:SS", "[HH]:MM"):
    check(f"not date: {fmt}", not ic.is_date_format(fmt))
# true dates
for fmt in ("DD/MM/YYYY", "YYYY-MM-DD", "MM/DD/YY",
            "DD/MM/YYYY HH:MM", "GG/MM/AAAA", "D MMMM YYYY",
            "DDD DD MMM YY"):
    check(f"date: {fmt}", ic.is_date_format(fmt))
# UNO Type decides when present (DATE=2, DATETIME=6,
# CURRENCY=8, NUMBER=16, DEFINED=1 ORed in)
check("type currency+defined not date",
      not ic.is_date_format("[RED]-#.##0,00", 8 | 1))
check("type number not date",
      not ic.is_date_format("#.##0,00", 16))
check("type date", ic.is_date_format("DD/MM/YYYY", 2))
check("type datetime", ic.is_date_format("DD/MM/YYYY HH:MM", 6))
check("type date+defined", ic.is_date_format("YYYY-MM-DD", 2 | 1))
check("type time not date", not ic.is_date_format("HH:MM", 4))

# --- 36: analysis on the field case ---
def cell(value, text, is_date):
    return {"formula": "", "text": text, "value": value,
            "type": "VALUE", "error": 0, "is_date": is_date,
            "merged": False}
cells = {
    # amounts in red-negative format: is_date False now
    ("Case", 2, 2): cell(-426.81, "-426,81",
                         ic.is_date_format("[RED]-#.##0,00", 9)),
    ("Case", 3, 2): cell(0, "0,00",
                         ic.is_date_format("[RED]-#.##0,00", 9)),
    ("Case", 4, 2): cell(-1000, "-1.000,00",
                         ic.is_date_format("[RED]-#.##0,00", 9)),
    # true anomalous dates, date-formatted
    ("Case", 2, 0): cell(-40177, "1850-01-01",
                         ic.is_date_format("YYYY-MM-DD", 2)),
    ("Case", 4, 0): cell(84006, "2200-01-01",
                         ic.is_date_format("YYYY-MM-DD", 2)),
    # a normal date stays quiet
    ("Case", 5, 0): cell(46000, "2025-12-20",
                         ic.is_date_format("DD/MM/YYYY", 2)),
}
probs = ic.analyse(cells, {}, set(), {})
dates = [p for p in probs if p[2] == "data anomala"]
check("only the 2 true anomalous dates",
      sorted(p[1] for p in dates) == ["Case!A3", "Case!A5"],
      str([(p[1], p[3]) for p in dates]))

# --- 37: where are the empty formatted cells? ---
extra = {"formatting_empty": {
    "Case": (316, ("Case", 4, 0),
             [(4, 0, 40, 3, 140), (50, 5, 90, 8, 120),
              (100, 0, 110, 4, 56)])}}
lines = ic.performance_report(cells, {}, set(), extra)
perf = [l for l in lines if "316" in l["text"]]
check("perf line present, first cell clickable",
      len(perf) == 1 and perf[0]["node"] == ("Case", 4, 0),
      str(perf))
check("perf line names first cell and ranges with counts",
      perf and perf[0]["text"].startswith("Case!A5 — ")
      and "A5:D41 (140)" in perf[0]["text"]
      and "F51:I91 (120)" in perf[0]["text"]
      and "A101:E111 (56)" in perf[0]["text"],
      perf[0]["text"] if perf else "")
# old extra shape (no ranges) still works, first cell shown
extra_old = {"formatting_empty": {"S": (250, ("S", 0, 5))}}
lines = ic.performance_report(cells, {}, set(), extra_old)
perf = [l for l in lines if "250" in l["text"]]
check("old shape: first cell in text, node set",
      len(perf) == 1 and perf[0]["text"].startswith("S!F1 — ")
      and perf[0]["node"] == ("S", 0, 5), str(perf))
# every language renders the detail
for lang in ("it", "en", "fr", "es", "de"):
    lines = ic.performance_report(cells, {}, set(), extra,
                                  lang=lang)
    perf = [l for l in lines if "316" in l["text"]]
    check(f"detail renders {lang}",
          bool(perf) and "A5:D41 (140)" in perf[0]["text"]
          and "{" not in perf[0]["text"],
          perf[0]["text"] if perf else "")

print("FAILURES:", fails)
sys.exit(1 if fails else 0)
