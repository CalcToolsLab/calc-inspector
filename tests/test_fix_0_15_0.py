#!/usr/bin/env python3
"""Fixes 19-32 (0.15.0) pure-core tests. FAILURES: [] expected."""
import os
import sys

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(HERE, "extension", "python"))
import inspector_core as ic
from i18n import STRINGS

fails = []


def check(name, cond, detail=""):
    print(("OK  " if cond else "FAIL"), name, detail if not cond else "")
    if not cond:
        fails.append(name)


def cell(formula="", text="", value=0, typ="VALUE", error=0):
    return {"formula": formula, "text": text, "value": value,
            "type": typ, "error": error}


# i18n parity 5 languages
langs = sorted(STRINGS)
base = set(STRINGS["it"])
check("i18n parity", all(set(STRINGS[l]) == base for l in langs),
      str({l: sorted(base ^ set(STRINGS[l])) for l in langs}))

# 22 unknown function + 23 circular cause notes on grouped row
cells = {
    ("S", 0, 0): cell("=filter(A1:A2;B1:B2)", "#NAME?", 0, "FORMULA", 525),
    ("S", 1, 0): cell("=SUM(A1:A3)", "Err:522", 0, "FORMULA", 522),
    ("S", 2, 0): cell("=G1#", "Err:509", 0, "FORMULA", 509),
    ("S", 0, 6): cell("=RANDARRAY(10;1;1;100;1)", "42", 42, "FORMULA"),
    ("S", 3, 0): cell("=A3#", "Err:509", 0, "FORMULA", 509),
}
lines = ic.grouped_report(cells, {}, set(), {})
texts = [l["text"] for l in lines if l.get("section") == ""]
check("22 unknown function note",
      any("nome di funzione non definito" in t for t in texts), str(texts))
check("23 circular note",
      any("riferimento circolare" in t for t in texts), str(texts))
check("24 spill valid note, no doubt suspect for G1#",
      any("array dinamici" in t for t in texts)
      and not any("G1#" in t and "dubbio" in t for t in texts),
      str(texts))

# 25 index/spill error+s suspect dedupe (templated kind)
cells = {
    ("S", 2, 0): cell("", "10", 10),
    ("S", 3, 0): cell("", "20", 20),
    ("S", 2, 2): cell("=INDEX(A3:A4;99)", "#REF!", 0, "FORMULA", 524),
    ("S", 14, 2): cell("=A3#", "Err:509", 0, "FORMULA", 509),
}
probs = ic.analyse(cells, {}, set(), {})
check("25 no suspect duplicates of error cells",
      not any(p[0] == "SOSPETTO" and p[4] in (("S", 2, 2), ("S", 14, 2))
              for p in probs), str(probs))

# 26 hidden inventory lists + where
extra = {"hidden_inventory": {"S": (1, 0, 1, 0, ("S", 4, 0),
                                     [4], [2])}}
probs = ic.analyse({("S", 0, 0): cell("", "1", 1)}, {}, set(), extra)
inv = [p for p in probs if "nascoste nel foglio" in p[2]]
check("26 hidden rows/cols listed",
      inv and inv[0][1] == "S!A5" and "5" in inv[0][3]
      and "C" in inv[0][3], str(probs))

# 27 broken cond/validation ranges propagate to grouped lines
extra = {"cond_formats": [("S", "", "#REF!>0", [(2, 0, 4, 0)])],
         "validations": [("S", "C3", "#REF!>0", [(2, 2, 2, 2)])]}
lines = ic.grouped_report({("S", 0, 0): cell("", "1", 1)}, {}, set(), extra)
check("27 ranges on grouped lines",
      any(l.get("ranges") == [("S", 2, 0, 4, 0)] for l in lines)
      and any(l.get("ranges") == [("S", 2, 2, 2, 2)] for l in lines),
      str(lines))

# 28/29 unlocked where + cells
extra = {"unlocked": {"S": {"cells": [("S", 1, 1), ("S", 0, 1)],
                             "formulas": [("S", 2, 1)]}}}
probs = ic.analyse({("S", 0, 0): cell("", "1", 1)}, {}, set(), extra)
unl = [p for p in probs if "sbloccate" in p[2]]
check("28 unlocked where first cell +N",
      any(p[1] == "S!B1 +1" for p in unl)
      and any(p[1] == "S!B3" for p in unl), str(unl))
check("29 unlocked cells list",
      any(len(p) > 5 and len(p[5]) == 2 for p in unl), str(unl))

# 30 conditional complementary/never/shadowed (core, correct ops)
cells = {}
for i, v in enumerate([50, 80, 120, 150, 90, 110, 70, 130, 60, 100]):
    cells[("C", 2 + i, 0)] = cell("", str(v), v)
for i in range(10):
    cells[("C", 2 + i, 2)] = cell("", str(i + 1), i + 1)
for i, v in enumerate([60, 70, 120, 130, 80, 90, 140, 55, 65, 75]):
    cells[("C", 2 + i, 4)] = cell("", str(v), v)
rules = [
    {"sheet": "C", "ranges": [(2, 0, 11, 0)], "formula": ">100", "style": "a"},
    {"sheet": "C", "ranges": [(2, 0, 11, 0)], "formula": "<=100", "style": "b"},
    {"sheet": "C", "ranges": [(2, 2, 11, 2)], "formula": ">1000", "style": "c"},
    {"sheet": "C", "ranges": [(2, 4, 11, 4)], "formula": ">50", "style": "a"},
    {"sheet": "C", "ranges": [(4, 4, 7, 4)], "formula": ">100", "style": "b"},
]
probs = ic.analyse(cells, {}, set(), {"cond_rules": rules})
kinds = [p[2] for p in probs]
check("30 complementary+never+shadowed",
      any("complementari" in k for k in kinds)
      and any("mai vera" in k for k in kinds)
      and any("oscurata" in k for k in kinds), str(probs))
check("27 cond ranges attached",
      all(len(p) > 6 and p[6] for p in probs), str(probs))

# 31 volatile cascade: no Info duplicate; repeated lists cells
cells = {
    ("P", 2, 3): cell("=TODAY()", "1", 1, "FORMULA"),
    ("P", 3, 3): cell("=D3+1", "2", 2, "FORMULA"),
    ("P", 4, 3): cell('=VLOOKUP("A";A1:B100;2;FALSE())', "1", 1, "FORMULA"),
    ("P", 5, 3): cell('=VLOOKUP("A";A1:B100;2;FALSE())', "1", 1, "FORMULA"),
    ("P", 6, 3): cell('=VLOOKUP("A";A1:B100;2;FALSE())', "1", 1, "FORMULA"),
}
probs = ic.analyse(cells, {}, set(), {})
check("31 volatile Info suppressed with cascade",
      not any("volatile" in p[2] for p in probs), str(probs))
perf = ic.performance_report(cells, {}, set(), {})
rep = [l for l in perf if "ripetuta" in l.get("text", "")]
check("31 repeated lists involved cells",
      rep and "P!D5" in rep[0]["text"] and "P!D7" in rep[0]["text"]
      and len(rep[0].get("cells") or []) == 3, str(rep))
check("31 perf volatile present",
      any("volatile" in l.get("text", "") for l in perf), str(perf))

# 19 formatting beyond where = first cell
extra = {"formatting_beyond": {"S": (55, 23, 17, ("S", 19, 7))}}
probs = ic.analyse({("S", 0, 0): cell("", "1", 1)}, {}, set(), extra)
check("19 beyond row first cell",
      any(p[1] == "S!H20" and "55" in p[3] for p in probs), str(probs))

print("FAILURES:", fails)
sys.exit(1 if fails else 0)
