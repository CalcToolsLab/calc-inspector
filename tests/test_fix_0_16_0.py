"""0.16.0: point 39 - click selects all empty formatted cells.

Clicking an empty-formatted finding (Performance near the data,
formatting beyond the data) selects exactly those cells together
so the user can press Ctrl+M. Read-only: selection only, no
automatic cleanup. Critical invariant: a content cell is never
inside the selection, or Ctrl+M would strip its formatting too.
"""
import os, sys, textwrap, time
HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(HERE, "extension", "python"))
import inspector_core as ic
from i18n import STRINGS, tr
# no pyuno here: exec only the pure formatting functions
_src = open(os.path.join(HERE, "extension", "python",
                         "calc_inspector.py")).read()
_ns = {}
exec(_src[_src.index("def _coalesce_ranges"):
          _src.index("\ndef extract")], _ns)
counts = _ns["_formatting_counts"]
empty_ranges = _ns["_empty_ranges"]
coalesce = _ns["_coalesce_ranges"]
fails = []
def check(n, c, d=""):
    print(("OK  " if c else "FAIL"), n, d)
    if not c:
        fails.append(n)
def area(rs):
    return sum((r2 - r1 + 1) * (c2 - c1 + 1) for r1, c1, r2, c2 in rs)
def expand(rs):
    return {(r, c) for r1, c1, r2, c2 in rs
            for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)}

# --- near the data: content interleaved in the formatted block ---
# data A1:B10, formatted block A1:E30 direct; content inside it
content = {(r, c) for r in range(50) for c in range(5)}
content |= {(52, 5), (52, 6), (53, 0)}  # stray content in block
beyond, near = counts([(0, 0, 80, 9, "direct", "CellBackColor")],
                      content, 49, 4)
check("near present", near is not None, str(near[:2] if near else None))
sel = near[3]
check("near selection area == empty count", area(sel) == near[0],
      f"{area(sel)} vs {near[0]}")
check("near selection has no content cell",
      not (expand(sel) & content))
# near zone: rows 0..54 (max_r+5), cols 0..6 (max_c+2)
check("near selection == formatted minus content exactly",
      expand(sel) == {(r, c) for r in range(55) for c in range(7)}
      - content)
check("near selection stays in near zone",
      all(r2 <= 54 and c2 <= 6 for _, _, r2, c2 in sel), str(sel))
check("near ranges coalesced (few, not per row)", len(sel) <= 8,
      str(sel))

# --- beyond: L-shaped strips, bbox would swallow the data ---
fr = [(0, 5, 40, 7, "direct", "CellBackColor"),   # right strip
      (30, 0, 60, 2, "style", "ImportedStyle")]   # below strip
beyond, near = counts(fr, {(0, 0), (9, 1)}, 9, 1)
sel = beyond[5]
check("beyond selection area == count", area(sel) == beyond[0],
      f"{area(sel)} vs {beyond[0]}")
check("beyond selection excludes data corner",
      not any(r1 <= 9 and c1 <= 1 for r1, c1, _, _ in sel), str(sel))
check("beyond selection exact union",
      expand(sel) == ({(r, c) for r in range(41) for c in range(5, 8)}
                      | {(r, c) for r in range(30, 61)
                         for c in range(3)}))

# --- whole formatted columns beyond: one range, huge area ---
beyond, _ = counts([(0, 2, 1048575, 4, "style", "ImportedStyle")],
                   {(0, 0), (9, 1)}, 9, 1)
check("whole columns: single selectable range",
      beyond[5] == [(0, 4, 1048575, 4), (15, 2, 1048575, 3)]
      or area(beyond[5]) == beyond[0], str(beyond[5]))
check("whole columns area exact", area(beyond[5]) == beyond[0])

# --- tall near column: no per-row explosion, fast ---
content = {(r, 0) for r in range(0, 100000, 997)}
t0 = time.time()
sel = empty_ranges([(0, 0, 99999, 2)], content)
check("tall column coalesced", len(sel) <= 110, str(sel))
check("tall column area exact",
      area(sel) == 100000 * 3 - len(content))
check("tall column fast", time.time() - t0 < 2,
      f"{time.time() - t0:.2f}s")
check("tall column no content", not (expand(sel[:1]) & content))

# --- checkerboard: every empty cell isolated, still exact ---
content = {(r, c) for r in range(20) for c in range(20)
           if (r + c) % 2 == 0}
sel = empty_ranges([(0, 0, 19, 19)], content)
check("checkerboard exact", expand(sel) ==
      {(r, c) for r in range(20) for c in range(20)} - content)
check("checkerboard singletons", len(sel) == 200, str(len(sel)))

# --- coalesce merges only true neighbours ---
check("coalesce vertical+horizontal",
      coalesce([(0, 0, 0, 2), (1, 0, 1, 2), (0, 3, 1, 3)])
      == [(0, 0, 1, 3)])
check("coalesce keeps gap",
      coalesce([(0, 0, 0, 0), (2, 0, 2, 0)])
      == [(0, 0, 0, 0), (2, 0, 2, 0)])

# --- core: performance line carries ranges + hint, all languages ---
extra = {"formatting_empty": {"Case": (
    316, ("Case", 4, 0), [(4, 0, 40, 3, 140)],
    [("Case", 4, 0, 40, 3), ("Case", 50, 5, 90, 8)])}}
for lang in ("it", "en", "fr", "es", "de"):
    lines = ic.performance_report({}, {}, set(), extra, lang=lang)
    perf = [l for l in lines if "316" in l["text"]]
    check(f"perf select_all+ranges {lang}",
          len(perf) == 1 and perf[0].get("select_all")
          and perf[0].get("ranges") == extra["formatting_empty"]
          ["Case"][3], str(perf))
    check(f"perf hint {lang}",
          perf and tr(lang, "fmt_select_hint") in perf[0]["text"]
          and "{" not in perf[0]["text"])
# old extra shape: no ranges, no hint, no select_all (no regression)
lines = ic.performance_report(
    {}, {}, set(), {"formatting_empty": {"S": (250, ("S", 0, 5))}})
perf = [l for l in lines if "250" in l["text"]]
check("old shape unchanged",
      perf and not perf[0].get("select_all")
      and not perf[0].get("ranges")
      and "Ctrl+M" not in perf[0]["text"], str(perf))

# --- core: beyond problem + grouped line carry ranges ---
extra = {"formatting_beyond": {"S": (
    55, 23, 17, ("S", 19, 7),
    [("direct", "CellBackColor", 55, 19, 7, 23, 17)],
    [("S", 19, 7, 23, 17)])}}
probs = ic.analyse({}, {}, set(), extra)
row = [p for p in probs if p[2] == "formattazione oltre i dati"]
check("beyond problem ranges", row and row[0][6] ==
      [("S", 19, 7, 23, 17)], str(row))
check("beyond hint", row and "seleziona tutte" in row[0][3],
      row[0][3] if row else "")
lines = ic.grouped_report({}, {}, set(), extra)
gl = [l for l in lines if l.get("select_all")]
check("grouped line select_all+ranges",
      len(gl) == 1 and gl[0]["ranges"] == [("S", 19, 7, 23, 17)]
      and gl[0]["node"] == ("S", 19, 7), str(gl))
# old beyond shape still works, no select_all
extra_old = {"formatting_beyond": {"S": (55, 23, 17, ("S", 19, 7))}}
lines = ic.grouped_report({}, {}, set(), extra_old)
check("old beyond shape unchanged",
      not [l for l in lines if l.get("select_all")])

# --- _select_line with a fake controller: node inside ranges is
# not duplicated, select_all cap keeps >1000 ranges complete ---
_msrc = _src[_src.index("    def _select_line"):
             _src.index("    def _visible_range")]
_mns = {}
exec(textwrap.dedent(_msrc), _mns)
class FakeRange:
    def __init__(self, c1, r1, c2, r2):
        self.addr = (r1, c1, r2, c2)
        self.RangeAddress = self.addr
class FakeSheet:
    def getCellRangeByPosition(self, c1, r1, c2, r2):
        return FakeRange(c1, r1, c2, r2)
class FakeContainer:
    def addRangeAddresses(self, addrs, merge):
        self.addrs = addrs
class FakeDoc:
    def __init__(self):
        self.CurrentController = self
        self.selected = None
    def createInstance(self, name):
        return FakeContainer()
    def select(self, obj):
        self.selected = obj
class FakeDialog:
    _select_line = _mns["_select_line"]
    def __init__(self):
        self.doc = FakeDoc()
d = FakeDialog()
line = {"node": ("S", 19, 7), "ranges": [("S", 19, 7, 23, 17)],
        "select_all": True}
uniq = d._select_line(FakeSheet(), "S", line)
check("node inside range not duplicated",
      uniq == [(19, 7, 23, 17)], str(uniq))
many = [("S", r, 0, r, 0) for r in range(0, 3000, 2)]
uniq = d._select_line(FakeSheet(), "S",
                      {"node": ("S", 0, 0), "ranges": many,
                       "select_all": True})
check("select_all keeps 1500 ranges complete",
      len(uniq) == 1500, str(len(uniq)))
uniq = d._select_line(FakeSheet(), "S",
                      {"node": ("S", 0, 0), "ranges": many})
check("ordinary line cap unchanged", len(uniq) == 1000)
uniq = d._select_line(FakeSheet(), "S",
                      {"node": ("S", 1, 1),
                       "cells": [("S", 1, 1), ("S", 2, 2),
                                 ("Other", 3, 3)]})
check("duplicates selection unchanged",
      uniq == [(1, 1, 1, 1), (2, 2, 2, 2)], str(uniq))

check("i18n parity >=213x5",
      len({len(v) for v in STRINGS.values()}) == 1 and all(len(v) >= 213 for v in STRINGS.values()),
      str([len(v) for v in STRINGS.values()]))
print("FAILURES:", fails)
sys.exit(1 if fails else 0)
