"""Point 19 tests: formatting beyond the data (0.14.2).

Pure Python, no LibreOffice needed: calc_inspector is imported
with stub UNO modules, _formatted_ranges is fed fake unique
format range collections and _formatting_counts is checked
against brute force. The live UNO behaviour is covered by
test_punto19_headless.py on file-test-punto19.ods.
"""
import os
import random
import sys
import types

# --- stub UNO so calc_inspector imports without LibreOffice ---
for name in ("uno", "unohelper", "com", "com.sun", "com.sun.star",
             "com.sun.star.awt", "com.sun.star.awt.grid",
             "com.sun.star.frame", "com.sun.star.lang",
             "com.sun.star.task"):
    sys.modules.setdefault(name, types.ModuleType(name))
sys.modules["unohelper"].Base = type("Base", (), {})


class _ImplHelper:
    def addImplementation(self, *args):
        pass


sys.modules["unohelper"].ImplementationHelper = _ImplHelper
for mod, attrs in (
        ("com.sun.star.awt",
         ("XActionListener", "XCallback", "XItemListener",
          "XMouseListener", "XMouseMotionListener",
          "XTopWindowListener", "XWindowListener")),
        ("com.sun.star.awt.grid", ("XGridSelectionListener",)),
        ("com.sun.star.frame", ("XDispatch", "XDispatchProvider")),
        ("com.sun.star.lang", ("XServiceInfo",)),
        ("com.sun.star.task", ("XJob",))):
    for attr in attrs:
        setattr(sys.modules[mod], attr, type(attr, (), {}))

sys.path.insert(0, os.path.join(
    os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "extension",
    "python"))
import calc_inspector
from calc_inspector import _formatted_ranges, _formatting_counts
from inspector_core import analyse

fails = []


def check(name, cond):
    print(("OK  " if cond else "FAIL"), name)
    if not cond:
        fails.append(name)


# --- _formatted_ranges on fake unique format collections ---
class Addr:
    def __init__(self, r1, c1, r2, c2):
        self.StartRow, self.StartColumn = r1, c1
        self.EndRow, self.EndColumn = r2, c2


class RangeObj:
    def __init__(self, rect):
        self.RangeAddress = Addr(*rect)


class Coll:
    def __init__(self, style, direct, rects):
        self.CellStyle = style
        self._direct = direct
        self._rects = rects
        self.Count = len(rects)

    def getByIndex(self, i):
        return RangeObj(self._rects[i])

    def getPropertyStates(self, props):
        return tuple("DIRECT_VALUE" if p in self._direct
                     else "DEFAULT_VALUE" for p in props)


class Sheet:
    def __init__(self, colls):
        self._colls = colls

    def getUniqueCellFormatRanges(self):
        colls = self._colls

        class Unique:
            Count = len(colls)

            def getByIndex(self, i):
                return colls[i]
        return Unique()


sheet = Sheet([
    Coll("Default", set(), [(0, 0, 1048575, 6)]),        # default
    Coll("", set(), [(0, 7, 1048575, 16383)]),           # default
    Coll("Default", {"CellBackColor"}, [(19, 7, 23, 11)]),
    Coll("Default", {"NumberFormat"}, [(29, 13, 32, 17)]),
    Coll("Evidenza19", set(), [(40, 0, 44, 4)]),         # named
])
check("formatted ranges: default excluded, direct/style kept",
      _formatted_ranges(sheet) == [(19, 7, 23, 11, "direct", "CellBackColor"),
                                   (29, 13, 32, 17, "direct", "NumberFormat"),
                                   (40, 0, 44, 4, "style", "Evidenza19")])


class BrokenSheet:
    def getUniqueCellFormatRanges(self):
        raise RuntimeError("nope")


check("formatted ranges: failure gives []",
      _formatted_ranges(BrokenSheet()) == [])
check("CharHidden not probed (unknown prop reports DIRECT)",
      "CharHidden" not in calc_inspector._FORMAT_PROPS)

# --- _formatting_counts: thresholds and boundaries ---
content = {(0, 0), (0, 1), (2, 0), (2, 1)}  # data A1:B3
beyond, empty = _formatting_counts(
    [(19, 7, 23, 11), (29, 13, 32, 17)], content, 2, 1)
check("beyond 45, max R33, first H20",
      beyond[:4] == (45, 32, 17, (19, 7)) and empty is None)
check("19 beyond: below threshold",
      _formatting_counts([(19, 7, 19, 25)], content, 2, 1)[0]
      is None)
check("20 beyond: reported",
      _formatting_counts([(19, 7, 19, 26)], content, 2, 1)[0]
      [:4] == (20, 19, 26, (19, 7)))
# near zone is rows <= max_r+5, cols <= max_c+2 inclusive
beyond, empty = _formatting_counts(
    [(7, 3, 7, 3), (8, 3, 8, 22), (7, 4, 7, 4)], content, 2, 1)
check("near boundary inclusive, beyond strips exact",
      beyond[:4] == (21, 8, 22, (7, 4)))
# whole formatted column: arithmetic, exact count
beyond, empty = _formatting_counts(
    [(0, 5, 1048575, 5)], content, 2, 1)
check("whole column F beyond = 1048576, first F1",
      beyond[:4] == (1048576, 1048575, 5, (0, 5)))
# empty near: formatted near minus formatted content
content2 = {(0, 0), (29, 9)}
beyond, empty = _formatting_counts(
    [(4, 0, 23, 11)], content2, 29, 9)
check("empty near 240 first A5, no beyond, ranges detail",
      beyond is None and empty[:3] == (240, (4, 0),
                                   [(4, 0, 23, 11, 240)])
      and empty[3] == [(4, 0, 23, 11)])  # point 39 selectable
beyond, empty = _formatting_counts(
    [(0, 0, 9, 9)], {(r, c) for r in range(2) for c in range(2)},
    9, 9)
check("empty near subtracts formatted content (100-4)",
      empty is None)  # 96 < 100
beyond, empty = _formatting_counts(
    [(0, 0, 10, 9)], {(r, c) for r in range(2) for c in range(2)},
    10, 9)
check("empty near 110-4=106, first C1, ranges detail",
      empty[:3] == (106, (0, 2), [(0, 0, 10, 9, 106)])
      and sum((r2-r1+1)*(c2-c1+1)
              for r1, c1, r2, c2 in empty[3]) == 106)

# --- _formatting_counts vs brute force, random disjoint rects ---
rng = random.Random(19)
ok = True
for trial in range(300):
    rects = []
    used = set()
    for _ in range(rng.randint(0, 6)):
        r1, c1 = rng.randint(0, 25), rng.randint(0, 25)
        r2, c2 = r1 + rng.randint(0, 8), c1 + rng.randint(0, 8)
        cells = {(r, c) for r in range(r1, r2 + 1)
                 for c in range(c1, c2 + 1)}
        if cells & used:
            continue
        used |= cells
        rects.append((r1, c1, r2, c2))
    max_r, max_c = rng.randint(0, 15), rng.randint(0, 15)
    content = {(rng.randint(0, max_r), rng.randint(0, max_c))
               for _ in range(rng.randint(0, 30))}
    beyond, empty = _formatting_counts(rects, content,
                                       max_r, max_c)
    fmt = set()
    for r1, c1, r2, c2 in rects:
        fmt |= {(r, c) for r in range(r1, r2 + 1)
                for c in range(c1, c2 + 1)}
    b = sorted(p for p in fmt - content
               if p[0] > max_r + 5 or p[1] > max_c + 2)
    e = sorted(p for p in fmt - content
               if p[0] <= max_r + 5 and p[1] <= max_c + 2)
    exp_b = (len(b), max(r for r, c in b), max(c for r, c in b),
             b[0]) if len(b) >= 20 else None
    # ranges detail: near parts clipped, empty per part,
    # largest first, top 5 (point 37)
    _parts = []
    for r1, c1, r2, c2 in rects:
        if r1 <= max_r + 5 and c1 <= max_c + 2:
            _p = (r1, c1, min(r2, max_r + 5), min(c2, max_c + 2))
            _e = sum(1 for p in e
                     if _p[0] <= p[0] <= _p[2]
                     and _p[1] <= p[1] <= _p[3])
            if _e:
                _parts.append(_p + (_e,))
    _parts.sort(key=lambda t: t[4], reverse=True)
    exp_e = (len(e), e[0], _parts[:5]) if len(e) >= 100 else None
    if (beyond[:4] if beyond else None) != exp_b or empty != exp_e:
        ok = False
        print("MISMATCH", rects, max_r, max_c, beyond, exp_b,
              empty, exp_e)
        break
check("counts vs brute force (300 random cases)", ok)

# --- core wording from the beyond tuple ---
cells = {("Oltre", 0, 0): {"formula": "", "text": "x",
                           "value": 0, "type": "TEXT",
                           "error": 0}}
extra = {"formatting_beyond": {"Oltre": (45, 32, 17,
                                         ("Oltre", 19, 7))}}
probs = analyse(cells, {}, set(), extra)
check("core row IT wording",
      any(p[0] == "SOSPETTO" and
          p[2] == "formattazione oltre i dati" and
          p[3] == "45 celle formattate vuote oltre i dati, "
                  "fino a R33" and p[4] == ("Oltre", 19, 7)
          for p in probs))

print("FAILURES:", fails)
sys.exit(1 if fails else 0)
