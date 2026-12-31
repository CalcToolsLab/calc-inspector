"""Fixes 33-35 (0.15.1) pure-core tests. FAILURES: [] expected."""
import os
import sys

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(HERE, "extension", "python"))
import inspector_core as ic

fails = []


def check(name, cond, detail=""):
    print(("OK  " if cond else "FAIL"), name, detail)
    if not cond:
        fails.append(name)


# --- 35: ConditionFormatOperator long mapping (26.8 SDK) ---
check("operator longs 0-5",
      [ic.cond_operator_symbol(i) for i in range(6)]
      == ["=", "<", ">", "<=", ">=", "<>"])
check("operator names",
      ic.cond_operator_symbol("GREATER") == ">"
      and ic.cond_operator_symbol("LESS_EQUAL") == "<=")
check("operator unknown -> None",
      ic.cond_operator_symbol(24) is None
      and ic.cond_operator_symbol("") is None)

# Sheet 19 as extraction now builds it: Formula1 is the bare
# threshold, Operator the ConditionFormatOperator long.
cells = {}


def add(r, c, v):
    cells[("19-Conditional", r, c)] = {
        "formula": "", "text": str(v), "value": float(v),
        "error": 0, "type": "VALUE"}


for i, v in enumerate([50, 80, 120, 150, 90, 110, 70, 130, 60, 100]):
    add(2 + i, 0, v)
for i in range(10):
    add(2 + i, 2, i + 1)
for i, v in enumerate([60, 70, 120, 130, 80, 90, 140, 55, 65, 75]):
    add(2 + i, 4, v)


def rule(ranges, operator, threshold, style):
    return {"sheet": "19-Conditional", "ranges": ranges,
            "formula": ic.cond_operator_symbol(operator) + threshold,
            "style": style}


rules = [
    rule([(2, 0, 11, 0)], 2, "100", "S2"),    # >100
    rule([(2, 0, 11, 0)], 3, "100", "S1"),    # <=100
    rule([(2, 2, 11, 2)], 2, "1000", "S3"),   # >1000
    rule([(2, 4, 11, 4)], 2, "50", "S2"),     # >50
    rule([(4, 4, 7, 4)], 2, "100", "S1"),     # >100 contained
]
probs = ic.analyse(cells, {}, set(),
                   {"cond_rules": rules, "cond_formats": []})
kinds = sorted(p[2] for p in probs)
check("sheet 19: exactly 3 findings", len(probs) == 3, str(kinds))
check("sheet 19: complementary INFO",
      any(p[0] == "INFO" for p in probs))
check("sheet 19: never-true SOSPETTO >1000",
      any(p[0] == "SOSPETTO" and ">1000" in p[3] for p in probs))
check("sheet 19: shadowed ERRORE",
      any(p[0] == "ERRORE" for p in probs))

# --- 33: uncovered cell -> no slide, no scroll decision ---
work = (0, 0, 1920, 1040)
check("33 uncovered cell does not overlap",
      not ic.rects_overlap((300, 200, 80, 20), (1100, 100, 760, 800)))
check("33 uncovered -> slide target None",
      ic.slide_inspector_target((300, 200, 80, 20),
                                (1100, 100, 760, 800), work) is None)

# --- 34: Inspector left, B3 covered at sheet start ---
cell = (120, 200, 80, 20)
dlg = (8, 100, 760, 800)
target = ic.slide_inspector_target(cell, dlg, work)
check("34 slides right of the cell",
      target is not None and target[0] >= cell[0] + cell[2],
      str(target))
check("34 target uncovers and stays in work area",
      target is not None
      and not ic.rects_overlap(cell, (target[0], target[1], 760, 800))
      and 0 <= target[0] <= 1920 - 760)
# Inspector right, cell covered at right edge: slide left
target2 = ic.slide_inspector_target((1700, 200, 80, 20),
                                    (1152, 100, 760, 800), work)
check("34 mirrored: slides left of the cell",
      target2 is not None
      and target2[0] + 760 <= 1700, str(target2))

print("FAILURES:", fails)
sys.exit(1 if fails else 0)
