"""0.15.4: Matteo's uncover rule.

Visible cell: Inspector slides all the way to the opposite
edge, sheet does not move. Left half -> right edge (B3/D3),
right half -> left edge (O2). Holds with Inspector at the
centre or anywhere arbitrary, covered or not.
Not visible: Inspector to the right edge, sheet scrolled so
the cell is centred between the sheet's left edge and
Inspector's left edge.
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

work = (0, 0, 1920, 1040)
frame = (0, 180, 1920, 850)          # visible sheet
RIGHT = 1920 - 760 - 8               # Inspector right anchor
LEFT = 8                             # Inspector left anchor
# Inspector positions: left, centre, right, arbitrary
dlgs = [(8, 180, 760, 800), (580, 180, 760, 800),
        (RIGHT, 180, 760, 800), (200, 180, 760, 800),
        (900, 180, 760, 800), (123, 300, 760, 800)]

# B3 / D3 visible, left half -> Inspector all the way right,
# no sheet scroll, whatever Inspector's current position
for name, cell in (("B3", (170, 220, 85, 20)),
                   ("D3", (340, 220, 85, 20))):
    for dlg in dlgs:
        p = ic.uncover_plan(cell, frame, dlg, work)
        check(f"{name} dlg@{dlg[0]} -> right, no scroll",
              p["placement"] == "right" and not p["scroll"]
              and p["target"] == (RIGHT, dlg[1])
              and not ic.rects_overlap(
                  cell, (p["target"][0], p["target"][1], 760, 800)),
              str(p))

# O2 visible, right half -> Inspector all the way left, no
# sheet scroll, cell stays exactly where it is (the field
# failure of 0.15.0-0.15.3: O2 covered, Inspector right)
cell = (1250, 200, 85, 20)
for dlg in dlgs:
    p = ic.uncover_plan(cell, frame, dlg, work)
    check(f"O2 dlg@{dlg[0]} -> left, no scroll",
          p["placement"] == "left" and not p["scroll"]
          and p["target"] == (LEFT, dlg[1])
          and not ic.rects_overlap(
              cell, (p["target"][0], p["target"][1], 760, 800)),
          str(p))

# Visible and already uncovered still slides to the edge
# giving maximum sheet visibility (centre/arbitrary rule)
p = ic.uncover_plan((170, 220, 85, 20), frame,
                    (580, 180, 760, 800), work)
check("centre Inspector, B3 uncovered -> right",
      p["placement"] == "right" and not p["scroll"])
p = ic.uncover_plan((1700, 220, 85, 20), frame,
                    (580, 180, 760, 800), work)
check("centre Inspector, far-right cell -> left",
      p["placement"] == "left" and not p["scroll"])

# Exactly at the sheet centre: left half (inclusive) -> right
p = ic.uncover_plan((920, 220, 80, 20), frame, dlgs[1], work)
check("cell centre == sheet centre -> right",
      p["placement"] == "right" and not p["scroll"])
p = ic.uncover_plan((922, 220, 80, 20), frame, dlgs[1], work)
check("cell centre just right of centre -> left",
      p["placement"] == "left" and not p["scroll"])

# Not visible anywhere (right, left, below, clipped):
# Inspector right + scroll, strip = sheet left edge to
# Inspector left edge
for name, cell in (("outside right", (2400, 220, 85, 20)),
                   ("outside left", (-300, 220, 85, 20)),
                   ("below", (170, 1400, 85, 20)),
                   ("clipped right", (1880, 220, 85, 20))):
    for dlg in dlgs:
        p = ic.uncover_plan(cell, frame, dlg, work)
        check(f"{name} dlg@{dlg[0]} -> right + scroll",
              p["placement"] == "right" and p["scroll"]
              and p["target"] == (RIGHT, dlg[1])
              and p["strip"] == (0, RIGHT), str(p))

# Caller-given visibility (visible-range indices captured
# before selecting) wins over the rectangle
p = ic.uncover_plan((1250, 200, 85, 20), frame, dlgs[2], work,
                    visible=False)
check("visible=False forces scroll plan",
      p["scroll"] and p["placement"] == "right")
p = ic.uncover_plan((2400, 220, 85, 20), frame, dlgs[2], work,
                    visible=True)
check("visible=True right half -> left, no scroll",
      not p["scroll"] and p["placement"] == "left")

# Scroll centring: an outside cell (column 40, 85 mm/100
# columns, visible total 1920) lands at the strip centre
strip_x, strip_w = ic.uncover_plan(
    (2400, 220, 85, 20), frame, dlgs[1], work)["strip"]
need = ic.scroll_need_acc(frame[0], frame[2], 1920,
                          strip_x + strip_w / 2, 85)
first, acc, _ = ic.choose_first_visible([85] * 40, 40, need)
centre_after = frame[0] + frame[2] * (acc + 85 / 2) / 1920
check("outside cell centred in strip",
      abs(centre_after - (strip_x + strip_w / 2)) <= 85 / 2,
      f"centre={centre_after:.0f} strip centre="
      f"{strip_x + strip_w / 2:.0f} first={first}")
check("centred cell clear of Inspector",
      centre_after + 85 / 2 < RIGHT)

# Non-full-screen Calc frame: halves and strip follow frame
frame2 = (100, 180, 1200, 850)
p = ic.uncover_plan((200, 220, 85, 20), frame2, dlgs[1], work)
check("windowed frame left half -> right",
      p["placement"] == "right" and not p["scroll"])
p = ic.uncover_plan((1100, 220, 85, 20), frame2, dlgs[1], work)
check("windowed frame right half -> left",
      p["placement"] == "left" and not p["scroll"])
p = ic.uncover_plan((2000, 220, 85, 20), frame2, dlgs[1], work)
check("windowed frame outside strip",
      p["scroll"] and p["strip"] == (100, RIGHT - 100), str(p))

print("FAILURES:", fails)
sys.exit(1 if fails else 0)
