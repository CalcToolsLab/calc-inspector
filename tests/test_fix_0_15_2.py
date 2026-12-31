"""Fixes 33/34 field geometry (0.15.2). FAILURES: [] expected.

Simulates Matteo's screenshots: 1920px frame, Inspector 760px.
Column widths in px-equivalent mm units: A=170, others 85.
"""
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


frame = (0, 180, 1920, 850)
work = (0, 0, 1920, 1040)
widths_all = [170] + [85] * 30


def cell_rect(c, first_visible, last_visible):
    total = sum(widths_all[first_visible:last_visible + 1])
    before = sum(widths_all[first_visible:c])
    return (frame[0] + frame[2] * before / total,
            frame[1] + 20,
            frame[2] * widths_all[c] / total, 20), total


def plan(c, dlg, first_visible, last_visible):
    """Mirror _centre_in_free_area horizontal logic."""
    cell, total = cell_rect(c, first_visible, last_visible)
    inside = (frame[0] <= cell[0]
              and cell[0] + cell[2] <= frame[0] + frame[2])
    covered = ic.rects_overlap(cell, dlg)
    if inside and not covered:
        return ("none", cell, None)
    strip = ic.free_strip(frame, dlg)
    sx, sw = strip
    need = ic.scroll_need_acc(frame[0], frame[2], total,
                              sx + sw / 2, widths_all[c])
    first, acc, reached = ic.choose_first_visible(
        widths_all[max(0, c - 300):c], c, need)
    new_x = frame[0] + frame[2] * acc / total
    after = (new_x, cell[1], cell[2], cell[3])
    if not ic.rects_overlap(after, dlg):
        return ("scroll", after, first)
    target = ic.slide_inspector_target(after, dlg, work)
    return ("slide", after, target)


# 33: O2 covered, Inspector right -> scroll into left free strip
dlg_r = (1152, 180, 760, 800)
action, after, first = plan(14, dlg_r, 0, 21)  # O, visible A-V
check("33 O2 scrolls", action == "scroll", f"{action} first={first}")
check("33 O2 uncovered after scroll",
      not ic.rects_overlap(after, dlg_r), str(after))
check("33 O2 centred in free strip",
      abs(after[0] + after[2] / 2 - 576) < 90, str(after))

# 33: D3 visible, Inspector right -> no movement
action, after, first = plan(3, dlg_r, 0, 21)
check("33 D3 visible: no move", action == "none", action)

# 34: D3 covered, Inspector left, sheet start -> slide right
dlg_l = (8, 180, 760, 800)
action, after, target = plan(3, dlg_l, 0, 21)
check("34 D3 slides Inspector", action == "slide",
      f"{action} target={target}")
check("34 D3 uncovered after slide",
      target is not None
      and not ic.rects_overlap(
          after, (target[0], target[1], 760, 800)), str(target))
check("34 slide is rightward, in work area",
      target is not None and 8 < target[0] <= 1920 - 760,
      str(target))

# 34: B3 covered, Inspector left -> slide right
action, after, target = plan(1, dlg_l, 0, 21)
check("34 B3 slides Inspector right",
      action == "slide" and target is not None
      and target[0] > 8
      and not ic.rects_overlap(
          after, (target[0], target[1], 760, 800)),
      f"{action} target={target}")

# scroll_need_acc exactness: centre lands on target
need = ic.scroll_need_acc(0, 1920, 1920, 576, 85)
check("need_acc formula", abs(need - (576 - 42.5)) < 1e-9,
      str(need))
# choose_first_visible: closest acc, reached_start at column 0
first, acc, reached = ic.choose_first_visible([170, 85, 85], 3, 9999)
check("choose_first max shift at start",
      (first, acc, reached) == (0, 340, True), str((first, acc)))
first, acc, reached = ic.choose_first_visible(
    widths_all[:14], 14, 533)
check("choose_first centres O2",
      abs(acc - 533) <= 85, str((first, acc)))
# free strip sides
check("free strip left of right Inspector",
      ic.free_strip(frame, dlg_r) == (0, 1152))
check("free strip right of left Inspector",
      ic.free_strip(frame, dlg_l) == (768, 1152))

print("FAILURES:", fails)
sys.exit(1 if fails else 0)
