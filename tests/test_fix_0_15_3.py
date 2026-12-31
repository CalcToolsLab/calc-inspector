"""0.15.3: full opposite-edge slide, O2, manual repositioning."""
import os, sys
HERE=os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(HERE,"extension","python"))
import inspector_core as ic
fails=[]
def check(n,c,d=""):
    print(("OK  " if c else "FAIL"),n,d)
    if not c: fails.append(n)
work=(0,0,1920,1040); frame=(0,180,1920,850)
# B3/D3 left cell, Inspector left/centre -> all the way right
for cell in [(170,220,85,20),(340,220,85,20)]:
    for dlg in [(8,180,760,800),(100,180,760,800),(0,180,760,800)]:
        t=ic.slide_inspector_target(cell,dlg,work)
        check(f"slide full right {cell[0]}/{dlg[0]}",
              t==(1920-760-8,180) and not ic.rects_overlap(cell,(t[0],t[1],760,800)),str(t))
# O2 right cell covered -> all the way left if slide needed
cell=(1250,200,85,20); dlg=(1152,180,760,800)
t=ic.slide_inspector_target(cell,dlg,work)
check("O2 slide full left",t==(8,180) and not ic.rects_overlap(cell,(t[0],t[1],760,800)),str(t))
# uncovered -> None
check("uncovered none",ic.slide_inspector_target((100,220,85,20),dlg,work) is None)
# repeated manual repositioning: every real position recomputed,
# slide target depends only on cell side, never stale state
positions=[(8,180,760,800),(1152,180,760,800),(580,180,760,800),
           (200,180,760,800),(900,180,760,800)]*4
for dlg in positions:
    cell=(170,220,85,20)
    if ic.rects_overlap(cell,dlg):
        t=ic.slide_inspector_target(cell,dlg,work)
        check(f"manual {dlg[0]} B3 uncovered",t[0]==1152 and not ic.rects_overlap(cell,(t[0],t[1],760,800)))
    cell=(1250,200,85,20)
    if ic.rects_overlap(cell,dlg):
        t=ic.slide_inspector_target(cell,dlg,work)
        check(f"manual {dlg[0]} O2 uncovered",t[0]==8 and not ic.rects_overlap(cell,(t[0],t[1],760,800)))
print("FAILURES:",fails); sys.exit(1 if fails else 0)
