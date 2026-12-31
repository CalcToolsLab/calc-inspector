import os, sys
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "extension", "python"))
from inspector_core import analyse, grouped_report, performance_report, localize_error_tokens

def C(formula=None, text="", value=0.0, type_=None, error=0, **kw):
    d = {"formula": formula, "text": text, "value": value,
         "type": type_ or ("FORMULA" if formula else "VALUE"), "error": error}
    d.update(kw); return d

def kinds(probs): return [p[2] for p in probs]
fails = []
def check(name, cond):
    print(("OK  " if cond else "FAIL"), name)
    if not cond: fails.append(name)

# 1 SUBTOTAL code parameter
cells = {("S",0,0): C("=SUBTOTAL(9;A2:A3)", "3", 3), ("S",1,0): C(text="1",value=1), ("S",2,0): C(text="2",value=2),
         ("S",0,1): C("=A2*1.22", "1.22", 1.22)}
p = analyse(cells, {}, set())
check("1 SUBTOTAL no constant, real constant kept",
      sum("costante in formula" in k for k in kinds(p)) == 1)

# 2/8 dedupe error + division
cells = {("S",0,0): C(text="0",value=0), ("S",0,1): C("=1/A1","#DIV/0!",0,error=502),
         ("S",0,2): C("=B1+1","#DIV/0!",0,error=502), ("S",1,1): C("=#REF!","#REF!",0,error=522)}
lines = grouped_report(cells, {}, set())
rows = [l for l in lines if l.get("section")=="" and l["text"].strip()]
check("2 one row per error cell", len([r for r in rows if r["cat"]=="ERRORE"]) == 3)
check("4 propagated where arrow", any(l.get("where","").startswith("→ S!C1") for l in lines))
check("9 no blank counted", all(l["text"].strip() for l in rows))

# 3/6 globals off/on
cells = {("S",0,0): C("=BrokenName+1","#REF!",0,error=522)}
named = {"BrokenName":"#REF!", "UnusedName":"$S.$A$1", "ExternalName":"file:///x.xlsx#$A.A1"}
p_off = analyse(cells, named, set(), {"include_globals": False})
p_on = analyse(cells, named, set(), {"include_globals": True})
check("3/6 globals off only used", not any("UnusedName" in p[1] or "ExternalName" in p[1] for p in p_off)
      and any("BrokenName" in p[1] for p in p_off))
check("6 globals on all", any("UnusedName" in p[1] for p in p_on))

# 5 text numbers/dates
cells = {("S",i,0): C(text=t, type_="TEXT") for i,t in enumerate(["123.45","2026-12-29","29/12/2026","-42"])}
p = analyse(cells, {}, set())
check("5 text numbers/dates", len(p) == 4)

# 7 hidden sheet dep single + range
cells = {("S",0,0): C("=$'Support-hidden'.A3","123",123), ("S",0,1): C("=SUM($'Support-hidden'.A3:A5)","1",1)}
p = analyse(cells, {}, {"Support-hidden"})
check("7 hidden dep x2", sum("foglio nascosto" in k for k in kinds(p)) == 2)

# 11 duplicates/outlier/anomalous dates
cells = {}
for i in range(10):
    cells[("S",i,0)] = C(text=f"K{i:02d}" if i<9 else "K03", type_="TEXT")
    cells[("S",i,1)] = C(text=str(10000 if i==9 else 10+i%3), value=10000 if i==9 else 10+i%3)
cells[("S",0,2)] = C(text="1850-01-01", value=-40177, is_date=True)
cells[("S",1,2)] = C(text="2200-01-01", value=87658, is_date=True)
p = analyse(cells, {}, set())
check("11 dup+outlier+dates", any("duplicat" in k for k in kinds(p)) and
      any("anomalo" in k for k in kinds(p)) and
      sum("data anomala" in k for k in kinds(p)) == 2)

# 12 merged in range
cells = {("S",2,7): C(text="77",value=77,merged=True), ("S",2,8): C(text="3",value=3),
         ("S",13,0): C("=SUM(H3:J3)","80",80)}
p = analyse(cells, {}, set())
check("12 merged range", any("unite" in k for k in kinds(p)))

# 13 localization
check("13 #REF! -> #RIF!", localize_error_tokens("#REF!>0","it") == "#RIF!>0")
cells = {("S",0,0): C(text="1",value=1)}
p = analyse(cells, {}, set(), {"validations":[("S","C3","#REF!>0")]})
check("13 validation localized", any("#RIF!>0" in p[3] for p in p))

# 14 long formula
cells = {("S",0,0): C(text="10",value=10), ("S",0,1): C("=" + "+".join(["A1"]*110), "800", 800)}
p = analyse(cells, {}, set())
check("14 long formula", any("lunga" in k for k in kinds(p)))

# 15 invisible via extra
cells = {("S",0,0): C(text="x", type_="TEXT")}
p = analyse(cells, {}, set(), {"invisible":[(("S",0,0),"color","x",""),
                                            (("S",0,0),"format","456",";;;")]})
check("15 invisible", sum("invisibile" in k for k in kinds(p)) == 2)

# 16 cond never true only when really never
cells = {("S",i,0): C(text=str(v),value=v) for i,v in enumerate([50,80,120,150,90,110,70,130,60,100],2)}
rules = [{"sheet":"S","ranges":[(2,0,11,0)],"formula":">100","style":"x"},
         {"sheet":"S","ranges":[(2,0,11,0)],"formula":">1000","style":"y"}]
p = analyse(cells, {}, set(), {"cond_rules":rules})
check("16 never-true only >1000", sum("mai vera" in k for k in kinds(p)) == 1)

# 17 inflated area far cell
cells = {("S",i,0): C(text=str(i),value=i) for i in range(100)}
cells[("S",1999,26)] = C(text="x", type_="TEXT")
perf = performance_report(cells, {}, set())
check("17 far cell AA2000 node", any(l.get("node")==("S",1999,26) and "AA2000" in l["text"] for l in perf))

# 8 no-ref + constant dedupe
cells = {("S",0,0): C("=2+2","4",4)}
p = analyse(cells, {}, set())
check("8 =2+2 single", len(p) == 1)

print("FAILURES:", fails)
sys.exit(1 if fails else 0)
