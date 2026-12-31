import os,sys
HERE=os.path.dirname(os.path.dirname(os.path.abspath(__file__)));sys.path.insert(0,os.path.join(HERE,"extension","python"))
import inspector_core as core
# no pyuno here: exec only the pure formatting-counts function
_src=open(os.path.join(HERE,"extension","python","calc_inspector.py")).read()
_ns={}
exec(_src[_src.index("def _formatting_counts"):_src.index("\ndef extract")],_ns)
class ci: _formatting_counts=staticmethod(_ns["_formatting_counts"])
from i18n import STRINGS,tr
fails=[]
def check(n,c,d=""):
    print(("OK  " if c else "FAIL"),n,d)
    if not c: fails.append(n)
# whole columns with named style (Ctrl+M-proof), data A1:B10
fr=[(0,2,1048575,4,"style","ImportedStyle"),(20,0,40,1,"direct","CellBackColor")]
beyond,near=ci._formatting_counts(fr,{(0,0),(9,1)},9,1)
check("style columns counted+classified",beyond[4][0][:3]==("style","ImportedStyle",3145698),str(beyond))
check("direct classified",any(o[0]=="direct" for o in beyond[4]),str(beyond[4]))
extra={"formatting_beyond":{"S":(beyond[0],beyond[1],beyond[2],("S",beyond[3][0],beyond[3][1]),beyond[4])}}
probs=core.analyse({},{},{},extra)
row=[p for p in probs if p[2]=="formattazione oltre i dati"][0]
check("style removal instruction", "Ctrl+M non lo rimuove" in row[3] and "Predefinito" in row[3] and "ImportedStyle" in row[3],row[3])
check("direct removal instruction","formattazione diretta" in row[3] and "premi Ctrl+M" in row[3],row[3])
# legacy 4-tuples still work
b2,_=ci._formatting_counts([(20,0,30,2)],set(),9,1)
check("legacy tuples",b2[0]==33 and b2[4][0][0]=="direct",str(b2))
check("i18n parity",len(set(len(v) for v in STRINGS.values()))==1,str([len(v) for v in STRINGS.values()]))
for lang in STRINGS:
    t=tr(lang,"fmt_origin_style",n=1,rng="C1:C9",style="X")
    check(f"i18n {lang}","X" in t and "Ctrl+M" in t or "Strg+M" in t,t)
print("FAILURES:",fails);sys.exit(1 if fails else 0)
