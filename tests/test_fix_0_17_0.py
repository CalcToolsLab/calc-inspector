"""0.17.0 first group: 43, 41, 44 sub 1/6/11."""
import os, sys
HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(HERE, "extension", "python"))
import inspector_core as ic
from i18n import STRINGS, tr
fails = []
def check(n, c, d=""):
    print(("OK  " if c else "FAIL"), n, d)
    if not c: fails.append(n)
def C(formula="", text="", value=0, typ="VALUE", merged=False):
    return {"formula": formula, "formula_local": formula, "text": text,
            "value": value, "type": "FORMULA" if formula else typ,
            "error": 0, "is_date": False, "merged": merged}
def kinds(p): return [x[2] for x in p]
# 43 innocuous
for f in ("=A1/2", "=A1*12", "=A1/100", "=A1+1", "=A1/365", "=A1*60*24"):
    cells = {("S",0,0): C(text="10",value=10), ("S",0,1): C(formula=f,text="5",value=5)}
    p = ic.analyse(cells, {}, set(), {}, lang="it")
    check(f"43 innocuous {f}", tr("it","kind_magic_number") not in kinds(p), str(kinds(p)))
for f in ("=A1*0.22", "=A1*3.5", "=A1+22"):
    cells = {("S",0,0): C(text="10",value=10), ("S",0,1): C(formula=f,text="5",value=5)}
    p = ic.analyse(cells, {}, set(), {}, lang="it")
    check(f"43 model {f}", tr("it","kind_magic_number") in kinds(p))
# 41 action
check("41 links action", ic._action_for(tr("it","kind_external_link"),"it")=="links")
src = open(os.path.join(HERE,"extension","python","calc_inspector.py")).read()
check("41 EditLinks dispatch", ".uno:EditLinks" in src)
# 44 sub1
check("sub1 neg hidden", ic.format_hides_value("0.00;;0.00",-5)=="negative")
check("sub1 zero hidden", ic.format_hides_value("0.00;-0.00;",0)=="zero")
check("sub1 pos shown", ic.format_hides_value("0.00;;0.00",5) is None)
check("sub1 red amount shown", ic.format_hides_value("#.##0,00;[RED]-#.##0,00",-3) is None)
check("sub1 cond empty", ic.format_hides_value('[>0]"";0.00',5)=="positive")
cells = {("S",0,0): C(text="",value=-5), ("S",1,0): C(text="3",value=3)}
p = ic.analyse(cells,{},{},{"formats":[(("S",0,0),"0.00;;0.00"),(("S",1,0),"0.00")]},lang="it")
check("sub1 finding", kinds(p).count(tr("it","kind_format_hides"))==1, str(kinds(p)))
# ;;; not duplicated (invisible already)
p = ic.analyse(cells,{},{},{"formats":[(("S",0,0),";;;")],
  "invisible":[(("S",0,0),"format","-5",";;;")]},lang="it")
check("sub1 ;;; no dup", tr("it","kind_format_hides") not in kinds(p)
      and tr("it","kind_invisible_cell") in kinds(p), str(kinds(p)))
# 44 sub6 merged in data vs title
cells = {("S",r,0): C(text=str(r),value=r) for r in range(5)}
cells[("S",2,0)] = C(text="x",value=2,merged=True)
p = ic.analyse(cells,{},{},{},lang="it")
check("sub6 merged in data", tr("it","kind_merged_in_data") in kinds(p), str(kinds(p)))
cells = {("S",0,0): C(text="Title",typ="TEXT",merged=True),
         ("S",1,0): C(text="1",value=1), ("S",2,0): C(text="2",value=2)}
p = ic.analyse(cells,{},{},{},lang="it")
check("sub6 title not flagged", tr("it","kind_merged_in_data") not in kinds(p))
# 44 sub11
check("sub11 sci", ic.scientific_or_fraction_format("0.00E+00")=="scientific")
check("sub11 frac", ic.scientific_or_fraction_format("# ?/?")=="fraction")
check("sub11 plain", ic.scientific_or_fraction_format("#.##0,00 €") is None)
cells = {("S",r,0): C(text=str(r),value=r*10.5) for r in range(4)}
fmts = [(("S",r,0), "#.##0,00 €") for r in range(3)] + [(("S",3,0),"0.00E+00")]
p = ic.analyse(cells,{},{},{"formats":fmts},lang="it")
check("sub11 finding", kinds(p).count(tr("it","kind_sci_fraction_amount"))==1, str(kinds(p)))
# alone in column: no finding
p = ic.analyse({("S",0,0):C(text="1",value=1)},{},{},
               {"formats":[(("S",0,0),"0.00E+00")]},lang="it")
check("sub11 alone no", tr("it","kind_sci_fraction_amount") not in kinds(p))

# sub1 regression (field 1 Jan 2027): General/error cells are not
# "format hides value"; only numeric cells + empty format section
for fmt in ("General", "Standard", "@", "DD/MM/YYYY", "HH:MM:SS"):
    check(f"sub1 shown format {fmt}", ic.format_hides_value(fmt, 0) is None)
    check(f"sub1 shown format {fmt} neg", ic.format_hides_value(fmt, -5) is None)
check("sub1 non-numeric value", ic.format_hides_value("0.00;;0.00", "#VALORE!") is None)
err = C(formula="=A3/2", text="#VALORE!", value=0); err["error"] = 519
cells = {("S",0,0): C(text="base", typ="TEXT"), ("S",2,1): err}
p = ic.analyse(cells,{},{},{"formats":[ (("S",2,1),"General"),
    (("S",2,1),"0.00;;0.00")]},lang="it")
check("sub1 error cell no finding",
      tr("it","kind_format_hides") not in kinds(p), str(kinds(p)))
txt = C(text="hello", typ="TEXT")
p = ic.analyse({("S",0,0):txt},{},{},
               {"formats":[ (("S",0,0),"0.00;;0.00")]},lang="it")
check("sub1 text cell no finding", tr("it","kind_format_hides") not in kinds(p))
# remedy in the detail, every language
for lang in STRINGS:
    cells = {("S",0,0): C(text="",value=-5)}
    p = ic.analyse(cells,{},{},{"formats":[ (("S",0,0),"0.00;;0.00")]},lang=lang)
    det = [x[3] for x in p if x[2]==tr(lang,"kind_format_hides")]
    check(f"sub1 remedy {lang}", bool(det) and ("Ctrl+1" in det[0] or "Strg+1" in det[0])
          and ("Ctrl+M" in det[0] or "Strg+M" in det[0]), str(det))
# sheet 23 scenario: base in B3, innocuous clean, B8 model flagged
cells = {("23",2,1): C(text="100",value=100)}
for row,f in ((3,"=B3/2"),(4,"=B3*12"),(5,"=B3/100"),(6,"=B3+1"),
              (7,"=B3*0.22")):
    cells[("23",row,1)] = C(formula=f,text="1",value=1)
p = ic.analyse(cells,{},{},{"formats":[ (n,"General") for n in cells]},lang="it")
magic = [x[1] for x in p if x[2]==tr("it","kind_magic_number")]
check("43 sheet23 only B8 flagged", magic==["23!B8"], str(p))
check("43 sheet23 no format-hides", tr("it","kind_format_hides") not in kinds(p))

# i18n parity + categories 5 langs
check("i18n parity", len({len(v) for v in STRINGS.values()})==1, str({k:len(v) for k,v in STRINGS.items()}))
for lang in STRINGS:
    for key,cat in (("kind_merged_in_data","structure"),("kind_format_hides","formatting"),
                    ("kind_sci_fraction_amount","formatting")):
        check(f"cat {lang} {key}", ic._category_for(tr(lang,key),lang)==cat)

# field fix2: cause row actionable, non-error link row visible, real LO format strings
check("sub1 real LO neg", ic.format_hides_value('0.00;"";0.00',-5)=="negative")
check("sub1 real LO zero", ic.format_hides_value(r'0.00;\-0.00;""',0)=="zero")
ext=C(formula="='file:///x.ods'#$Sheet1.A1",text="Err:540",value=0); ext["error"]=540
lines=ic.grouped_report({("S",2,1):ext},{},{},{},lang="it")
check("41 cause action links", any(l.get("action")=="links" and l.get("node")==("S",2,1) for l in lines),str(lines))
ext["error"]=0; ext["text"]="1"
lines=ic.grouped_report({("S",2,1):ext},{},{},{},lang="it")
check("41 link row visible suspect", any(l.get("action")=="links" and l.get("cat")=="SOSPETTO" for l in lines),str(lines))
check("41 dispatch queryDispatch", "queryDispatch" in src and "createUnoStruct" in src)

# fix3: dedup by node too - already invisible-by-format, format
# reported differently in extra["formats"], still no duplicate;
# and the partial-hide finding survives when not invisible
cells = {("S",0,0): C(text="",value=-5)}
p = ic.analyse(cells,{},{},{"formats":[(("S",0,0),"0.00;;0.00")],
  "invisible":[(("S",0,0),"format","-5",";;;")]},lang="it")
check("sub1 invisible node no dup",
      tr("it","kind_format_hides") not in kinds(p)
      and tr("it","kind_invisible_cell") in kinds(p), str(kinds(p)))
p = ic.analyse(cells,{},{},{"formats":[(("S",0,0),"0.00;;0.00")]},lang="it")
check("sub1 partial hide still flagged",
      kinds(p).count(tr("it","kind_format_hides"))==1, str(kinds(p)))
for fmt in (";;;", ";;", '[>0]"";[<0]"";""'):
    p = ic.analyse(cells,{},{},{"formats":[(("S",0,0),fmt)],
      "invisible":[(("S",0,0),"format","-5",fmt)]},lang="it")
    check(f"sub1 all-empty no dup {fmt}",
          tr("it","kind_format_hides") not in kinds(p), str(kinds(p)))

# fix4 (PC field failure): analyse cache must not key on id() of
# temporary dicts - a freed extra dict's id can be reused by the
# next call and return the stale result. Alternate temporary
# extras on the same cells object; results must alternate too.
cells = {("S",0,0): C(text="",value=-5)}
alt_ok = True
for _i in range(30):
    p = ic.analyse(cells,{},{},{"formats":[(("S",0,0),";;;")],
      "invisible":[(("S",0,0),"format","-5",";;;")]},lang="it")
    alt_ok = alt_ok and kinds(p) == [tr("it","kind_invisible_cell")]
    p = ic.analyse(cells,{},{},
      {"formats":[(("S",0,0),"0.00;;0.00")]},lang="it")
    alt_ok = alt_ok and kinds(p) == [tr("it","kind_format_hides")]
check("analyse cache no stale id reuse", alt_ok, str(kinds(p)))
# ;;; without an invisible row from extraction: still flagged here
p = ic.analyse(cells,{},{},{"formats":[(("S",0,0),";;;")]},lang="it")
check("sub1 ;;; alone flagged",
      kinds(p) == [tr("it","kind_format_hides")], str(kinds(p)))

print("FAILURES:", fails)
sys.exit(1 if fails else 0)
