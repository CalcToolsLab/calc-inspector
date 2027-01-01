"""0.18.0: 40 Detective traces + 42 mark invalid data."""
import os, sys, zipfile
HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(HERE, "extension", "python"))
from i18n import STRINGS
fails = []
def check(n, c, d=""):
    print(("OK  " if c else "FAIL"), n, d)
    if not c: fails.append(n)
src = open(os.path.join(HERE, "extension", "python",
                        "calc_inspector.py"), encoding="utf-8").read()
check("no native detective dispatch",
      ".uno:ShowErrors" not in src
      and ".uno:ShowInvalid" not in src)
for btn in ("btnDetError", "btnDetPrec", "btnDetDep",
            "btnDetInvalid", "btnDetClear", "btnDetClose"):
    check(f"button {btn}", btn in src)
# fix6: contextual separate window, not in main dialog
main = src[src.index("class _Dialog:"):src.index("def layout", src.index("class _Dialog:"))]
check("no detective buttons in main", "btnDet" not in main)
check("contextual detective dialog", "class _DetectiveDialog" in src
      and "_show_detective(line)" in src
      and "_detective_mode" in src)
check("snapshot not stale selection", "_det_line = dict(line)" in src
      and 'getattr(self, "_det_line", None)' in src
      and "grid.CurrentRow" not in src[src.index("def _detective"):src.index("def on_action")])
check("no fix5 diagnostic", "Calc Inspector diag" not in src
      and "_shape_info" not in src)
det6 = src[src.index("def _detective"):src.index("def on_action")]
check("invalid stays on clicked sheet", "bad[0]" not in det6
      and det6.count("controller.setActiveSheet(sheet)") >= 2)
check("read-only restore modified flag",
      "clearModifiedFlag" in src and "was_modified" in src)
check("selected line tracked", "_selected_line" in src)
check("i18n parity", len({len(v) for v in STRINGS.values()}) == 1,
      str({k: len(v) for k, v in STRINGS.items()}))
for lang in STRINGS:
    for key in ("det_error", "det_prec", "det_dep", "det_invalid",
                "det_clear", "det_select"):
        check(f"i18n {lang} {key}", bool(STRINGS[lang].get(key)))
    check(f"i18n {lang} det_title", bool(STRINGS[lang].get("det_title")))
# test sheets 28/29 in file-test-readme.ods (repo root only)
ods = os.path.join(HERE, "file-test-readme.ods")
if os.path.exists(ods):
    content = zipfile.ZipFile(ods).read("content.xml").decode()
    check("sheet28", "28-Detective-40" in content)
    check("sheet29", "29-Invalid-data-42" in content)
    check("sheet29 validation", "valDet42" in content
          and "cell-content-is-between(1,3)" in content)

# fix4 field: menu route also inert -> own DrawPage shapes
det = src[src.index("def _detective"):src.index("def on_action")]
check("own trace prefix", "CalcInspectorTrace" in src)
check("drawpage arrows", "PolyLineShape" in src
      and "shape.Polygon" in src)
check("drawpage circles/dots", "EllipseShape" in src
      and "_draw_circle" in src and "_draw_dot" in src)
check("clear own by name", "_clear_own_traces" in det
      and "page.remove(shape)" in src)
check("detective no dispatch/auditing",
      "_dispatch" not in det and "showErrors" not in det)
check("flag restore finally", "finally:" in det
      and "clearModifiedFlag" in det)
# 42 finding: B3=5 whole 1..3 flagged, B4=2 not
sys.path.insert(0, os.path.join(HERE, "extension", "python"))
import inspector_core as core
def _cells(v):
    return {("29", 2, 1): {"formula": "", "text": str(v), "value": v,
                           "type": "VALUE", "error": 0}}
def _extra():
    return {"validations": [("29", "B3", "1", [(2, 1, 2, 1)],
                             ("WHOLE", "BETWEEN", "1", "3"))]}
bad = core.analyse(_cells(5), {}, {}, _extra(), lang="it")
check("42 invalid flagged", any("dato non valido" in str(x) for x in bad), str(bad))
good = core.analyse(_cells(2), {}, {}, _extra(), lang="it")
check("42 valid not flagged", not any("dato non valido" in str(x) for x in good), str(good))
frac = core.analyse(_cells(2.5), {}, {}, _extra(), lang="en")
check("42 non-whole flagged", any("invalid data" in str(x) for x in frac), str(frac))

# fix2 field: pyuno enum str() is a repr, name is in .value
check("enum_name helper", "_enum_name(validation.Type)" in src
      and "_enum_name(getattr(validation, \"Operator\"" in src)
check("no diagnostic left", "Detective diagnostic" not in src)


# trace_edges functional: sheet28 chain B2=0 B3=1/B2 B4=B3+1 B5=B4*2
def _c(f="", v=0, e=0):
    return {"formula": f, "text": str(v), "value": v,
            "type": "VALUE", "error": e}
chain = {("28",1,1): _c(v=0), ("28",2,1): _c("=1/B2",e=502),
         ("28",3,1): _c("=B3+1",e=502),
         ("28",4,1): _c("=B4*2",e=502)}
err = core.trace_edges(chain, {}, ("28",4,1), "error")
check("trace error chain", err == [(("28",3,1),("28",4,1)),
      (("28",2,1),("28",3,1)), (("28",1,1),("28",2,1))], str(err))
check("trace precedents", core.trace_edges(
    chain, {}, ("28",3,1), "precedents")
    == [(("28",2,1),("28",3,1))])
check("trace dependents", core.trace_edges(
    chain, {}, ("28",2,1), "dependents")
    == [(("28",2,1),("28",3,1))])
check("trace unknown node", core.trace_edges(
    chain, {}, ("28",9,9), "error") == [])
# fix6: grouped lines carry kind for contextual mode
grp = core.grouped_report(chain, {}, {}, _extra(), lang="it")
check("grouped error kind", any(l.get("cat") == "ERRORE"
      and l.get("node") and l.get("kind") for l in grp), str(grp[:4]))
cells29 = {("29", 2, 1): _c(v=5)}
grp29 = core.grouped_report(cells29, {}, {}, _extra(), lang="it")
check("grouped invalid kind", any(l.get("kind") == "dato non valido"
      and l.get("node") == ("29", 2, 1) for l in grp29), str(grp29))
print("FAILURES2:", fails)
print("FAILURES:", fails)
sys.exit(1 if fails else 0)

