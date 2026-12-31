#!/usr/bin/env python3
"""Audit traduzioni 0.15.7: parita', placeholder, categorie, tag."""
import pathlib
import re
import sys

HERE = pathlib.Path(__file__).parent.parent
sys.path.insert(0, str(HERE / "extension" / "python"))
import inspector_core as core  # noqa: E402
from i18n import STRINGS, tr  # noqa: E402

FAILURES = []


def check(name, cond, extra=""):
    if not cond:
        FAILURES.append(f"{name} {extra}")


langs = list(STRINGS)
check("langs", langs == ["it", "en", "fr", "es", "de"], str(langs))
base = set(STRINGS["it"])
for lang in langs:
    check(f"parity-{lang}", set(STRINGS[lang]) == base,
          str(sorted(base ^ set(STRINGS[lang]))))
    check(f"empty-{lang}",
          all((" ".join(v) if isinstance(v, tuple) else v).strip()
              for v in STRINGS[lang].values()))


def placeholders(v):
    s = " ".join(v) if isinstance(v, tuple) else v
    return sorted(re.findall(r"\{(\w+)(?::[^}]*)?\}", s))


for key in base:
    ref = placeholders(STRINGS["it"][key])
    for lang in langs:
        check(f"ph-{key}-{lang}",
              placeholders(STRINGS[lang][key]) == ref)

# category filter identical in every language, for every kind
for key in sorted(k for k in base if k.startswith("kind_")):
    cats = {lang: core._category_for(
        tr(lang, key, fn="SUM", side="x",
           what=tr(lang, "cond_format")), lang) for lang in langs}
    check(f"cat-{key}", len(set(cats.values())) == 1, str(cats))
check("cat-merged-structure",
      core._category_for(tr("it", "kind_merged_range"), "it")
      == "structure")

# grid/export tag stripping is language-independent
src = (HERE / "extension" / "python" / "calc_inspector.py").read_text(
    encoding="utf-8")
check("tag-strip-generic", src.count(r're.sub(r"^\[[^\]]+\]\s*"') == 2)
for tag in ("[CAUSA] ", "[SOSPETTO] ", "[ERRORE] "):
    check(f"no-hardcoded-{tag}", f'replace("{tag}"' not in src)
for lang in langs:
    line = f"[{tr(lang, 'cause')}] Sheet!B2 #REF! =A1"
    stripped = re.sub(r"^\[[^\]]+\]\s*", "", line)
    check(f"strip-{lang}", stripped.startswith("Sheet!B2"), stripped)

# Addons.xcu / description / pkg-desc cover all five languages
addons = (HERE / "extension" / "Addons.xcu").read_text(encoding="utf-8")
for lang in langs:
    check(f"addons-{lang}", addons.count(f'xml:lang="{lang}"') >= 4)
desc = (HERE / "extension" / "description.xml").read_text(encoding="utf-8")
for lang in langs:
    check(f"desc-{lang}", f'lang="{lang}"' in desc)
    pkg = HERE / "extension" / "pkg-desc" / f"description_{lang}.txt"
    check(f"pkg-{lang}", pkg.exists() and len(pkg.read_text(
        encoding="utf-8").strip()) > 80)

print("FAILURES:", FAILURES)
sys.exit(1 if FAILURES else 0)
