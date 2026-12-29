#!/usr/bin/env python3
"""Impacchetta estensione/ in calc-inspector-0.13.0.oxt (zip)."""
import zipfile
from pathlib import Path

HERE = Path(__file__).parent
SRC = HERE / "estensione"
OUT = HERE / "calc-inspector-0.13.0.oxt"
FILES = [
    "META-INF/manifest.xml",
    "description.xml",
    "Addons.xcu",
    "ProtocolHandler.xcu",
    "Jobs.xcu",
    "LICENSE",
    "pkg-desc/description_it.txt",
    "pkg-desc/description_en.txt",
    "pkg-desc/description_fr.txt",
    "pkg-desc/description_es.txt",
    "pkg-desc/description_de.txt",
    "python/calc_inspector.py",
    "python/inspector_core.py",
    "python/i18n.py",
    "images/icon.png",
    "images/icon16.png",
    "images/icon26.png",
    "images/icon256.png",
    "images/icon-label.png",
]
with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as z:
    for rel in FILES:
        z.write(SRC / rel, rel)
print("scritto", OUT, OUT.stat().st_size, "byte")
