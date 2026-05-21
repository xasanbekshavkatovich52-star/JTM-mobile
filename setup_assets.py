# -*- coding: utf-8 -*-
"""Rasmlarni assets/ papkasiga nusxalaydi."""
import shutil
from pathlib import Path

ROOT = Path(__file__).resolve().parent
DST = ROOT / "assets"
DST.mkdir(exist_ok=True)

SOURCES = [
    Path(r"C:\Users\user\.cursor\projects\empty-window\assets"),
    ROOT.parent / "assets",
]

NAMES = ["splash_hero.png", "logo_emblem.png", "bg_pattern.png"]

for name in NAMES:
    copied = False
    for src_dir in SOURCES:
        src = src_dir / name
        if src.exists():
            shutil.copy2(src, DST / name)
            print(f"OK: {name}")
            copied = True
            break
    if not copied:
        print(f"O'tkazildi: {name} (qo'lda assets/ ga qo'ying)")

print(f"Papka: {DST}")
