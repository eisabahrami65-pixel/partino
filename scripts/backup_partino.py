#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PARTINO DATA — Backup Script (Phase 1)
Creates folder structure + copies critical files with timestamp.
Non-destructive.
"""

import os
import shutil
from datetime import datetime

CANDIDATE_BASES = [
    "/storage/emulated/0/Android/data/ru.iiec.pydroid3/files/PARTINO_DATA_BACKUP",
    "/storage/emulated/0/Download/PARTINO_DATA_BACKUP",
]

DOWNLOAD = "/storage/emulated/0/Download"
STAMP = datetime.now().strftime("%Y%m%d_%H%M%S")

STRUCTURE = ["00_ARCHIVE", "01_DATABASE", "02_WEBSITE",
             "03_PYTHON_SCRIPTS", "04_DOCUMENTATION", "05_RELEASES"]

FILES = [
    (f"{DOWNLOAD}/بانک_اطلاعاتی_قطعات_نسخه_پنجم.xlsx", "01_DATABASE"),
    (f"{DOWNLOAD}/index.html", "02_WEBSITE"),
    (f"{DOWNLOAD}/manifest.json", "02_WEBSITE"),
    (f"{DOWNLOAD}/sw.js", "02_WEBSITE"),
    (f"{DOWNLOAD}/icon.svg", "02_WEBSITE"),
]

def pick_base():
    for b in CANDIDATE_BASES:
        try:
            os.makedirs(b, exist_ok=True)
            t = os.path.join(b, ".test")
            open(t, "w", encoding="utf-8").write("x")
            os.remove(t)
            return b
        except Exception:
            continue
    return None

def main():
    base = pick_base()
    if not base:
        print("❌ No writable path")
        return
    print(f"📁 Base: {base}")

    for sub in STRUCTURE:
        os.makedirs(os.path.join(base, sub), exist_ok=True)
    print("✅ Folder structure ready")

    for src, sub in FILES:
        if not os.path.exists(src):
            print(f"⚠️  Missing: {os.path.basename(src)}")
            continue
        name, ext = os.path.splitext(os.path.basename(src))
        dst = os.path.join(base, sub, f"{name}__{STAMP}{ext}")
        shutil.copy2(src, dst)
        size = os.path.getsize(dst)
        print(f"✅ {os.path.basename(src)} ({size:,} bytes) → {sub}/")

    print(f"\n🎉 Backup complete at {STAMP}")

if __name__ == "__main__":
    main()
