#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""PARTINO DATA — Audit v5 (READ-ONLY)"""

import os
from datetime import datetime
from collections import Counter
from openpyxl import load_workbook

V5_PATH = "/storage/emulated/0/Download/بانک_اطلاعاتی_قطعات_نسخه_پنجم.xlsx"

CANDIDATE_BASES = [
    "/storage/emulated/0/Android/data/ru.iiec.pydroid3/files/PARTINO_DATA_BACKUP",
    "/storage/emulated/0/Download/PARTINO_DATA_BACKUP",
]

STAMP = datetime.now().strftime("%Y%m%d_%H%M%S")
REPORT_FILE = None
ERRORS = []
WARNINGS = []

def norm(v):
    if v is None: return ""
    if isinstance(v, datetime): return v.strftime("%Y-%m-%d")
    return str(v).strip()

def log(m=""):
    print(m)
    if REPORT_FILE:
        open(REPORT_FILE, "a", encoding="utf-8").write(m + "\n")

def ok(m):   log(f"   ✅ {m}")
def warn(m): WARNINGS.append(m); log(f"   ⚠️  {m}")
def err(m):  ERRORS.append(m); log(f"   ❌ {m}")
def info(m): log(f"   ℹ️  {m}")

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
    global REPORT_FILE
    base = pick_base()
    if not base:
        print("❌ No writable path")
        return
    rep_dir = os.path.join(base, "04_DOCUMENTATION")
    os.makedirs(rep_dir, exist_ok=True)
    REPORT_FILE = os.path.join(rep_dir, f"Audit_v5_Report_{STAMP}.txt")
    open(REPORT_FILE, "w", encoding="utf-8").close()

    log("PARTINO DATA — Audit v5")
    log(f"Source: {V5_PATH}")
    log(f"Report: {REPORT_FILE}\n")

    if not os.path.exists(V5_PATH):
        err(f"v5 not found: {V5_PATH}")
        return
    info(f"File size: {os.path.getsize(V5_PATH):,} bytes")

    wb = load_workbook(V5_PATH, data_only=True)

    expected = ["Lists", "Categories", "Brands", "Sources", "Parts",
                "AttributeDefs", "Attributes", "Compatibility",
                "ResearchQueue", "راهنما", "Manufacturers", "PartCodes",
                "PartSources", "PartRelations", "Verifications", "ChangeLog", "Units"]
    missing = [s for s in expected if s not in wb.sheetnames]
    if missing:
        for s in missing: err(f"Missing sheet: {s}")
    else:
        ok(f"All 17 sheets present")
    info(f"Total sheets: {len(wb.sheetnames)}\n")

    ws_parts = wb["Parts"]
    parts = []
    pids = []
    for row in ws_parts.iter_rows(min_row=2, values_only=True):
        pid = norm(row[0])
        if not pid: continue
        lvl = row[14] if len(row) > 14 else 0
        parts.append({"id": pid, "mpn": norm(row[5]),
                      "level": lvl if lvl is not None else 0})
        pids.append(pid)
    info(f"Total parts: {len(parts)}")

    dup = [k for k, c in Counter(pids).items() if c > 1]
    if dup: err(f"Duplicate IDs: {dup}")
    else: ok("Duplicate IDs: 0")

    mpns = [p["mpn"].lower() for p in parts if p["mpn"]]
    dmp = [k for k, c in Counter(mpns).items() if c > 1]
    if dmp: err(f"Duplicate MPNs: {dmp}")
    else: ok("Duplicate MPNs: 0")

    l0 = sum(1 for p in parts if p["level"] == 0)
    l2 = sum(1 for p in parts if p["level"] == 2)
    l3 = sum(1 for p in parts if p["level"] == 3)
    info(f"Level: 0={l0} | 2={l2} | 3={l3}")
    ok(f"Verified parts: {l2 + l3}")

    att_count = 0
    for row in wb["Attributes"].iter_rows(min_row=2, values_only=True):
        if norm(row[0]): att_count += 1
    info(f"Total attributes: {att_count}")

    counts = {
        "Manufacturers": sum(1 for r in wb["Manufacturers"].iter_rows(min_row=2, values_only=True) if r[0]),
        "PartCodes":     sum(1 for r in wb["PartCodes"].iter_rows(min_row=2, values_only=True) if r[0]),
        "PartSources":   sum(1 for r in wb["PartSources"].iter_rows(min_row=2, values_only=True) if r[0]),
        "Verifications": sum(1 for r in wb["Verifications"].iter_rows(min_row=2, values_only=True) if r[0]),
        "ChangeLog":     sum(1 for r in wb["ChangeLog"].iter_rows(min_row=2, values_only=True) if r[0]),
        "Units":         sum(1 for r in wb["Units"].iter_rows(min_row=2, values_only=True) if r[0]),
    }
    for k, v in counts.items(): info(f"{k}: {v}")

    log("\n══════════════════════════════════════════════════════════════════")
    log("AUDIT v5 — SUMMARY")
    log("══════════════════════════════════════════════════════════════════")
    log(f"Parts              : {len(parts)}")
    log(f"Attributes         : {att_count}")
    log(f"Level 2 parts      : {l2}")
    log(f"Level 3 parts      : {l3}")
    log(f"Verifications      : {counts['Verifications']}")
    log(f"ChangeLog          : {counts['ChangeLog']}")
    log(f"Errors             : {len(ERRORS)}")
    log(f"Warnings           : {len(WARNINGS)}")
    log(f"\nReport: {REPORT_FILE}")

if __name__ == "__main__":
    main()
