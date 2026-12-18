#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PARTINO DATA — Universal Batch Apply Script
For each batch: change BATCH_NAME and BATCH array, run.
"""

import os
import shutil
from datetime import datetime
from openpyxl import load_workbook

V5_PATH = "/storage/emulated/0/Download/بانک_اطلاعاتی_قطعات_نسخه_پنجم.xlsx"

CANDIDATE_BASES = [
    "/storage/emulated/0/Android/data/ru.iiec.pydroid3/files/PARTINO_DATA_BACKUP",
    "/storage/emulated/0/Download/PARTINO_DATA_BACKUP",
]

STAMP = datetime.now().strftime("%Y%m%d_%H%M%S")
NOW   = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
TODAY = datetime.now().strftime("%Y-%m-%d")

# ═══════════════════════════════════════════════════════════════════
# BATCH DATA — این را برای هر Batch جدید تغییر دهید
# ═══════════════════════════════════════════════════════════════════
BATCH_NAME = "batch_6"

BATCH = [
    # اینجا ۴ قطعهٔ جدید را اضافه کنید
    # مثال:
    # {
    #     "part_id": "P-0017", "mpn": "6004DDU", "level": 2,
    #     "fixes": {},
    #     "attrs": [
    #         ("AD-033", 0.069), ("AD-034", 13000), ("AD-035", 0.212),
    #         ("AD-036", "SKF Explorer"), ("AD-037", "CN"), ("AD-038", "P6"),
    #         ("AD-039", "Contact seal"), ("AD-040", "Both sides"),
    #         ("AD-041", "Cylindrical"), ("AD-042", "Bearing steel"),
    #     ],
    #     "source_url": "https://www.skf.com/.../productid-6004DDU",
    #     "source_page": "SKF Product Page (PDF)",
    #     "snippet": "...",
    # },
]

# ═══════════════ Helpers ═══════════════
def norm(v):
    if v is None: return ""
    if isinstance(v, datetime): return v.strftime("%Y-%m-%d")
    return str(v).strip()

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

def get_col(ws, part):
    for ci in range(1, ws.max_column + 1):
        h = ws.cell(1, ci).value
        if h and part in str(h):
            return ci
    return None

def next_id(ws, prefix, width=4):
    n_max = 0
    for r in ws.iter_rows(min_row=2, values_only=True):
        cid = str(r[0] or "")
        if cid.startswith(prefix):
            try:
                n = int(cid.split("-")[1])
                if n > n_max: n_max = n
            except Exception:
                pass
    return f"{prefix}-{n_max+1:0{width}d}"

def main():
    if not BATCH:
        print("⚠️  BATCH array is empty. Add parts first.")
        print("   Edit BATCH at the top of this script.")
        return

    base = pick_base()
    if not base:
        print("❌ No writable path")
        return

    rep_dir = os.path.join(base, "04_DOCUMENTATION")
    os.makedirs(rep_dir, exist_ok=True)
    rep_file = os.path.join(rep_dir, f"{BATCH_NAME}_Apply_Report_{STAMP}.txt")
    open(rep_file, "w", encoding="utf-8").close()

    def log(m=""):
        print(m)
        with open(rep_file, "a", encoding="utf-8") as f:
            f.write(m + "\n")

    log("═" * 70)
    log(f"PARTINO DATA — BATCH APPLY: {BATCH_NAME}")
    log("═" * 70)
    log(f"Started : {NOW}")
    log(f"Source  : {V5_PATH}")
    log(f"Parts   : {[b['part_id'] for b in BATCH]}")
    log("")

    if not os.path.exists(V5_PATH):
        log(f"❌ v5 not found: {V5_PATH}")
        return

    bak_path = V5_PATH.replace(".xlsx", f"_{BATCH_NAME}_backup.xlsx")
    shutil.copy2(V5_PATH, bak_path)
    log(f"✅ Backup: {os.path.basename(bak_path)}")

    try:
        wb = load_workbook(V5_PATH)
    except Exception as e:
        log(f"❌ Cannot load v5: {e}")
        return
    log(f"✅ Loaded v5: {len(wb.sheetnames)} sheets\n")

    ws_parts = wb["Parts"]
    ws_att = wb["Attributes"]
    ws_ps = wb["PartSources"]
    ws_vr = wb["Verifications"]
    ws_cl = wb["ChangeLog"]

    ci_level = get_col(ws_parts, "Level") or 15
    ci_ps_part = get_col(ws_ps, "Part_ID") or 2
    ci_ps_url  = get_col(ws_ps, "Exact_URL") or 4
    ci_ps_page = get_col(ws_ps, "Page_Number") or 5
    ci_ps_snip = get_col(ws_ps, "Snippet") or 6
    ci_ps_acc  = get_col(ws_ps, "Accessed_At") or 7
    ci_ps_ev   = get_col(ws_ps, "Evidence_Level") or 8

    max_att = 0
    for r in ws_att.iter_rows(min_row=2, values_only=True):
        aid = norm(r[0])
        if aid.startswith("ATT-"):
            try:
                n = int(aid.split("-")[1])
                if n > max_att: max_att = n
            except Exception:
                pass
    next_att = max_att + 1

    existing_pairs = set()
    for r in ws_att.iter_rows(min_row=2, values_only=True):
        existing_pairs.add((norm(r[1]), norm(r[2])))

    errors = []
    processed = 0

    for item in BATCH:
        pid = item["part_id"]
        log("─" * 70)
        log(f"▶ {pid} ({item['mpn']})")
        log("─" * 70)

        part_row = None
        for ri in range(2, ws_parts.max_row + 1):
            if norm(ws_parts.cell(ri, 1).value) == pid:
                part_row = ri
                break
        if not part_row:
            log(f"   ❌ Part {pid} not found")
            errors.append(f"{pid} not found")
            continue

        old_lvl = ws_parts.cell(part_row, ci_level).value
        ws_parts.cell(part_row, ci_level, item["level"])
        log(f"   ✅ Level: {old_lvl} → {item['level']}")

        for adid, (old_v, new_v) in item.get("fixes", {}).items():
            found = False
            for ri in range(2, ws_att.max_row + 1):
                if (norm(ws_att.cell(ri, 2).value) == pid and
                        norm(ws_att.cell(ri, 3).value) == adid):
                    ws_att.cell(ri, 4, new_v)
                    ws_att.cell(ri, 7, "تأییدشده")
                    log(f"   ✅ FIX {adid}: {old_v} → {new_v}")
                    cl_id = next_id(ws_cl, "CL")
                    ws_cl.append([cl_id, NOW, "apply_batch", "Attribute",
                                  f"{pid}/{adid}", "value", str(old_v),
                                  str(new_v), "Datasheet correction",
                                  "v5", "v5"])
                    found = True
                    break
            if not found:
                log(f"   ⚠️  FIX {adid} not found")

        added = 0
        for adid, val in item.get("attrs", []):
            if (pid, adid) in existing_pairs:
                continue
            aid = f"ATT-{next_att:04d}"
            ws_att.append([aid, pid, adid, val, "", "SRC-101",
                           "تأییدشده", f"{BATCH_NAME} verification"])
            existing_pairs.add((pid, adid))
            next_att += 1
            added += 1
        log(f"   ✅ Attributes added: {added}")

        ps_updated = False
        for ri in range(2, ws_ps.max_row + 1):
            if norm(ws_ps.cell(ri, ci_ps_part).value) == pid:
                ws_ps.cell(ri, ci_ps_url, item["source_url"])
                ws_ps.cell(ri, ci_ps_page, item["source_page"])
                ws_ps.cell(ri, ci_ps_snip, item["snippet"])
                ws_ps.cell(ri, ci_ps_acc, TODAY)
                ws_ps.cell(ri, ci_ps_ev, item["level"])
                ps_updated = True
                break
        if ps_updated:
            log(f"   ✅ PartSources updated")
        else:
            errors.append(f"{pid} PartSources not found")

        vr_id = next_id(ws_vr, "VR")
        ws_vr.append([vr_id, "Part", pid, "Eisa Bahrami", "Author",
                      "Approved", item["level"],
                      item["snippet"][:200], TODAY,
                      f"Source: {item['source_url']}"])
        log(f"   ✅ Verification: {vr_id}")

        cl_id = next_id(ws_cl, "CL")
        ws_cl.append([cl_id, NOW, "apply_batch", "Part", pid,
                      "Level", str(old_lvl), str(item["level"]),
                      f"{BATCH_NAME} verification ({item['mpn']})",
                      "v5", "v5"])
        log(f"   ✅ ChangeLog: {cl_id}")

        processed += 1

    try:
        wb.save(V5_PATH)
        log("")
        log(f"✅ v5 saved ({os.path.getsize(V5_PATH):,} bytes)")
    except Exception as e:
        log(f"❌ Save failed: {e}")
        return

    log("")
    log("═" * 70)
    log(f"{BATCH_NAME} — SUMMARY")
    log("═" * 70)
    log(f"Parts processed : {processed}")
    log(f"Errors          : {len(errors)}")
    if errors:
        log("\nErrors:")
        for e in errors:
            log(f"   • {e}")
    else:
        log("\n🎉 BATCH APPLY SUCCEEDED — no errors")
    log(f"\n📄 Report: {rep_file}")

if __name__ == "__main__":
    main()
