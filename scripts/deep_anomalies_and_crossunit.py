import os
import json
import pandas as pd
import numpy as np
from collections import Counter, defaultdict

OUT_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "outputs")

records = json.load(open(os.path.join(OUT_DIR, "all_108_parsed.json")))
discs = json.load(open(os.path.join(OUT_DIR, "discrepancies.json")))
df = pd.read_csv(os.path.join(OUT_DIR, "master_108_wisn.csv"))

print("=== 1. DETAILED DISCREPANCIES SAMPLE / BREAKDOWN ===")
for d in discs:
    if d["type"] not in ("SHEET_REQUIRED_FORMULA_ERROR", "TRUNCATED_OR_WRONG_CAS_SUM", "TRUNCATED_OR_WRONG_HSA_SUM", "TRUNCATED_OR_WRONG_IAS_SUM", "SUMMARY_VS_SHEET_HSA_MISMATCH") or d["unit"] in ("TB_KUSTA", "VEKTOR"):
        print(" ", d)

print("\n=== 2. AWT AUDIT ACROSS ALL 108 SHEETS ===")
awt_set = set()
for r in records:
    awt_set.add((r["unit"], tuple(r["awt_vals"]), r["awt_hours"]))
print("Unique AWT configurations:", awt_set)

print("\n=== 3. WITHIN-UNIT ACTIVITY STANDARD VARIATIONS ACROSS 12 DISTRICTS ===")
for unit in df["unit"].unique():
    urecs = [r for r in records if r["unit"] == unit]
    print(f"\n--- UNIT: {unit} ---")
    # Check HSA count, CAS count, IAS count variations
    counts = Counter((r["hsa_count"], r["cas_count"], r["ias_count"]) for r in urecs)
    print(f"  Row counts (HSA, CAS, IAS): {dict(counts)}")
    if len(counts) > 1:
        for r in urecs:
            print(f"    {r['pkd']:26s}: HSA={r['hsa_count']}, CAS={r['cas_count']}, IAS={r['ias_count']}")

    # Check HSA standard variations by row index (when count matches modal)
    modal_hsa = counts.most_common(1)[0][0][0]
    for idx in range(modal_hsa):
        rates = {}
        sws = {}
        act_names = set()
        wts = set()
        for r in urecs:
            if idx < len(r["hsa_rows"]):
                hr = r["hsa_rows"][idx]
                act_names.add(hr["activity"][:50])
                wts.add(hr["wt_text"])
                rv = round(hr["rate_val"], 6) if hr["rate_val"] is not None else None
                sv = round(hr["sw_val"], 3) if hr["sw_val"] is not None else None
                rates.setdefault(rv, []).append(r["pkd"])
                sws.setdefault(sv, []).append(r["pkd"])
        if len(rates) > 1 or len(sws) > 1:
            print(f"  [HSA idx {idx+1}] {list(act_names)[0]} | wt_texts={wts}")
            print(f"    rates={ {k: len(v) for k,v in rates.items()} } details={ {k: v for k,v in rates.items() if len(v)<=4} }")
            print(f"    SWs  ={ {k: len(v) for k,v in sws.items()} }")

    # Check CAS standard variations
    modal_cas = counts.most_common(1)[0][0][1]
    for idx in range(modal_cas):
        pcts = {}
        hrs = {}
        act_names = set()
        for r in urecs:
            if idx < len(r["cas_rows"]):
                cr = r["cas_rows"][idx]
                act_names.add(cr["activity"][:50])
                pv = round(cr["sheet_pct"], 5)
                hv = round(cr["hrs_yr"], 2) if cr["hrs_yr"] is not None else None
                pcts.setdefault(pv, []).append(r["pkd"])
                hrs.setdefault(hv, []).append(r["pkd"])
        if len(pcts) > 1 or len(hrs) > 1:
            print(f"  [CAS idx {idx+1}] {list(act_names)[0]}")
            print(f"    hrs_yr={ {k: v for k,v in hrs.items()} }")
            print(f"    pcts  ={ {k: v for k,v in pcts.items()} }")

    # Check IAS unit hours variations & n_staff > 1 or n_staff > act24
    modal_ias = counts.most_common(1)[0][0][2]
    for idx in range(modal_ias):
        hrs = {}
        n_gt1 = []
        act_names = set()
        wts = set()
        for r in urecs:
            if idx < len(r["ias_rows"]):
                ir = r["ias_rows"][idx]
                act_names.add(ir["activity"][:50])
                wts.add(ir["wt_text"])
                hv = round(ir["hrs_yr"], 2) if ir["hrs_yr"] is not None else None
                hrs.setdefault(hv, []).append(r["pkd"])
                if ir["n_staff"] and ir["n_staff"] > 1:
                    n_gt1.append((r["pkd"], ir["n_staff"], ir["hrs_yr"], ir["sheet_ias_hrs"]))
        if len(hrs) > 1 or n_gt1:
            print(f"  [IAS idx {idx+1}] {list(act_names)[0]} | wt={list(wts)[:2]}")
            if len(hrs) > 1:
                print(f"    hrs_yr variations ({len(hrs)} distinct): { {k: v for k,v in hrs.items()} }")
            if n_gt1:
                print(f"    n_staff > 1: {n_gt1}")

print("\n=== 4. MISSING / BLANK DATA & METADATA AUDIT ===")
for unit in df["unit"].unique():
    urecs = [r for r in records if r["unit"] == unit]
    blank_hsa_wl = sum(sum(1 for h in r["hsa_rows"] if h["workload_is_blank"]) for r in urecs)
    zero_hsa_wl = sum(sum(1 for h in r["hsa_rows"] if h["annual_workload"] == 0) for r in urecs)
    tot_hsa_cells = sum(len(r["hsa_rows"]) for r in urecs)
    blank_ias_n = sum(sum(1 for i in r["ias_rows"] if i["n_is_blank"]) for r in urecs)
    blank_ias_h = sum(sum(1 for i in r["ias_rows"] if i["hrs_is_blank"]) for r in urecs)
    tot_ias_cells = sum(len(r["ias_rows"]) for r in urecs)
    blank_coord = sum(1 for r in urecs if len(r["meta"]["r3"].split("|")) < 2 and ":" not in r["meta"]["r3"][-3:] and len(r["meta"]["r3"]) < 25)
    blank_warrant = sum(1 for r in urecs if r["warrant"] is None)
    print(f"  {unit:9s}: HSA blank={blank_hsa_wl}/{tot_hsa_cells}, zero={zero_hsa_wl}/{tot_hsa_cells} | IAS blank_hrs={blank_ias_h}/{tot_ias_cells}, blank_n={blank_ias_n}/{tot_ias_cells} | Warrant_None={blank_warrant}/12")

print("\n=== 5. COORDINATOR NAMES & DESIGNATIONS ACROSS ALL 108 SHEETS ===")
for r in records:
    m2, m3, m4 = r["meta"]["r2"], r["meta"]["r3"], r["meta"]["r4"]
    if any(len(x) > 22 for x in (m2, m3, m4)) or "DR" in (m3 + m4).upper() or "UD" in (m3 + m4).upper():
        print(f"  {r['unit']:9s} | {r['pkd']:25s} | {m3} | {m4}")
