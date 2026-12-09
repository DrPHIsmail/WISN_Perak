import os
import re
import json
import pandas as pd
import numpy as np

OUT_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "outputs")
DATA_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "data")

records = json.load(open(os.path.join(OUT_DIR, "all_108_parsed.json")))
df = pd.read_csv(os.path.join(OUT_DIR, "master_108_wisn.csv"))

print("=== A. PAIRWISE DUPLICATE / COPY-PASTE WORKLOAD CHECK ACROSS DISTRICTS ===")
for unit in df["unit"].unique():
    urecs = [r for r in records if r["unit"] == unit]
    for i in range(len(urecs)):
        for j in range(i + 1, len(urecs)):
            r1, r2 = urecs[i], urecs[j]
            v1 = [h["annual_workload"] or 0.0 for h in r1["hsa_rows"]]
            v2 = [h["annual_workload"] or 0.0 for h in r2["hsa_rows"]]
            if len(v1) == len(v2) and len(v1) > 0:
                matches = sum(1 for a, b in zip(v1, v2) if abs(a - b) < 1e-6)
                if matches == len(v1) or matches >= len(v1) - 1:
                    print(f"  [HSA NEAR-IDENTICAL] {unit}: {r1['pkd']} vs {r2['pkd']} -> {matches}/{len(v1)} identical! v1={v1[:8]}...")
            # Also check IAS vectors (sheet_ias_hrs)
            iv1 = [x["sheet_ias_hrs"] for x in r1["ias_rows"]]
            iv2 = [x["sheet_ias_hrs"] for x in r2["ias_rows"]]
            if len(iv1) == len(iv2) and len(iv1) > 0 and sum(iv1) > 0:
                imatches = sum(1 for a, b in zip(iv1, iv2) if abs(a - b) < 1e-6)
                if imatches == len(iv1):
                    print(f"  [IAS 100% IDENTICAL] {unit}: {r1['pkd']} vs {r2['pkd']} -> total_ias_hrs={sum(iv1)}")

print("\n=== B. EXACT OVERWRITTEN IAS ROWS IN KPAS, PRIMER, TB_KUSTA ===")
for r in records:
    for ir in r["ias_rows"]:
        if abs(ir["sheet_ias_hrs"] - ir["true_ias_hrs"]) > 1e-3:
            print(f"  {r['unit']:8s} | {r['pkd']:24s} | R{ir['row']:02d} {ir['activity'][:42]:42s} | hrs={ir['hrs_yr']} * n={ir['n_staff']} => C*D={ir['true_ias_hrs']}, sheet_E={ir['sheet_ias_hrs']} (form={ir['ias_form']})")

print("\n=== C. IAS n_staff > ACTUAL DOCTORS (DEC 2024) AUDIT ===")
n_exceed_cases = []
for r in records:
    act = r["act24"] if r["act24"] is not None else 0.0
    ceil_headcount = max(1.0, math.ceil(act)) if "math" in globals() else max(1.0, int(np.ceil(act)))
    exceed_rows = []
    for ir in r["ias_rows"]:
        if ir["n_staff"] and ir["n_staff"] > act and ir["sheet_ias_hrs"] > 0:
            # Flag especially where n_staff > ceil(act) (i.e. even more people than physical headcount!)
            if ir["n_staff"] > np.ceil(act - 1e-9):
                exceed_rows.append((ir["row"], ir["activity"][:38], ir["n_staff"], ir["sheet_ias_hrs"]))
    if exceed_rows:
        print(f"  {r['unit']:8s} | {r['pkd']:24s} | Act24={act} | {len(exceed_rows)} rows exceed physical headcount: {exceed_rows[:4]}")

print("\n=== D. DOMAIN WORKLOAD CONSISTENCY & OUTLIERS ===")
print("1) VEKTOR: Notifications (R13) vs Registered Cases (R14) vs Outbreaks (R17):")
for r in [x for x in records if x["unit"] == "VEKTOR"]:
    n13 = r["hsa_rows"][0]["annual_workload"]
    n14 = r["hsa_rows"][1]["annual_workload"]
    n17 = r["hsa_rows"][4]["annual_workload"]
    wt17 = r["hsa_rows"][4]["wt_text"]
    print(f"  {r['pkd']:25s}: Notif={n13:6.0f}, Reg={n14:6.0f} (ratio={n13/n14 if n14 else 0:.2f}), Outbreaks={n17:4.0f} ({wt17}), HSA={r['true_hsa']:.3f}, Req={r['recalc_req']:.3f}")

print("\n2) TB_KUSTA: Notif (R13) vs Reg (R15) vs ContactScreen (R17) vs Deaths (R19) vs Outreach (R25, 48h/prog):")
for r in [x for x in records if x["unit"] == "TB_KUSTA"]:
    h = r["hsa_rows"]
    print(f"  {r['pkd']:25s}: Notif={h[0]['annual_workload']:5.0f}, Reg={h[2]['annual_workload']:4.0f}, Contacts_R17={h[4]['annual_workload']:4.0f}, Deaths={h[6]['annual_workload']:3.0f}, Outreach48h={h[12]['annual_workload']:3.0f}, LTBI={h[15]['annual_workload']:4.0f} | SheetHSA={r['sheet_hsa']:.3f}, TrueHSA={r['true_hsa']:.3f}")

print("\n3) PKS: 2024 Examined Students (E13) vs Enrolment Target & Non-PKS Clinic Work in IAS (Row 50):")
import openpyxl
wb_pks = openpyxl.load_workbook(os.path.join(DATA_DIR, "WISN PKS.xlsx"), data_only=True)
ws_enr = wb_pks["jumlah sekolah dan enrolmen 202"]
enr_map = {}
for row_i in range(4, 16):
    dname = ws_enr.cell(row_i, 2).value
    target_exam = ws_enr.cell(row_i, 7).value
    total_cov = ws_enr.cell(row_i, 11).value
    n_sch = sum(ws_enr.cell(row_i, c).value or 0 for c in [12, 13, 14])
    from comprehensive_wisn_engine import normalize_pkd
    enr_map[normalize_pkd(dname)] = (target_exam, total_cov, n_sch)

for r in [x for x in records if x["unit"] == "PKS"]:
    exam24 = r["hsa_rows"][0]["annual_workload"]
    hpv = r["hsa_rows"][1]["annual_workload"]
    treat = r["hsa_rows"][2]["annual_workload"]
    thal_lab = r["hsa_rows"][3]["annual_workload"]
    thal_ida = r["hsa_rows"][4]["annual_workload"]
    thal_gen = r["hsa_rows"][5]["annual_workload"]
    kk_ias = r["ias_rows"][-1]["sheet_ias_hrs"]
    tgt, tot_c, n_sch = enr_map.get(r["pkd"], (0, 0, 0))
    print(f"  {r['pkd']:25s}: Exam24={exam24:6.0f} vs Target={tgt:6.0f} ({exam24/tgt*100:5.1f}%), Treat={treat:5.0f}, ThalLab={thal_lab:5.0f}, ThalGen={thal_gen:4.0f}, Schools={n_sch:3.0f}, KK_Clinic_IAS_hrs={kk_ias:4.0f} | Req={r['recalc_req']:.2f}, Act={r['act24']}")

print("\n4) PRIMER vs UPKA: VERBATIM INTER-UNIT DUPLICATED IAS ACTIVITIES BY DISTRICT:")
dup_keywords = [
    ("MEET", "penyelaras meet", "program meet"),
    ("RMK_Dev_Paper", "projek rmk", "projek rmk"),
    ("Pelan_Induk", "pelan induk fasiliti", "pelan induk fasiliti"),
    ("IPTA_Students", "pelajar ipta", "pelajar ipta"),
    ("MO_Placement", "penempatan pegawai perubatan", "penempatan pegawai perubatan"),
    ("MO_Relief", "penggantian pegawai perubatan", "penggantian pegawai perubatan"),
    ("Dev_Monitoring", "pemantauan kerja-kerja dan projek pembangunan", "pemantauan kerja-kerja dan projek pembangunan"),
    ("MO_Reten_JKN", "data reten dan perjawatan pegawai perubatan", "data reten dan perjawatan pegawai perubatan"),
    ("Tatatertib", "lembaga tatatertib", "lembaga tatatertib"),
    ("SISPAA", "aduan sispaa", "aduan sispaa"),
]
primer_by_pkd = {r["pkd"]: r for r in records if r["unit"] == "PRIMER"}
upka_by_pkd = {r["pkd"]: r for r in records if r["unit"] == "UPKA"}

for pkd in primer_by_pkd:
    pr = primer_by_pkd[pkd]
    up = upka_by_pkd[pkd]
    both_claimed = []
    both_hrs_primer = 0.0
    both_hrs_upka = 0.0
    for label, kw_p, kw_u in dup_keywords:
        p_hrs = sum(x["sheet_ias_hrs"] for x in pr["ias_rows"] if kw_p in x["activity"].lower())
        u_hrs = sum(x["sheet_ias_hrs"] for x in up["ias_rows"] if kw_u in x["activity"].lower())
        # Note: UPKA also has SISPAA in HSA row 2!
        if label == "SISPAA":
            u_hsa_sispaa = sum(x["true_row_req"] * 1696.0 for x in up["hsa_rows"] if "sispaa" in x["activity"].lower())
            u_hrs += u_hsa_sispaa
        if p_hrs > 0 and u_hrs > 0:
            both_claimed.append(f"{label}(P:{p_hrs:.0f}h,U:{u_hrs:.0f}h)")
            both_hrs_primer += p_hrs
            both_hrs_upka += u_hrs
    print(f"  {pkd:25s}: {len(both_claimed)} overlaps | Primer_dup={both_hrs_primer:4.0f}h ({both_hrs_primer/1696:.2f} FTE), UPKA_dup={both_hrs_upka:4.0f}h ({both_hrs_upka/1696:.2f} FTE) | {both_claimed}")
