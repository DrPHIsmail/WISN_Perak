import os
import re
import json
import shutil
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches

OUT_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "outputs")
CHART_DIR = os.path.join(OUT_DIR, "charts")
ARTIFACT_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "outputs", "charts")
os.makedirs(CHART_DIR, exist_ok=True)

records = json.load(open(os.path.join(OUT_DIR, "all_108_parsed.json")))
df = pd.read_csv(os.path.join(OUT_DIR, "master_108_wisn.csv"))

# WHO WISN Manual Table 4 Fractional Rounding Function
def who_round(val):
    if val <= 0:
        return 0
    if val < 1.0:
        # For sub-1.0 unit requirements, WHO rounding to integer facility post = 1 if standalone, or >0.5
        return 1 if val > 0.1 else 0
    whole = int(np.floor(val))
    frac = val - whole
    # WHO threshold: 1.1, 2.2, 3.3, 4.4, 5.5 (0.1 * whole up to 0.5)
    thresh = min(0.5, 0.1 * whole)
    return whole if frac <= thresh + 1e-9 else whole + 1

# Build Tier 3: Task-Force Methodologically Cleaned & De-Duplicated Benchmark
upka_by_pkd = {r["pkd"]: r for r in records if r["unit"] == "UPKA"}

dup_kw_pairs = [
    ("penyelaras meet", "program meet"),
    ("projek rmk", "projek rmk"),
    ("pelan induk fasiliti", "pelan induk fasiliti"),
    ("pelajar ipta", "pelajar ipta"),
    ("penempatan pegawai perubatan", "penempatan pegawai perubatan"),
    ("penggantian pegawai perubatan", "penggantian pegawai perubatan"),
    ("pemantauan kerja-kerja dan projek pembangunan", "pemantauan kerja-kerja dan projek pembangunan"),
    ("data reten dan perjawatan pegawai perubatan", "data reten dan perjawatan pegawai perubatan"),
    ("lembaga tatatertib", "lembaga tatatertib"),
    ("aduan sispaa", "aduan sispaa"),
]

# Also read PKS enrolment target
import openpyxl
DATA_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "data")
wb_pks = openpyxl.load_workbook(os.path.join(DATA_DIR, "WISN PKS.xlsx"), data_only=True)
ws_enr = wb_pks["jumlah sekolah dan enrolmen 202"]
pks_target_map = {}
for row_i in range(4, 16):
    dname = str(ws_enr.cell(row_i, 2).value or "").upper().strip()
    tgt = float(ws_enr.cell(row_i, 7).value or 0)
    if "KINTA" in dname: pks_target_map["Kinta"] = tgt
    elif "LARUT" in dname: pks_target_map["Larut, Matang dan Selama"] = tgt
    elif "MANJUNG" in dname: pks_target_map["Manjung"] = tgt
    elif "KANGSAR" in dname: pks_target_map["Kuala Kangsar"] = tgt
    elif "KERIAN" in dname: pks_target_map["Kerian"] = tgt
    elif "HILIR" in dname: pks_target_map["Hilir Perak"] = tgt
    elif "TENGAH" in dname: pks_target_map["Perak Tengah"] = tgt
    elif "BATANG" in dname: pks_target_map["Batang Padang"] = tgt
    elif "KAMPAR" in dname: pks_target_map["Kampar"] = tgt
    elif "MUAL" in dname: pks_target_map["Muallim"] = tgt
    elif "HULU" in dname: pks_target_map["Hulu Perak"] = tgt
    elif "BAGAN" in dname: pks_target_map["Bagan Datuk"] = tgt

tier_rows = []
for r in records:
    unit = r["unit"]
    pkd = r["pkd"]
    awt = 1696.0
    act = r["act24"] if r["act24"] is not None else 0.0
    ceil_act = max(1.0, float(int(np.ceil(act - 1e-9)))) if act > 0 else 1.0

    # Tier 2 (Formula-corrected as-entered)
    t2_hsa = r["true_hsa"]
    t2_tcas = r["true_tcas"]
    t2_caf = r["true_caf"]
    t2_iaf = r["true_iaf"]
    t2_req = r["recalc_req"]

    # Tier 3 (Methodologically Cleaned & De-duplicated)
    t3_hsa = t2_hsa
    t3_tcas = t2_tcas
    t3_iaf = t2_iaf

    if unit == "MCH":
        # Fix CAS Row 25 '8 jam setiap bulan' -> 96h instead of 92h (+4h/1696 = +0.002358)
        # Fix HSA Row 14 '12 jam setiap mesyuarat' -> rate=1/12=0.083333 instead of 0.083
        # Cap IAS n_staff <= ceil_act
        t3_hsa = 0.0
        for h in r["hsa_rows"]:
            wl = h["annual_workload"] or 0.0
            rate = (1.0 / 12.0) if "12 jam" in h["wt_text"] else h["rate_val"]
            t3_hsa += wl / (rate * awt) if rate else 0.0
        t3_tcas = (106 + 96 + 48 + 52 + 52 + 24) / awt
        ias_h = 0.0
        for ir in r["ias_rows"]:
            n_eff = min(ir["n_staff"] or 0.0, ceil_act)
            ias_h += (ir["hrs_yr"] or 0.0) * n_eff
        t3_iaf = ias_h / awt

    elif unit == "PRIMER":
        # 1) Remove duplicate CAS Row 30 ('Penyeliaan ke atas fasiliti primer' 192h, already in HSA Row 18)
        # 2) Harmonize Kuala Kangsar CAS Row 27 ('Memberi ceramah' 240h -> modal 12h) and Bagan Datuk Row 23 (26h -> modal 104h '2 jam/minggu')
        t3_tcas = (104 + 12 + 416 + 104 + 12 + 28 + 52) / awt  # 728 / 1696 = 0.429245 -> CAF=1.7521
        # Wait: also test without 8h/wk data analysis inflation? Keep modal 728h (excluding duplicate supervision 192h)
        # 3) Remove verbatim inter-unit IAS duplicates already claimed in UPKA, fix Kuala Kangsar overwritten IAS to modal C*D, cap n_staff <= ceil_act
        up = upka_by_pkd[pkd]
        ias_h = 0.0
        for ir in r["ias_rows"]:
            alow = ir["activity"].lower()
            is_dup = False
            for kw_p, kw_u in dup_kw_pairs:
                if kw_p in alow:
                    u_claimed = sum(x["sheet_ias_hrs"] for x in up["ias_rows"] if kw_u in x["activity"].lower())
                    if kw_p == "aduan sispaa":
                        u_claimed += sum(x["true_row_req"] * awt for x in up["hsa_rows"] if "sispaa" in x["activity"].lower())
                    if u_claimed > 0:
                        is_dup = True
                        break
            if not is_dup:
                n_eff = min(ir["n_staff"] or 0.0, ceil_act)
                ias_h += (ir["hrs_yr"] or 0.0) * n_eff
        t3_iaf = ias_h / awt

    elif unit == "TB_KUSTA":
        # 1) Fix HSA Row 28 LTBI ('1 jam / kes' -> rate 1.0 instead of 2.0)
        # 2) Fix Batang Padang Row 17 contact screening (237 contacts -> 79 index cases, matching all other 11 PKDs)
        t3_hsa = 0.0
        for idx, h in enumerate(r["hsa_rows"]):
            wl = h["annual_workload"] or 0.0
            rate = h["rate_val"]
            if "ltbi" in h["activity"].lower():
                rate = 1.0
            if pkd == "Batang Padang" and idx in (4, 5) and wl == 237.0:
                wl = 79.0
            t3_hsa += wl / (rate * awt) if rate else 0.0
        # 3) Fix CAS: Remove AWT double-counted Kursus (60h) and duplicate second 17h/mo report analysis row (204h) -> (204+288+132+60)=684h/1696 = 40.33% (CAF=1.6759)
        t3_tcas = (204 + 288 + 132 + 60) / awt
        # 4) Align IAS hours to stated text ('5 jam sebulan'=60, '8 jam setahun'=8, '2 jam sebulan'=24, '24 jam setahun'=24) & cap n_staff <= ceil_act
        ias_h = 0.0
        for ir in r["ias_rows"]:
            wt = ir["wt_text"].lower()
            hrs = ir["hrs_yr"] or 0.0
            if "5 jam sebulan" in wt and hrs == 120.0: hrs = 60.0
            elif "8 jam setahun" in wt and hrs == 80.0: hrs = 8.0
            elif "2 jam sebulan" in wt and hrs == 8.0: hrs = 24.0
            elif "24 jam setahun" in wt and hrs == 80.0: hrs = 24.0
            # Respect Muallim's zeroed-out unassigned duties
            if ir["sheet_ias_hrs"] == 0:
                continue
            n_eff = min(ir["n_staff"] or 1.0, ceil_act)
            ias_h += hrs * n_eff
        t3_iaf = ias_h / awt

    elif unit == "NCDC":
        # Fix broken weekly/monthly C-column formulas:
        # Rows with '4 jam/ minggu' (=4/52), '8 jam / minggu' (=8/52), '2 jam / minggu' (=2/52) where E is number of clinics/activities or monitoring:
        # And 'Verbal Atopsy' ('8 jam / bulan' or '4 jam / bulan' -> =8/260 treated each VA case as 32.5h! Fix VA to 4 jam/kes -> rate=0.25, and weekly monitoring rows to actual annual hours capped at stated weekly rate * 52 weeks!)
        t3_hsa = 0.0
        for h in r["hsa_rows"]:
            wl = h["annual_workload"] or 0.0
            rf = h["rate_form"]
            wt = h["wt_text"].lower()
            if "/52" in rf:
                # Stated X hours/week: if wl > 0, cap or compute true weekly hours (X * 52 / 1696) if routine weekly monitoring, or if wl is sessions, X hours/session!
                # Wait: look at Definisi & values: E17 (NHSI clinic)=20, E21 (MyChampion)=4 (quarters!), E23 (Cancer)=4 (quarters!), E27 (PSR)=0..4, E28 (OSCA)=0..4
                # If E=4 quarters and standard is X jam/minggu, X jam/minggu = X*52 hrs/yr ONLY if done weekly, OR if each quarterly review takes X hours, it's X*wl hrs!
                # Let's check actual hours if each unit in E takes X hours (e.g. 4h, 8h, 2h per session/report):
                m = re.search(r"=(\d+)/52", rf)
                hrs_per_unit = float(m.group(1)) if m else (1.0 / h["rate_val"])
                t3_hsa += (wl * hrs_per_unit) / awt
            elif "/260" in rf:
                # Verbal autopsy: 4 hours per VA case verification (or 8 hours/month = max 96h/yr)
                m = re.search(r"=(\d+)/260", rf)
                hrs_per_va = float(m.group(1)) if m else 8.0
                t3_hsa += (wl * hrs_per_va) / awt
            else:
                t3_hsa += h["true_row_req"]

    elif unit == "VEKTOR":
        # Harmonize modal activity standards across all 12 districts & fix exact reciprocals (1/16=0.0625, 1/24=0.04167, 1/20=0.05, 1/50=0.02, 1/4=0.25)
        t3_hsa = 0.0
        for idx, h in enumerate(r["hsa_rows"]):
            wl = h["annual_workload"] or 0.0
            alow = h["activity"].lower()
            if "semakan siasatan kes denggi" in alow: rate = 6.0          # 10 min
            elif "kawalan kes denggi" in alow: rate = 3.0                 # 20 min
            elif "kematian denggi" in alow and "mesyuarat" not in alow: rate = 1.0 / 16.0
            elif "mesyuarat semakan kematian denggi" in alow: rate = 0.25 # 4 jam
            elif "pengurusan wabak denggi" in alow: rate = 1.0 / 20.0     # modal 20 jam/wabak (8/12 PKDs)
            elif "single kes malaria" in alow: rate = 1.0 / 16.0          # text says 16 jam/kes (fix 0.25 bug!)
            elif "kluster/wabak malaria" in alow: rate = 1.0 / 50.0       # modal 50 jam/wabak (fix 0.05 bug!)
            elif "kematian malaria: menjalankan" in alow: rate = 1.0 / 24.0
            elif "penyelarasan kematian malaria" in alow: rate = 0.25     # text says 4 jam/kes (fix 0.5 bug!)
            elif "filariasis" in alow: rate = 1.0 / 16.0
            elif "keutamaan 1/2/3" in alow: rate = 1.0 / 8.0              # modal 8 jam/bulan
            else: rate = h["rate_val"]
            t3_hsa += wl / (rate * awt) if rate else 0.0
        t3_tcas = (212 + 240 + 40 + 60) / awt

    elif unit == "PKS":
        # Remove non-PKS clinic duties ('Melakukan kerja-kerja klinikal di KKIA/JPL' = 416h/doctor) from PKS requirement
        kk_hrs = r["ias_rows"][-1]["sheet_ias_hrs"] if "klinikal" in r["ias_rows"][-1]["activity"].lower() or "kllinikal" in r["ias_rows"][-1]["activity"].lower() else 0.0
        t3_iaf = (r["sum_sheet_ias_hrs"] - kk_hrs) / awt

    elif unit == "KPAS":
        # Fix Kinta n_staff=2 double-counting on district-wide facility count audits (JKK 64h & OSHWA 152h)
        # And convert raw patient counts in Row 70 (>40yo exam, 3 pts/hr) for Kerian (235->78.3h), Muallim (127->42.3h), Bagan Datuk/Hilir Perak (76->25.3h)
        ias_h = r["sum_sheet_ias_hrs"]
        if pkd == "Kinta":
            ias_h -= (64.0 + 152.0)  # remove duplicate 2x multiplier on facility-total hours
        if pkd == "Kerian":
            ias_h -= (235.0 - 235.0 / 3.0)
        elif pkd == "Muallim":
            ias_h -= (127.0 - 127.0 / 3.0)
        elif pkd in ("Bagan Datuk", "Hilir Perak"):
            ias_h -= (76.0 - 76.0 / 3.0)
        t3_iaf = ias_h / awt

    elif unit == "UPKA":
        # Fix Row 44 '15 jam sebulan' -> 180h if active (or keep as-is; keep conservative fix: cap n_staff <= ceil_act)
        pass

    elif unit == "CDC":
        # Fix exact reciprocals (1/24=0.041667 instead of 0.04, 1/16=0.0625 instead of 0.06, 1/240=0.004167 instead of 0.004) & cap IAS n_staff <= ceil_act
        t3_hsa = 0.0
        for h in r["hsa_rows"]:
            wl = h["annual_workload"] or 0.0
            wt = h["wt_text"].lower()
            rate = h["rate_val"]
            if "24 jam" in wt and abs(rate - 0.04) < 1e-4: rate = 1.0 / 24.0
            elif "16 jam" in wt and abs(rate - 0.06) < 1e-4: rate = 1.0 / 16.0
            elif "240 jam" in wt and abs(rate - 0.004) < 1e-5: rate = 1.0 / 240.0
            t3_hsa += wl / (rate * awt) if rate else 0.0
        ias_h = 0.0
        for ir in r["ias_rows"]:
            n_eff = min(ir["n_staff"] or 0.0, ceil_act)
            ias_h += (ir["hrs_yr"] or 0.0) * n_eff
        t3_iaf = ias_h / awt

    t3_caf = 1.0 / (1.0 - t3_tcas)
    t3_req = (t3_hsa * t3_caf) + t3_iaf

    # Also compute PKS 100% Enrolment Target requirement
    pks_full_enr_req = t3_req
    if unit == "PKS":
        exam24 = r["hsa_rows"][0]["annual_workload"] or 0.0
        tgt = pks_target_map.get(pkd, exam24)
        if tgt > exam24:
            add_hsa = (tgt - exam24) / (12.0 * awt)
            pks_full_enr_req = ((t3_hsa + add_hsa) * t3_caf) + t3_iaf

    # Merge summary reported values
    sub = df[(df["unit"] == unit) & (df["pkd"] == pkd)].iloc[0]

    tier_rows.append({
        "unit": unit,
        "pkd": pkd,
        "sum_req": sub["sum_req"],
        "t2_req": t2_req,
        "t3_req": t3_req,
        "pks_enr_req": pks_full_enr_req,
        "sum_act24": sub["sum_act24"],
        "sheet_act24": act,
        "sheet_act25": sub["sheet_act25"],
        "sum_warrant": sub["sum_warrant"],
        "t2_hsa": t2_hsa,
        "t2_caf_uplift": t2_hsa * (t2_caf - 1.0),
        "t2_iaf": t2_iaf,
        "t2_caf": t2_caf,
        "t3_hsa": t3_hsa,
        "t3_caf_uplift": t3_hsa * (t3_caf - 1.0),
        "t3_iaf": t3_iaf,
        "t3_caf": t3_caf,
        "t2_ratio": act / t2_req if t2_req > 0 else np.nan,
        "t3_ratio": act / t3_req if t3_req > 0 else np.nan,
        "t2_who_round": who_round(t2_req),
        "t3_who_round": who_round(t3_req),
    })

tdf = pd.DataFrame(tier_rows)
tdf.to_csv(os.path.join(OUT_DIR, "synthesized_3tier_wisn.csv"), index=False)

print("=== THREE-TIER UNIT SUMMARY (PERAK STATE TOTALS) ===")
u_sum = tdf.groupby("unit", sort=False).agg(
    T1_Reported_Req=("sum_req", "sum"),
    T2_FormulaFixed_Req=("t2_req", "sum"),
    T3_Cleaned_Req=("t3_req", "sum"),
    Actual_Dec24_Sum=("sum_act24", "sum"),
    Actual_Dec24_Sheet=("sheet_act24", "sum"),
    T2_HSA=("t2_hsa", "sum"),
    T2_CAF_Uplift=("t2_caf_uplift", "sum"),
    T2_IAF=("t2_iaf", "sum"),
    T2_WHO_Rounded_Sum=("t2_who_round", "sum"),
    T3_WHO_Rounded_Sum=("t3_who_round", "sum"),
)
u_sum["T1_Ratio"] = u_sum["Actual_Dec24_Sum"] / u_sum["T1_Reported_Req"]
u_sum["T2_Ratio"] = u_sum["Actual_Dec24_Sheet"] / u_sum["T2_FormulaFixed_Req"]
u_sum["T3_Ratio"] = u_sum["Actual_Dec24_Sheet"] / u_sum["T3_Cleaned_Req"]
u_sum["T2_Gap"] = u_sum["Actual_Dec24_Sheet"] - u_sum["T2_FormulaFixed_Req"]
u_sum["T3_Gap"] = u_sum["Actual_Dec24_Sheet"] - u_sum["T3_Cleaned_Req"]
print(u_sum.round(2).to_string())
print("\nSTATE TOTALS:")
print(u_sum[["T1_Reported_Req", "T2_FormulaFixed_Req", "T3_Cleaned_Req", "Actual_Dec24_Sum", "Actual_Dec24_Sheet", "T2_WHO_Rounded_Sum", "T3_WHO_Rounded_Sum", "T2_Gap", "T3_Gap"]].sum().round(2).to_string())
print(f"PKS with 100% Enrolment Coverage: {tdf[tdf['unit']=='PKS']['pks_enr_req'].sum():.2f} FTE (vs T3 {tdf[tdf['unit']=='PKS']['t3_req'].sum():.2f} FTE)")

print("\n=== DISTRICT (PKD) TOTALS ACROSS ALL 9 UNITS ===")
pkd_order = [
    "Kinta", "Larut, Matang dan Selama", "Manjung", "Hilir Perak", "Kerian",
    "Kuala Kangsar", "Batang Padang", "Perak Tengah", "Hulu Perak", "Kampar",
    "Muallim", "Bagan Datuk"
]
p_sum = tdf.groupby("pkd").agg(
    T1_Reported_Req=("sum_req", "sum"),
    T2_FormulaFixed_Req=("t2_req", "sum"),
    T3_Cleaned_Req=("t3_req", "sum"),
    Actual_Sheet=("sheet_act24", "sum"),
    UnitByUnit_WHO_Rounded_T3=("t3_who_round", "sum"),
).reindex(pkd_order)
p_sum["Cluster_Pooled_WHO_Rounded_T3"] = p_sum["T3_Cleaned_Req"].apply(who_round)
p_sum["T2_Ratio"] = p_sum["Actual_Sheet"] / p_sum["T2_FormulaFixed_Req"]
p_sum["T3_Ratio"] = p_sum["Actual_Sheet"] / p_sum["T3_Cleaned_Req"]
p_sum["T3_Gap"] = p_sum["Actual_Sheet"] - p_sum["T3_Cleaned_Req"]
print(p_sum.round(2).to_string())
print("Pooled PKD WHO Rounded Sum (T3):", p_sum["Cluster_Pooled_WHO_Rounded_T3"].sum(), "vs Unit-by-Unit WHO Rounded Sum (T3):", p_sum["UnitByUnit_WHO_Rounded_T3"].sum())

# AWT Sensitivity Analysis (on Tier 2 & Tier 3)
# Note: when AWT changes from 1696 to AWT_new:
# HSA_new = HSA_old * (1696 / AWT_new)
# TCAS_new = TCAS_old * (1696 / AWT_new)  [for fixed annual/monthly/weekly hours; note daily hours like 1h/day * AWT_days stays constant % of AWT, approximate conservative scaling on annual hours]
# IAF_new = IAF_old * (1696 / AWT_new)
print("\n=== AWT SENSITIVITY ANALYSIS (STATEWIDE REQUIRED FTE) ===")
awt_scenarios = [
    ("Baseline (20d AL, 0d Mat -> 212d / 1,696h)", 1696.0),
    ("Scenario A: Standard Civil Service AL (25d AL -> 207d / 1,656h)", 1656.0),
    ("Scenario B: 25d AL + Maternity/Paternity Pool 7d (200d / 1,600h)", 1600.0),
    ("Scenario C: 25d AL + Maternity 10d + CME/EL 5d (192d / 1,536h)", 1536.0),
]
awt_results = []
for label, awt_new in awt_scenarios:
    scale = 1696.0 / awt_new
    # Recompute exact nonlinear CAF + HSA + IAF scaling
    t2_tot = 0.0
    t3_tot = 0.0
    for _, row in tdf.iterrows():
        t2_tcas_old = 1.0 - (1.0 / row["t2_caf"])
        t3_tcas_old = 1.0 - (1.0 / row["t3_caf"])
        # ~75% of CAS is monthly/weekly/annual fixed hours (scales with 1/AWT), ~25% is per-working-day (constant %)
        t2_tcas_new = t2_tcas_old * (0.25 + 0.75 * scale)
        t3_tcas_new = t3_tcas_old * (0.25 + 0.75 * scale)
        t2_tot += (row["t2_hsa"] * scale) / (1.0 - t2_tcas_new) + (row["t2_iaf"] * scale)
        t3_tot += (row["t3_hsa"] * scale) / (1.0 - t3_tcas_new) + (row["t3_iaf"] * scale)
    awt_results.append((label, awt_new, t2_tot, t3_tot))
    print(f"  {label:64s}: T2={t2_tot:6.2f} FTE | T3={t3_tot:6.2f} FTE")

# ==============================================================================
# GENERATE 4 PUBLICATION-GRADE CHARTS
# ==============================================================================
plt.rcParams["font.sans-serif"] = "DejaVu Sans"
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8

unit_labels = {
    "CDC": "CDC (Communicable Disease)",
    "KPAS": "KPAS (Occup. & Env. Health)",
    "MCH": "MCH (Maternal & Child Health)",
    "NCDC": "NCDC (Non-Communicable Disease)",
    "PKS": "PKS (School Health Service)",
    "PRIMER": "PRIMER (Primary Care Mgmt)",
    "TB_KUSTA": "TB & KUSTA (TB/Leprosy)",
    "UPKA": "UPKA (Public Health Dev./Quality)",
    "VEKTOR": "VEKTOR (Vector-Borne Disease)",
}

# --- CHART 1: Reported vs Formula-Corrected vs Cleaned vs Actual by Unit ---
fig, ax = plt.subplots(figsize=(11.5, 6.5), dpi=220)
units_sorted = u_sum.sort_values("T2_FormulaFixed_Req", ascending=True).index.tolist()
y = np.arange(len(units_sorted))
h = 0.20

b1 = ax.barh(y + 1.5*h, [u_sum.loc[u, "T1_Reported_Req"] for u in units_sorted], height=h, label="Tier 1: Reported in Summary Sheet", color="#94A3B8", edgecolor="white")
b2 = ax.barh(y + 0.5*h, [u_sum.loc[u, "T2_FormulaFixed_Req"] for u in units_sorted], height=h, label="Tier 2: Formula-Corrected WHO WISN (As-Entered)", color="#DC2626", edgecolor="white")
b3 = ax.barh(y - 0.5*h, [u_sum.loc[u, "T3_Cleaned_Req"] for u in units_sorted], height=h, label="Tier 3: Task-Force Cleaned & De-Duplicated WISN", color="#2563EB", edgecolor="white")
b4 = ax.barh(y - 1.5*h, [u_sum.loc[u, "Actual_Dec24_Sheet"] for u in units_sorted], height=h, label="Actual Doctors (Dec 2024, District Sheets)", color="#10B981", edgecolor="white")

for bars, col in [(b1, "#475569"), (b2, "#991B1B"), (b3, "#1E40AF"), (b4, "#065F46")]:
    for bar in bars:
        w = bar.get_width()
        ax.text(w + 0.3, bar.get_y() + bar.get_height()/2, f"{w:.1f}", va="center", ha="left", fontsize=7.5, color=col, fontweight="bold")

ax.set_yticks(y)
ax.set_yticklabels([unit_labels[u] for u in units_sorted], fontsize=9.5, fontweight="bold")
ax.set_xlabel("Medical Officer Full-Time Equivalents (FTE)", fontsize=10, fontweight="bold")
ax.set_title("Perak PKD Medical Officer WISN by Program Unit:\nReported vs. Formula-Corrected vs. Methodologically Cleaned Requirements", fontsize=12, fontweight="bold", pad=12)
ax.set_xlim(0, 44.5)
ax.grid(axis="x", linestyle="--", alpha=0.4)
ax.legend(loc="center right", bbox_to_anchor=(0.99, 0.42), frameon=True, facecolor="white", framealpha=0.96, fontsize=8.5)

# Callout annotations for MCH and PRIMER bugs in clean right-hand whitespace
mch_idx = units_sorted.index("MCH")
pr_idx = units_sorted.index("PRIMER")
ax.annotate("MCH Bug: =SUM(HSA, CAF, IAF)\ninflated Req by +13.9 FTE!", xy=(22.24, mch_idx + 1.5*h), xytext=(26.8, mch_idx - 0.15),
            arrowprops=dict(arrowstyle="->", color="#DC2626", lw=1.3), fontsize=8.2, color="#991B1B", fontweight="bold",
            bbox=dict(boxstyle="round,pad=0.35", fc="#FEF2F2", ec="#DC2626", lw=0.9))
ax.annotate("PRIMER Bug: Truncated SUM()\nomitted +14.6 FTE of rows!", xy=(33.85, pr_idx + 0.5*h), xytext=(30.0, pr_idx - 1.35),
            arrowprops=dict(arrowstyle="->", color="#DC2626", lw=1.3), fontsize=8.2, color="#991B1B", fontweight="bold",
            bbox=dict(boxstyle="round,pad=0.35", fc="#FEF2F2", ec="#DC2626", lw=0.9))

plt.tight_layout()
p1 = os.path.join(CHART_DIR, "fig1_reported_vs_corrected_by_unit.png")
plt.savefig(p1)
plt.close()

# --- CHART 2: 12 Districts x 9 Units Heatmap of Formula-Corrected & Cleaned WISN Ratios ---
fig, axes = plt.subplots(1, 2, figsize=(15, 6.8), dpi=220, sharey=True)
units_col_order = ["NCDC", "TB_KUSTA", "PRIMER", "KPAS", "CDC", "VEKTOR", "PKS", "UPKA", "MCH"]
short_pkd = {
    "Kinta": "Kinta",
    "Larut, Matang dan Selama": "LMS",
    "Manjung": "Manjung",
    "Hilir Perak": "Hilir Perak",
    "Kerian": "Kerian",
    "Kuala Kangsar": "Kuala Kangsar",
    "Batang Padang": "Batang Padang",
    "Perak Tengah": "Perak Tengah",
    "Hulu Perak": "Hulu Perak",
    "Kampar": "Kampar",
    "Muallim": "Muallim",
    "Bagan Datuk": "Bagan Datuk",
}

from matplotlib.colors import BoundaryNorm, ListedColormap
# WHO WISN Ratio color bands: <0.30 (Extremely High), 0.30-0.49 (Very High), 0.50-0.69 (High), 0.70-0.89 (Mod High), 0.90-1.19 (Normal), >=1.20 (Low)
cmap = ListedColormap(["#7F1D1D", "#DC2626", "#F97316", "#FACC15", "#22C55E", "#38BDF8"])
bounds = [0.0, 0.30, 0.50, 0.70, 0.90, 1.20, 4.0]
norm = BoundaryNorm(bounds, cmap.N)

for ax_i, (col_metric, title_sub) in enumerate([
    ("t2_ratio", "A. Tier 2: Formula-Corrected WISN Ratio\n(Fixing Excel Formula & Link Errors Only)"),
    ("t3_ratio", "B. Tier 3: Task-Force Cleaned WISN Ratio\n(De-Duplicated & Standard-Harmonized)"),
]):
    piv = tdf.pivot(index="pkd", columns="unit", values=col_metric).reindex(index=pkd_order, columns=units_col_order)
    im = axes[ax_i].imshow(piv.values, cmap=cmap, norm=norm, aspect="auto")
    axes[ax_i].set_xticks(np.arange(len(units_col_order)))
    axes[ax_i].set_xticklabels([u.replace("_", "\n") for u in units_col_order], fontsize=8.5, fontweight="bold")
    if ax_i == 0:
        axes[ax_i].set_yticks(np.arange(len(pkd_order)))
        axes[ax_i].set_yticklabels([short_pkd[p] for p in pkd_order], fontsize=9.5, fontweight="bold")
    axes[ax_i].set_title(title_sub, fontsize=10.5, fontweight="bold", pad=10)

    for r_idx in range(len(pkd_order)):
        for c_idx in range(len(units_col_order)):
            val = piv.values[r_idx, c_idx]
            txt_col = "white" if (val < 0.50 or val >= 0.90 and val < 1.20) else "#111827"
            if val >= 1.20:
                txt_col = "#0F172A"
            flag = ""
            # Mark copy-paste duplicate CDC Bagan Datuk / Muallim
            if units_col_order[c_idx] == "CDC" and pkd_order[r_idx] in ("Muallim", "Bagan Datuk"):
                flag = "*"
            axes[ax_i].text(c_idx, r_idx, f"{val:.2f}{flag}", ha="center", va="center", fontsize=8, fontweight="bold", color=txt_col)

legend_patches = [
    mpatches.Patch(color="#7F1D1D", label="<0.30 Extremely High Pressure"),
    mpatches.Patch(color="#DC2626", label="0.30–0.49 Very High Pressure"),
    mpatches.Patch(color="#F97316", label="0.50–0.69 High Pressure"),
    mpatches.Patch(color="#FACC15", label="0.70–0.89 Moderately High"),
    mpatches.Patch(color="#22C55E", label="0.90–1.19 Normal (Balanced)"),
    mpatches.Patch(color="#38BDF8", label="≥1.20 Low Pressure (Surplus)"),
]
fig.legend(handles=legend_patches, loc="lower center", ncol=6, fontsize=8, frameon=True, bbox_to_anchor=(0.5, -0.01))
fig.suptitle("Perak Medical Officer Workload Pressure Matrix Across All 12 Districts & 9 Units (* = Duplicate Copy-Pasted Data)", fontsize=12, fontweight="bold", y=0.99)
plt.tight_layout(rect=[0, 0.05, 1, 0.95])
p2 = os.path.join(CHART_DIR, "fig2_wisn_ratio_heatmap.png")
plt.savefig(p2)
plt.close()

# --- CHART 3: Workload Component Decomposition (HSA vs CAF Support Uplift vs IAF) ---
fig, ax = plt.subplots(figsize=(11, 5.8), dpi=220)
u_dec = u_sum.loc[units_sorted]
x = np.arange(len(units_sorted))
w_bar = 0.55

hsa_vals = u_dec["T2_HSA"].values
caf_vals = u_dec["T2_CAF_Uplift"].values
iaf_vals = u_dec["T2_IAF"].values
tots = hsa_vals + caf_vals + iaf_vals

ax.bar(x, hsa_vals, width=w_bar, label="Core Health Service Activities (HSA)", color="#1D4ED8")
ax.bar(x, caf_vals, width=w_bar, bottom=hsa_vals, label="Support Activities Uplift [HSA × (CAF − 1)]", color="#F59E0B")
ax.bar(x, iaf_vals, width=w_bar, bottom=hsa_vals + caf_vals, label="Additional Activities (IAF)", color="#8B5CF6")

for i in range(len(x)):
    non_hsa_pct = (caf_vals[i] + iaf_vals[i]) / tots[i] * 100
    ax.text(x[i], tots[i] + 0.45, f"{tots[i]:.1f} FTE\n({non_hsa_pct:.0f}% non-HSA)", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color="#1E293B")

ax.set_xticks(x)
ax.set_xticklabels([u.replace("_", "\n") for u in units_sorted], fontsize=9, fontweight="bold")
ax.set_ylabel("Formula-Corrected Required MO (FTE)", fontsize=10, fontweight="bold")
ax.set_title("Structural Composition of Required Staffing (Tier 2): Core Service vs. Support (CAF) vs. Individual Allowance (IAF)\nHighlighting Units Dominated by Administrative Allowances (>50% Non-HSA)", fontsize=11, fontweight="bold", pad=12)
ax.set_ylim(0, max(tots) * 1.18)
ax.grid(axis="y", linestyle="--", alpha=0.4)
ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
plt.tight_layout()
p3 = os.path.join(CHART_DIR, "fig3_workload_decomposition.png")
plt.savefig(p3)
plt.close()

# --- CHART 4: District Staffing Gap & AWT / Rounding Sensitivity ---
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(14, 5.8), dpi=220, gridspec_kw={"width_ratios": [1.35, 1.0]})

y_d = np.arange(len(pkd_order))[::-1]
ax1.barh(y_d + 0.18, p_sum["T2_FormulaFixed_Req"], height=0.26, label="Tier 2 Required (Formula-Fixed)", color="#EF4444", alpha=0.85)
ax1.barh(y_d - 0.08, p_sum["T3_Cleaned_Req"], height=0.26, label="Tier 3 Required (Cleaned Benchmark)", color="#2563EB")
ax1.scatter(p_sum["Actual_Sheet"], y_d, color="#10B981", edgecolor="#064E3B", s=75, zorder=5, label="Reported Actual FTE (Sum of 9 Units)")

for idx_p, pkd_name in enumerate(pkd_order):
    yd_val = y_d[idx_p]
    r3 = p_sum.loc[pkd_name, "T3_Cleaned_Req"]
    ac = p_sum.loc[pkd_name, "Actual_Sheet"]
    gap = ac - r3
    ax1.text(max(p_sum.loc[pkd_name, "T2_FormulaFixed_Req"], ac) + 0.4, yd_val,
             f"T3: {r3:.1f} | Act: {ac:.1f} ({gap:+.1f})", va="center", fontsize=7.8, fontweight="bold", color="#1E293B")

ax1.set_yticks(y_d)
ax1.set_yticklabels([short_pkd[p] for p in pkd_order], fontsize=9.5, fontweight="bold")
ax1.set_xlabel("Medical Officer FTE Across All 9 PKD Units", fontsize=9.5, fontweight="bold")
ax1.set_title("A. District-Level PKD Staffing Demand vs. Summed Actual FTE", fontsize=10.5, fontweight="bold")
ax1.set_xlim(0, max(p_sum["T2_FormulaFixed_Req"]) * 1.30)
ax1.grid(axis="x", linestyle="--", alpha=0.4)
ax1.legend(loc="lower right", fontsize=8)

# Right panel: State total across Policy / AWT / Rounding Scenarios
scen_names = [
    "Reported\nSummary (T1)",
    "Formula-Fixed\n1,696h (T2)",
    "Cleaned\n1,696h (T3)",
    "Cleaned + PKS\n100% Enrol.",
    "T3 @ 1,656h\n(25d AL)",
    "T3 @ 1,600h\n(25d AL+7d Mat)",
    "T3 Pooled PKD\nWHO Rounded",
    "T3 Unit-by-Unit\nWHO Rounded",
]
pks_delta = tdf[tdf["unit"] == "PKS"]["pks_enr_req"].sum() - tdf[tdf["unit"] == "PKS"]["t3_req"].sum()
scen_vals = [
    u_sum["T1_Reported_Req"].sum(),
    u_sum["T2_FormulaFixed_Req"].sum(),
    u_sum["T3_Cleaned_Req"].sum(),
    u_sum["T3_Cleaned_Req"].sum() + pks_delta,
    awt_results[1][3],
    awt_results[2][3],
    p_sum["Cluster_Pooled_WHO_Rounded_T3"].sum(),
    u_sum["T3_WHO_Rounded_Sum"].sum(),
]
scen_cols = ["#94A3B8", "#EF4444", "#2563EB", "#3B82F6", "#6366F1", "#4F46E5", "#0D9488", "#D97706"]

xs = np.arange(len(scen_names))
bars_s = ax2.bar(xs, scen_vals, color=scen_cols, width=0.58)
ax2.axhline(u_sum["Actual_Dec24_Sheet"].sum(), color="#10B981", linestyle="--", linewidth=1.8, label=f"Sheet Actual Sum ({u_sum['Actual_Dec24_Sheet'].sum():.1f} FTE)")

for b in bars_s:
    hv = b.get_height()
    ax2.text(b.get_x() + b.get_width()/2, hv + 2.0, f"{hv:.1f}", ha="center", va="bottom", fontsize=8.2, fontweight="bold")

ax2.set_xticks(xs)
ax2.set_xticklabels(scen_names, rotation=32, ha="right", fontsize=8, fontweight="bold")
ax2.set_ylabel("Perak Total PKD Medical Officers (FTE / Posts)", fontsize=9.5, fontweight="bold")
ax2.set_title("B. Statewide MO Requirement Sensitivity:\nCorrections, Enrolment, AWT Leave & WHO Rounding", fontsize=10.5, fontweight="bold")
ax2.set_ylim(0, max(scen_vals) * 1.15)
ax2.grid(axis="y", linestyle="--", alpha=0.4)
ax2.legend(loc="lower right", fontsize=8.5)

plt.tight_layout()
p4 = os.path.join(CHART_DIR, "fig4_district_total_gap_and_awt_sensitivity.png")
plt.savefig(p4)
plt.close()

# Copy all 4 charts to Artifact Directory for direct embedding
for p in [p1, p2, p3, p4]:
    shutil.copy2(p, os.path.join(ARTIFACT_DIR, os.path.basename(p)))

print("\nGenerated and copied 4 charts to artifact directory successfully.")
