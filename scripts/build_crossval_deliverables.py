import os
import json
import shutil
import numpy as np
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import matplotlib.pyplot as plt

OUT_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "outputs")
REP_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "repaired_workbooks")
CHART_DIR = os.path.join(OUT_DIR, "charts")
ARTIFACT_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "outputs", "charts")

PKDS = [
    "Kinta", "Larut, Matang dan Selama", "Manjung", "Kuala Kangsar",
    "Batang Padang", "Hilir Perak", "Kerian", "Kampar",
    "Hulu Perak", "Perak Tengah", "Muallim", "Bagan Datuk"
]
MATCHED_7 = ["PRIMER", "NCDC", "VEKTOR", "UPKA", "TB_KUSTA", "CDC", "MCH"]
OMITTED_2 = ["PKS", "KPAS"]
ALL_10 = ["PRIMER", "PKS", "NCDC", "VEKTOR", "UPKA", "TB_KUSTA", "CDC", "KPAS", "MCH", "HIVSTD"]

base_df = pd.read_csv(os.path.join(OUT_DIR, "final_repaired_benchmarks.csv"))
df_sim = pd.read_csv(os.path.join(OUT_DIR, "compiled_pkd_sensitivity_all.csv"))

def who_round(val):
    if val <= 0: return 0
    if val < 1.0: return 1 if val > 0.1 else 0
    w = int(np.floor(val))
    thresh = min(0.5, 0.1 * w)
    return w if (val - w) <= thresh + 1e-9 else w + 1

# Prepare Unit Summary @ 1600h and 1656h
b_u = base_df.groupby("unit").agg(
    Act_2024=("act24", "sum"),
    Base24_1600=("req", "sum"),
    Base24_1656=("req_1656", "sum"),
    Base24_HSA_1600=("hsa", "sum"),
    Base24_IAF_1600=("iaf", "sum"),
)
b_u["Base24_CAF_Uplift_1600"] = b_u["Base24_1600"] - b_u["Base24_HSA_1600"] - b_u["Base24_IAF_1600"]

h1600 = df_sim[(df_sim["awt"] == 1600) & (df_sim["mode"] == "Harmonized")]
h1656 = df_sim[(df_sim["awt"] == 1656) & (df_sim["mode"] == "Harmonized")]
l1600 = df_sim[(df_sim["awt"] == 1600) & (df_sim["mode"] == "Literal") & (df_sim["tier"] == "unadj")]

p1600 = h1600.pivot_table(index="unit", columns="tier", values="req", aggfunc="sum")[["unadj", "min_gate", "mult", "core33"]]
p1600.columns = ["S1_Unadj_1600", "S2_CadreMin_1600", "S3_CombMult_1600", "S4_Core33_1600"]
p1600_hsa = h1600[h1600["tier"] == "unadj"].groupby("unit")["hsa"].sum().rename("S1_HSA_1600")

p1656 = h1656.pivot_table(index="unit", columns="tier", values="req", aggfunc="sum")[["unadj", "min_gate", "mult", "core33"]]
p1656.columns = ["S1_Unadj_1656", "S2_CadreMin_1656", "S3_CombMult_1656", "S4_Core33_1656"]

plit = l1600.groupby("unit")["req"].sum().rename("S1_Literal_1600")

utbl = b_u.reindex(ALL_10).join(p1600_hsa).join(p1600).join(plit).join(p1656)

# Fill PKS and KPAS carry-over rows for 10-unit system views (with optional proportional necessity benchmark noted separately)
utbl_full = utbl.copy()
for u_om in OMITTED_2:
    for col in ["S1_Unadj_1600", "S2_CadreMin_1600", "S3_CombMult_1600", "S4_Core33_1600", "S1_Literal_1600"]:
        utbl_full.loc[u_om, col] = utbl_full.loc[u_om, "Base24_1600"]
    for col in ["S1_Unadj_1656", "S2_CadreMin_1656", "S3_CombMult_1656", "S4_Core33_1656"]:
        utbl_full.loc[u_om, col] = utbl_full.loc[u_om, "Base24_1656"]
utbl_full.loc["HIVSTD", ["Act_2024", "Base24_1600", "Base24_1656", "Base24_HSA_1600", "Base24_IAF_1600", "Base24_CAF_Uplift_1600"]] = 0.0

# District Summary @ 1600h & 1656h
b_d7 = base_df[base_df["unit"].isin(MATCHED_7)].groupby("pkd").agg(Act7=("act24", "sum"), Base7_1600=("req", "sum"), Base7_1656=("req_1656", "sum")).reindex(PKDS)
b_d2 = base_df[base_df["unit"].isin(OMITTED_2)].groupby("pkd").agg(Act2=("act24", "sum"), Omit2_1600=("req", "sum"), Omit2_1656=("req_1656", "sum")).reindex(PKDS)
b_d9 = base_df.groupby("pkd").agg(Act9=("act24", "sum"), Base9_1600=("req", "sum"), Base9_1656=("req_1656", "sum")).reindex(PKDS)

d_s7_1600 = h1600[h1600["unit"].isin(MATCHED_7)].pivot_table(index="pkd", columns="tier", values="req", aggfunc="sum").reindex(PKDS)
d_hiv_1600 = h1600[h1600["unit"] == "HIVSTD"].pivot_table(index="pkd", columns="tier", values="req", aggfunc="sum").reindex(PKDS)
d_s7_1656 = h1656[h1656["unit"].isin(MATCHED_7)].pivot_table(index="pkd", columns="tier", values="req", aggfunc="sum").reindex(PKDS)
d_hiv_1656 = h1656[h1656["unit"] == "HIVSTD"].pivot_table(index="pkd", columns="tier", values="req", aggfunc="sum").reindex(PKDS)

dtbl = pd.DataFrame({
    "Act_9U": b_d9["Act9"],
    "Act_7Matched": b_d7["Act7"],
    "Base24_7U_1600": b_d7["Base7_1600"],
    "S1_Unadj_7U_1600": d_s7_1600["unadj"],
    "S2_CadreMin_7U_1600": d_s7_1600["min_gate"],
    "S3_CombMult_7U_1600": d_s7_1600["mult"],
    "Base24_9U_1600": b_d9["Base9_1600"],
    "S1_Unadj_9U_1600": d_s7_1600["unadj"] + b_d2["Omit2_1600"],
    "S1_Unadj_10U_HIV_1600": d_s7_1600["unadj"] + b_d2["Omit2_1600"] + d_hiv_1600["unadj"],
    "S2_CadreMin_9U_1600": d_s7_1600["min_gate"] + b_d2["Omit2_1600"],
    "S2_CadreMin_10U_HIV_1600": d_s7_1600["min_gate"] + b_d2["Omit2_1600"] + d_hiv_1600["min_gate"],
    "S3_CombMult_10U_HIV_1600": d_s7_1600["mult"] + b_d2["Omit2_1600"] + d_hiv_1600["mult"],
    "Base24_9U_1656": b_d9["Base9_1656"],
    "S1_Unadj_10U_HIV_1656": d_s7_1656["unadj"] + b_d2["Omit2_1656"] + d_hiv_1656["unadj"],
    "S2_CadreMin_10U_HIV_1656": d_s7_1656["min_gate"] + b_d2["Omit2_1656"] + d_hiv_1656["min_gate"],
})
dtbl["Pooled_Base24_1600"] = dtbl["Base24_9U_1600"].apply(who_round)
dtbl["Pooled_S1_10U_1600"] = dtbl["S1_Unadj_10U_HIV_1600"].apply(who_round)
dtbl["Pooled_S2_10U_1600"] = dtbl["S2_CadreMin_10U_HIV_1600"].apply(who_round)

dtbl.to_csv(os.path.join(OUT_DIR, "crossval_district_summary.csv"))
utbl.to_csv(os.path.join(OUT_DIR, "crossval_unit_summary.csv"))

# ==============================================================================
# 1. GENERATE DIAGNOSTIC CHARTS (FIG 5 & FIG 6)
# ==============================================================================
plt.rcParams["font.sans-serif"] = "DejaVu Sans"

# Fig 5: Unit-Level Cross-Validation (7 Matched Units + HIV/STD) @ 1,600h
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(14.5, 6.2), dpi=220, gridspec_kw={"width_ratios": [1.35, 1.0]})

u_plot = ["MCH", "HIVSTD", "UPKA", "NCDC", "PRIMER", "VEKTOR", "TB_KUSTA", "CDC"]
u_names = {
    "PRIMER": "PRIMER\n(Primary Care)",
    "NCDC": "NCDC\n(Chronic Disease)",
    "VEKTOR": "VEKTOR\n(Vector-Borne)",
    "UPKA": "UPKA\n(Quality/Dev.)",
    "TB_KUSTA": "TB & KUSTA\n(TB/Leprosy)",
    "CDC": "CDC\n(Comm. Disease)",
    "MCH": "MCH\n(PKD Maternal/Child)",
    "HIVSTD": "HIV / STD\n(New 2025 Tab)"
}
y = np.arange(len(u_plot))
bh = 0.20

v_base = [utbl.loc[u, "Base24_1600"] if pd.notna(utbl.loc[u, "Base24_1600"]) else 0.0 for u in u_plot]
v_s1   = [utbl.loc[u, "S1_Unadj_1600"] for u in u_plot]
v_s2   = [utbl.loc[u, "S2_CadreMin_1600"] for u in u_plot]
v_act  = [utbl.loc[u, "Act_2024"] if pd.notna(utbl.loc[u, "Act_2024"]) else 0.0 for u in u_plot]

b_b = ax1.barh(y + 1.5*bh, v_base, height=bh, label="2024 Baseline WISN (@ 1,600h)", color="#64748B")
b_1 = ax1.barh(y + 0.5*bh, v_s1,   height=bh, label="2025 COMPILED Consensus Unadjusted (S1, w=1.0)", color="#2563EB")
b_2 = ax1.barh(y - 0.5*bh, v_s2,   height=bh, label="2025 COMPILED Necessity-Adjusted (S2, Cadre/Task)", color="#7C3AED")
b_a = ax1.barh(y - 1.5*bh, v_act,  height=bh, label="Existing PKD MOs (Dec 2024)", color="#10B981")

for bars, col in [(b_b, "#334155"), (b_1, "#1D4ED8"), (b_2, "#5B21B6"), (b_a, "#047857")]:
    for bar in bars:
        w = bar.get_width()
        if w > 0.05:
            ax1.text(w + 0.25, bar.get_y() + bar.get_height()/2, f"{w:.1f}", va="center", ha="left", fontsize=7.5, fontweight="bold", color=col)

ax1.set_yticks(y)
ax1.set_yticklabels([u_names[u] for u in u_plot], fontsize=8.8, fontweight="bold")
ax1.set_xlabel("Statewide Required / Existing Medical Officers (FTE @ 1,600h)", fontsize=9.5, fontweight="bold")
ax1.set_title("A. Unit-by-Unit Cross-Validation: 2024 Baseline vs. 2025 COMPILED Standards\n(8 Units Evaluated; PKS [25.1] & KPAS [15.1] Retained Separately)", fontsize=10.2, fontweight="bold")
ax1.set_xlim(0, 32.0)
ax1.grid(axis="x", linestyle="--", alpha=0.4)
ax1.legend(loc="upper center", bbox_to_anchor=(0.5, -0.11), ncol=2, fontsize=8.0, frameon=True)

# Panel B: Stress-Test Warning on Literal Per-Case vs Weekly-Batch Interpretation
stress_u = ["VEKTOR", "CDC", "HIVSTD", "MCH", "TB_KUSTA"]
xs = np.arange(len(stress_u))
w_s = 0.34
lit_vals = [utbl.loc[u, "S1_Literal_1600"] for u in stress_u]
har_vals = [utbl.loc[u, "S1_Unadj_1600"] for u in stress_u]

bs1 = ax2.bar(xs - w_s/2, har_vals, width=w_s, label="Harmonized Frequency (Col J Weekly/Clean)", color="#2563EB")
bs2 = ax2.bar(xs + w_s/2, lit_vals, width=w_s, label="Literal Per-Alert/Raw Template (Unchecked)", color="#DC2626")

for b in bs1:
    hv = b.get_height()
    ax2.text(b.get_x() + b.get_width()/2, hv + 0.6, f"{hv:.1f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color="#1D4ED8")
for b in bs2:
    hv = b.get_height()
    ax2.text(b.get_x() + b.get_width()/2, hv + 0.6, f"{hv:.1f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color="#B91C1C")

ax2.set_xticks(xs)
ax2.set_xticklabels([u.replace("_", "\n") for u in stress_u], fontsize=8.8, fontweight="bold")
ax2.set_ylabel("Statewide Required FTE (@ 1,600h)", fontsize=9.5, fontweight="bold")
ax2.set_title("B. 2025 Template Pre-Collection QA Stress Test:\nImpact of Indicator-vs-Frequency Mismatches", fontsize=10.2, fontweight="bold")
ax2.set_ylim(0, 56)
ax2.grid(axis="y", linestyle="--", alpha=0.4)
ax2.legend(loc="upper right", fontsize=8.0, frameon=True)

plt.tight_layout()
p5 = os.path.join(CHART_DIR, "fig5_crossval_2024_vs_2025_by_unit.png")
plt.savefig(p5, bbox_inches="tight"); plt.close()

# Fig 6: District Spatial Concordance (r = 0.993) & Statewide Sensitivity Spectrum
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(14.5, 5.8), dpi=220, gridspec_kw={"width_ratios": [1.05, 1.25]})

x_24 = dtbl["Base24_9U_1600"].values
y_s1 = dtbl["S1_Unadj_10U_HIV_1600"].values
y_s2 = dtbl["S2_CadreMin_10U_HIV_1600"].values

ax1.plot([5, 36], [5, 36], linestyle=":", color="#94A3B8", linewidth=1.5, label="1:1 Parity Line (2024 = 2025)")
ax1.scatter(x_24, y_s1, color="#2563EB", s=65, zorder=4, label="2025 S1 Unadjusted (10U, r = 0.993)")
ax1.scatter(x_24, y_s2, color="#7C3AED", s=65, marker="D", zorder=4, label="2025 S2 Necessity-Adjusted (10U, r = 0.991)")

short_p = {p: ("LMS" if "Larut" in p else p) for p in PKDS}
label_offsets = {
    "Kinta": (-12, 8),
    "Larut, Matang dan Selama": (-12, 8),
    "Manjung": (7, 2),
    "Kuala Kangsar": (7, -8),
    "Batang Padang": (-36, 7),
    "Bagan Datuk": (6, -8),
}
for i, p in enumerate(PKDS):
    if p in label_offsets:
        ax1.annotate(short_p[p], (x_24[i], y_s1[i]), xytext=label_offsets[p], textcoords="offset points", fontsize=7.8, fontweight="bold", color="#1E3A8A")

ax1.set_xlabel("2024 Baseline PKD Requirement (9 Units, FTE @ 1,600h)", fontsize=9.5, fontweight="bold")
ax1.set_ylabel("2025 Sensitivity PKD Requirement (10 Units, FTE @ 1,600h)", fontsize=9.5, fontweight="bold")
ax1.set_title("A. Inter-District Spatial Concordance Across 12 PKDs\n(Pearson r = 0.993, Spearman ρ = 0.986)", fontsize=10.2, fontweight="bold")
ax1.set_xlim(6, 37)
ax1.set_ylim(4, 32)
ax1.grid(True, linestyle="--", alpha=0.4)
ax1.legend(loc="upper left", fontsize=8.0, frameon=True)

# Panel B: Full-State Sensitivity Spectrum (@ 1,600h vs @ 1,656h)
scen_labels = [
    "2024 Baseline\n(9 Core Units)",
    "2025 S1 Unadj.\n(9 Core Units)",
    "2025 S1 Unadj.\n(10U + HIV/STD)",
    "2025 S2 Nec-Adj.\n(10U + HIV/STD)",
    "2025 S3 Comb-Mult\n(10U + HIV/STD)",
    "2025 S2 + Prop.\nPKS/KPAS Nec*",
]
b_pks_kpas_1600 = b_d2["Omit2_1600"].sum()
b_pks_kpas_1656 = b_d2["Omit2_1656"].sum()
nec_ratio_7 = d_s7_1600["min_gate"].sum() / d_s7_1600["unadj"].sum()  # ~0.808

vals_1600 = [
    dtbl["Base24_9U_1600"].sum(),
    dtbl["S1_Unadj_9U_1600"].sum(),
    dtbl["S1_Unadj_10U_HIV_1600"].sum(),
    dtbl["S2_CadreMin_10U_HIV_1600"].sum(),
    dtbl["S3_CombMult_10U_HIV_1600"].sum(),
    d_s7_1600["min_gate"].sum() + d_hiv_1600["min_gate"].sum() + b_pks_kpas_1600 * nec_ratio_7,
]
vals_1656 = [
    dtbl["Base24_9U_1656"].sum(),
    d_s7_1656["unadj"].sum() + b_pks_kpas_1656,
    dtbl["S1_Unadj_10U_HIV_1656"].sum(),
    dtbl["S2_CadreMin_10U_HIV_1656"].sum(),
    d_s7_1656["mult"].sum() + b_pks_kpas_1656 + d_hiv_1656["mult"].sum(),
    d_s7_1656["min_gate"].sum() + d_hiv_1656["min_gate"].sum() + b_pks_kpas_1656 * nec_ratio_7,
]

xp = np.arange(len(scen_labels))
bw = 0.35
b_hi = ax2.bar(xp - bw/2, vals_1600, width=bw, label="AWT = 1,600 hrs/yr (25d AL + 7d Mat Pool)", color="#1D4ED8")
b_lo = ax2.bar(xp + bw/2, vals_1656, width=bw, label="AWT = 1,656 hrs/yr (25d AL Upper Bound)", color="#60A5FA")
ax2.axhline(118.60, color="#10B981", linestyle="--", linewidth=2.0, label="Existing PKD MOs (118.6 FTE, Dec 2024)")

for b in b_hi:
    hv = b.get_height()
    ax2.text(b.get_x() + b.get_width()/2, hv + 1.8, f"{hv:.1f}", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color="#1E3A8A", bbox=dict(facecolor="white", alpha=0.88, edgecolor="none", pad=0.8))
for b in b_lo:
    hv = b.get_height()
    ax2.text(b.get_x() + b.get_width()/2, hv + 1.8, f"{hv:.1f}", ha="center", va="bottom", fontsize=7.4, fontweight="bold", color="#2563EB", bbox=dict(facecolor="white", alpha=0.88, edgecolor="none", pad=0.8))

ax2.set_xticks(xp)
ax2.set_xticklabels(scen_labels, rotation=20, ha="right", fontsize=8.0, fontweight="bold")
ax2.set_ylabel("Perak Total PKD Medical Officers (FTE)", fontsize=9.5, fontweight="bold")
ax2.set_title("B. Statewide Perak MO Sensitivity Window (2024 vs. 2025 Framework)\n(*Last column applies equivalent 19.2% necessity task-sharing to PKS & KPAS)", fontsize=10.0, fontweight="bold")
ax2.set_ylim(0, 195)
ax2.grid(axis="y", linestyle="--", alpha=0.4)
ax2.legend(loc="upper right", fontsize=8.0, frameon=True)

plt.tight_layout()
p6 = os.path.join(CHART_DIR, "fig6_crossval_district_concordance_and_waterfall.png")
plt.savefig(p6, bbox_inches="tight"); plt.close()

for p in [p5, p6]:
    shutil.copy2(p, os.path.join(ARTIFACT_DIR, os.path.basename(p)))

# ==============================================================================
# 2. BUILD MULTI-TAB EXCEL WORKBOOK: WISN_2024_vs_2025_COMPILED_CROSSVAL_SENSITIVITY.xlsx
# ==============================================================================
wb = openpyxl.Workbook()
hdr_fill = PatternFill("solid", fgColor="1E3A8A")
hdr_font = Font(bold=True, color="FFFFFF", size=10)
sub_fill = PatternFill("solid", fgColor="EFF6FF")
tot_fill = PatternFill("solid", fgColor="DBEAFE")
thin_b = Border(left=Side(style="thin", color="CBD5E1"), right=Side(style="thin", color="CBD5E1"),
                top=Side(style="thin", color="CBD5E1"), bottom=Side(style="thin", color="CBD5E1"))

# Tab 1: State_Sensitivity_Matrix
ws1 = wb.active
ws1.title = "1_State_Sensitivity_Matrix"
ws1["A1"] = "PERAK PKD MEDICAL OFFICER WISN: 2024 BASELINE vs. 2025 COMPILED PKD CROSS-VALIDATION & SENSITIVITY"
ws1["A1"].font = Font(bold=True, size=12, color="1E3A8A")
ws1["A2"] = "Back-testing 2025 COMPILED PKD consensus time standards & 2D Task/Cadre Necessity weights against empirical 12-PKD workloads across AWT = 1,600 – 1,656 hrs/yr."
ws1["A2"].font = Font(italic=True, size=9.5)

h1 = ["Scenario / Model Tier", "Unit Scope", "Necessity Weight Rule", "Req @ 1,600h (FTE)", "Req @ 1,656h (FTE)", "Existing MOs (FTE)", "Net Gap @ 1,600h", "WISN Ratio @ 1,600h", "Key Policy Interpretation"]
for j, t in enumerate(h1, 1):
    c = ws1.cell(4, j, t); c.fill = hdr_fill; c.font = hdr_font

state_rows = [
    ("2024 Baseline (7 Matched Units)", "7 Units (Excl. PKS, KPAS, HIV)", "No necessity discount (2024 CAS+IAS)", b_d7["Base7_1600"].sum(), b_d7["Base7_1656"].sum(), 88.30, "Heavy lump-sum CAS (23–45.5%) + IAS (29.8 FTE) overhead"),
    ("2025 S1-Literal Stress Test (7 Units)", "7 Units (Raw Unchecked Freq)", "w = 1.0 (Per-alert literal Vector/CDC)", l1600[l1600["unit"].isin(MATCHED_7)]["req"].sum(), df_sim[(df_sim["awt"]==1656)&(df_sim["mode"]=="Literal")&(df_sim["tier"]=="unadj")&(df_sim["unit"].isin(MATCHED_7))]["req"].sum(), 88.30, "Exposes Vector (49.1 FTE) & MCH CPD/U5 unit-mismatch inflation"),
    ("2025 S1 Unadjusted Consensus (7 Units)", "7 Matched Units", "w = 1.0 (100% of proposed consensus tasks)", d_s7_1600["unadj"].sum(), d_s7_1656["unadj"].sum(), 88.30, "Eliminates IAS & compresses CAS (-39.7 FTE vs 2024), shifts load to CDC"),
    ("2025 S2 Cadre/Min Necessity (7 Units)", "7 Matched Units", "min(w_task, w_cadre) in {1.0, 0.5, 0.0}", d_s7_1600["min_gate"].sum(), d_s7_1656["min_gate"].sum(), 88.30, "Delegates Scale-1 tasks (0%) & shares Scale-2 tasks (50%) with PPKP/PPP"),
    ("2025 S3 Combined Multiplicative (7 Units)", "7 Matched Units", "w_task * w_cadre in {1.0, 0.5, 0.25, 0.0}", d_s7_1600["mult"].sum(), d_s7_1656["mult"].sum(), 88.30, "2D multiplicative necessity ((2,2) tasks weighted at 25%)"),
    ("2025 S4 Strict Core-MO Only (7 Units)", "7 Matched Units", "1.0 iff (Task=3 & Cadre=3), else 0.0", d_s7_1600["core33"].sum(), d_s7_1656["core33"].sum(), 88.30, "Theoretical maximum task-shifting floor (exclusively MO-only clinical tasks)"),
    ("2024 Full PKD Baseline (9 Core Units)", "9 Units (Incl. PKS & KPAS)", "Approved 2024 Task Force Baseline", dtbl["Base24_9U_1600"].sum(), dtbl["Base24_9U_1656"].sum(), 118.60, "Authoritative 2024 full-establishment requirement without task-shifting"),
    ("2025 S1 Unadjusted (9 Core Units)", "7 COMPILED + 2024 PKS & KPAS", "w = 1.0 (No necessity discount)", dtbl["S1_Unadj_9U_1600"].sum(), d_s7_1656["unadj"].sum() + b_pks_kpas_1656, 118.60, "Full PKD comparison holding omitted PKS (25.1) & KPAS (15.1) constant"),
    ("2025 S1 Unadjusted (10 Units + HIV/STD)", "9 Core Units + New HIV/STD Tab", "w = 1.0 (Harmonized HIV/STD +5.79 FTE)", dtbl["S1_Unadj_10U_HIV_1600"].sum(), dtbl["S1_Unadj_10U_HIV_1656"].sum(), 118.60, "True 2025 unshifted full-PKD demand (-17.9 FTE deficit @ 1,600h)"),
    ("2025 S2 Necessity-Adjusted (10U + HIV/STD)", "9 Core Units + New HIV/STD Tab", "S2 on 8 2025 tabs + 2024 PKS/KPAS", dtbl["S2_CadreMin_10U_HIV_1600"].sum(), dtbl["S2_CadreMin_10U_HIV_1656"].sum(), 118.60, "Matches current 118.6 FTE headcount IF PPKP/PPP absorb Scale 1–2 duties & units rebalance"),
    ("2025 S2 + Proportional PKS/KPAS Necessity", "All 10 Units Necessity-Adjusted", "Applies 19.2% S2 reduction to PKS/KPAS too", vals_1600[-1], vals_1656[-1], 118.60, "Lower-bound full task-shifting scenario across all 10 PKD programs"),
]
for i, sr in enumerate(state_rows, 5):
    ws1.cell(i, 1, sr[0]); ws1.cell(i, 2, sr[1]); ws1.cell(i, 3, sr[2])
    ws1.cell(i, 4, round(sr[3], 2)); ws1.cell(i, 5, round(sr[4], 2)); ws1.cell(i, 6, round(sr[5], 2))
    ws1.cell(i, 7, f"=F{i}-D{i}"); ws1.cell(i, 8, f"=F{i}/D{i}"); ws1.cell(i, 9, sr[6])
    for j in range(1, 10):
        ws1.cell(i, j).border = thin_b
        if j in (4, 5, 6, 7, 8): ws1.cell(i, j).number_format = "0.00"
for j, w in enumerate([38, 28, 34, 16, 16, 16, 16, 16, 62], 1):
    ws1.column_dimensions[get_column_letter(j)].width = w

# Tab 2: Unit_CrossValidation
ws2 = wb.create_sheet("2_Unit_CrossValidation")
h2 = ["Program Unit", "2025 COMPILED Coverage", "Existing Dec 2024", "2024 Base @1600h", "2025 S1 Unadj @1600h", "Shift (2025 S1 - 2024)", "2025 S2 Cadre/Min @1600h", "2025 S3 CombMult @1600h", "2025 S1-Literal Stress", "2025 S1 @1656h", "2025 S2 @1656h", "Cross-Validation Structural Diagnosis"]
for j, t in enumerate(h2, 1):
    c = ws2.cell(1, j, t); c.fill = hdr_fill; c.font = hdr_font

diag_map = {
    "PRIMER": "Core clinical-audit HSA matches closely (12.6 vs 10.4 FTE); -18.4 FTE drop comes from slashing CAS (45.5%->5.5%) & removing IAS.",
    "PKS": "Omitted from 2025 COMPILED PKD; retain 24.3–25.1 FTE school examination cohort requirement in state PKD totals.",
    "NCDC": "Drops -15.0 FTE due to 3–5x unit-time cuts, single-counting combined events, & flat 4h/wk planning/monitoring (risks under-sizing large PKDs).",
    "VEKTOR": "Moderates to 14.2 FTE when Col-J Weekly surveillance is honored, but explodes to 49.1 FTE if 1.26–1.28h is multiplied per dengue alert.",
    "UPKA": "Drops -11.1 FTE by stripping 9.9 FTE of generic IAS/CAS & limiting 5h SISPAA investigations to clinical/medicolegal complaints.",
    "TB_KUSTA": "Strongest direct concordance (17.11 vs 16.03 FTE, -6.3%); S2 task-sharing (10.86 FTE) aligns with current 10.16 FTE if PPKP/PPP co-manage DOTS/e-Notif.",
    "CDC": "Increases +11.8 FTE (15.7 -> 27.5 FTE) due to 1.0h/case verification (vs 0.25h), 0.2h/alert review (vs 0.08h), & 31–39h full outbreak cycle.",
    "KPAS": "Omitted from 2025 COMPILED PKD; retain 14.4–15.1 FTE statutory HCW surveillance & facility safety audit requirement.",
    "MCH": "Confirms ~6.7–7.8 FTE PKD coordination need; literal stress (17.5 FTE) flags 160h/yr duplicate CPD & morbidity-vs-mortality R13 distinction.",
    "HIVSTD": "New standalone 2025 schedule requiring 4.8–5.8 FTE statewide once Weekly-vs-Yearly outbreak typo (25.2 FTE raw) is corrected.",
}
cov_map = {u: ("Included (Matched)" if u in MATCHED_7 else ("Omitted (Carry-over)" if u in OMITTED_2 else "New 2025 Standalone Tab")) for u in ALL_10}

for idx_u, u in enumerate(ALL_10, 2):
    r_u = utbl_full.loc[u]
    ws2.cell(idx_u, 1, u)
    ws2.cell(idx_u, 2, cov_map[u])
    ws2.cell(idx_u, 3, round(float(r_u["Act_2024"]), 2))
    ws2.cell(idx_u, 4, round(float(r_u["Base24_1600"]), 2))
    ws2.cell(idx_u, 5, round(float(r_u["S1_Unadj_1600"]), 2))
    ws2.cell(idx_u, 6, f"=E{idx_u}-D{idx_u}")
    ws2.cell(idx_u, 7, round(float(r_u["S2_CadreMin_1600"]), 2))
    ws2.cell(idx_u, 8, round(float(r_u["S3_CombMult_1600"]), 2))
    ws2.cell(idx_u, 9, round(float(r_u["S1_Literal_1600"]), 2))
    ws2.cell(idx_u, 10, round(float(r_u["S1_Unadj_1656"]), 2))
    ws2.cell(idx_u, 11, round(float(r_u["S2_CadreMin_1656"]), 2))
    ws2.cell(idx_u, 12, diag_map[u])
    for j in range(1, 13):
        ws2.cell(idx_u, j).border = thin_b
        if 3 <= j <= 11: ws2.cell(idx_u, j).number_format = "0.00"

tr2 = len(ALL_10) + 2
ws2.cell(tr2, 1, "TOTAL (10-UNIT FULL PKD SYSTEM)").font = Font(bold=True)
ws2.cell(tr2, 2, "Complete Establishment")
for j in range(3, 12):
    cl = get_column_letter(j)
    ws2.cell(tr2, j, f"=SUM({cl}2:{cl}{tr2-1})")
    ws2.cell(tr2, j).number_format = "0.00"
for j in range(1, 13):
    ws2.cell(tr2, j).fill = tot_fill; ws2.cell(tr2, j).font = Font(bold=True); ws2.cell(tr2, j).border = thin_b
for j, w in enumerate([14, 24, 15, 15, 17, 16, 18, 18, 17, 15, 15, 68], 1):
    ws2.column_dimensions[get_column_letter(j)].width = w

# Tab 3: District_12PKD_Sensitivity
ws3 = wb.create_sheet("3_District_12PKD_Sensitivity")
h3 = ["District (PKD)", "Existing (9U)", "2024 Base (9U @1600h)", "2025 S1 Unadj (10U @1600h)", "2025 S2 Nec-Adj (10U @1600h)", "2025 S3 Mult (10U @1600h)", "2024 Gap", "2025 S1 Gap", "2025 S2 Gap", "2024 Ratio", "2025 S1 Ratio", "2025 S2 Ratio", "Pooled Posts (2024 / 2025 S1 / 2025 S2)"]
for j, t in enumerate(h3, 1):
    c = ws3.cell(1, j, t); c.fill = hdr_fill; c.font = hdr_font

for idx_d, p in enumerate(PKDS, 2):
    rd = dtbl.loc[p]
    ws3.cell(idx_d, 1, p)
    ws3.cell(idx_d, 2, round(float(rd["Act_9U"]), 2))
    ws3.cell(idx_d, 3, round(float(rd["Base24_9U_1600"]), 2))
    ws3.cell(idx_d, 4, round(float(rd["S1_Unadj_10U_HIV_1600"]), 2))
    ws3.cell(idx_d, 5, round(float(rd["S2_CadreMin_10U_HIV_1600"]), 2))
    ws3.cell(idx_d, 6, round(float(rd["S3_CombMult_10U_HIV_1600"]), 2))
    ws3.cell(idx_d, 7, f"=B{idx_d}-C{idx_d}")
    ws3.cell(idx_d, 8, f"=B{idx_d}-D{idx_d}")
    ws3.cell(idx_d, 9, f"=B{idx_d}-E{idx_d}")
    ws3.cell(idx_d, 10, f"=B{idx_d}/C{idx_d}")
    ws3.cell(idx_d, 11, f"=B{idx_d}/D{idx_d}")
    ws3.cell(idx_d, 12, f"=B{idx_d}/E{idx_d}")
    ws3.cell(idx_d, 13, f"{int(rd['Pooled_Base24_1600'])} / {int(rd['Pooled_S1_10U_1600'])} / {int(rd['Pooled_S2_10U_1600'])}")
    for j in range(1, 14):
        ws3.cell(idx_d, j).border = thin_b
        if 2 <= j <= 12: ws3.cell(idx_d, j).number_format = "0.00"

tr3 = len(PKDS) + 2
ws3.cell(tr3, 1, "PERAK STATE TOTAL")
for j in range(2, 10):
    cl = get_column_letter(j)
    ws3.cell(tr3, j, f"=SUM({cl}2:{cl}13)")
    ws3.cell(tr3, j).number_format = "0.00"
ws3.cell(tr3, 10, f"=B{tr3}/C{tr3}"); ws3.cell(tr3, 10).number_format = "0.00"
ws3.cell(tr3, 11, f"=B{tr3}/D{tr3}"); ws3.cell(tr3, 11).number_format = "0.00"
ws3.cell(tr3, 12, f"=B{tr3}/E{tr3}"); ws3.cell(tr3, 12).number_format = "0.00"
ws3.cell(tr3, 13, f"{int(dtbl['Pooled_Base24_1600'].sum())} / {int(dtbl['Pooled_S1_10U_1600'].sum())} / {int(dtbl['Pooled_S2_10U_1600'].sum())}")
for j in range(1, 14):
    ws3.cell(tr3, j).fill = tot_fill; ws3.cell(tr3, j).font = Font(bold=True); ws3.cell(tr3, j).border = thin_b
for j, w in enumerate([26, 14, 18, 20, 20, 20, 13, 13, 13, 13, 13, 13, 28], 1):
    ws3.column_dimensions[get_column_letter(j)].width = w

# Tab 4: District_x_Unit_Grid (12 PKDs x 10 Units @ 1600h)
ws4 = wb.create_sheet("4_District_x_Unit_Sensitivity")
h4 = ["District (PKD)", "Program Unit", "Existing 2024", "2024 Base @1600h", "2025 S1 Unadj @1600h", "2025 S2 Nec-Adj @1600h", "2025 S3 Mult @1600h", "Shift (2025 S1 - 2024)", "Shift (2025 S2 - 2024)"]
for j, t in enumerate(h4, 1):
    c = ws4.cell(1, j, t); c.fill = hdr_fill; c.font = hdr_font

r4 = 2
base_lookup = {(row["pkd"], row["unit"]): (row["act24"], row["req"]) for _, row in base_df.iterrows()}
sim_lookup = {}
for _, row in h1600.iterrows():
    sim_lookup[(row["pkd"], row["unit"], row["tier"])] = row["req"]

for p in PKDS:
    for u in ALL_10:
        act_v, b_v = base_lookup.get((p, u), (0.0, 0.0))
        if u in OMITTED_2:
            s1_v = s2_v = s3_v = b_v
        else:
            s1_v = sim_lookup.get((p, u, "unadj"), 0.0)
            s2_v = sim_lookup.get((p, u, "min_gate"), 0.0)
            s3_v = sim_lookup.get((p, u, "mult"), 0.0)
        ws4.cell(r4, 1, p); ws4.cell(r4, 2, u)
        ws4.cell(r4, 3, round(act_v, 3)); ws4.cell(r4, 4, round(b_v, 3))
        ws4.cell(r4, 5, round(s1_v, 3)); ws4.cell(r4, 6, round(s2_v, 3)); ws4.cell(r4, 7, round(s3_v, 3))
        ws4.cell(r4, 8, f"=E{r4}-D{r4}"); ws4.cell(r4, 9, f"=F{r4}-D{r4}")
        for j in range(1, 10):
            ws4.cell(r4, j).border = thin_b
            if j >= 3: ws4.cell(r4, j).number_format = "0.00"
        r4 += 1
for j, w in enumerate([25, 14, 14, 16, 18, 18, 18, 18, 18], 1):
    ws4.column_dimensions[get_column_letter(j)].width = w

# Tab 5: 2025_Template_QA_Audit
ws5 = wb.create_sheet("5_2025_Template_QA_Audit")
h5 = ["Audit ID", "2025 COMPILED PKD Sheet & Cell", "Defect / Risk Category", "Quantitative Distortion if Unfixed", "Recommended Fix Before 2025 PKD Data Collection"]
for j, t in enumerate(h5, 1):
    c = ws5.cell(1, j, t); c.fill = hdr_fill; c.font = hdr_font

qa_items = [
    ("QA-01", "Workbook-wide (Missing Tabs)", "Omitted PKS & KPAS Schedules", "-38.6 to -40.3 FTE (-23.6% of total PKD MO demand)", "Add dedicated 2025 PKS (School Health) and KPAS (Occupational & Environmental Health) tabs with harmonized necessity scores."),
    ("QA-02", "Vector!F4:K11 (Rows 4, 8, 9, 11)", "Frequency ('Weekly') vs Per-Notification Indicator Mismatch", "+34.9 FTE (+246% inflation in VEKTOR: 14.2 -> 49.1 FTE)", "Align Col F indicator with Col J frequency: either set per-notification verification to 0.15–0.20h/alert (Yearly count) or collect weekly batch sessions."),
    ("QA-03", "HIVSTD!F15:L35 & J7,J39,J50", "Outbreak 'Weekly' Typo (L=1 x 52 wks) & Quarterly L=4 Double-Multiplier", "+19.4 FTE (+335% inflation in HIVSTD: 5.8 -> 25.2 FTE)", "Change Col J on Rows 15–35 from 'Weekly' to 'Yearly' with default L=0 unless an outbreak occurs, and set L=1 per quarter on Quarterly rows."),
    ("QA-04", "CDC & Survelan!N30 & Compiled!N31", "Wrong-Row Formula Reference (=M29*1 instead of =M30*1)", "+0.33 FTE per PKD (+4.0 FTE statewide; 8x inflation on 80h preparedness)", "Fix N30 formula to =M30*1 (and Compiled!N31 to =M31*1) so 1 annual preparedness programme equals 80h, not 640h."),
    ("QA-05", "NCDC!K21:K22, B19 & G21:H23", "Flat-Rate District Compression, CAS Misclassification & Blank Necessity", "Under-sizes large multi-clinic PKDs (Kinta 19 KKs gets same 4h/wk as Muallim 6 KKs)", "Scale NCD planning/monitoring by facility tier, reclassify clinic audits (Row 19) from Support (CAS) to Standard Service (HSA), and score Rows 21–23."),
    ("QA-06", "MCH!B21:J21 & E6", "160 hrs/yr CPD Double-Deduction & Under-5 Morbidity vs Death Ambiguity", "+9.7 FTE inflation in MCH (7.8 -> 17.5 FTE)", "Remove or cap Row 21 CPD net of the 7-day (56h) training allowance already deducted in AWT, and specify strict mortality-only counts on Row 6."),
    ("QA-07", "Compiled!A1:O46 & Neccessity Score!A14:A15", "Incomplete Master Compilation & Unresolved 'TBR' Combined Necessity Formula", "Compiled tab omits 7 of 8 units & zeroes CDC case verification (M10=0)", "Define explicit Combined Necessity formula (recommend S2 min(w_task, w_cadre) or S3 w_task*w_cadre on {0, 0.5, 1.0}) and link all unit tabs dynamically."),
]
for idx_q, q in enumerate(qa_items, 2):
    for j in range(1, 6):
        ws5.cell(idx_q, j, q[j-1]); ws5.cell(idx_q, j).border = thin_b
        ws5.cell(idx_q, j).alignment = Alignment(wrap_text=True, vertical="top")
for j, w in enumerate([10, 30, 36, 36, 65], 1):
    ws5.column_dimensions[get_column_letter(j)].width = w

out_xlsx = os.path.join(REP_DIR, "WISN_2024_vs_2025_COMPILED_CROSSVAL_SENSITIVITY.xlsx")
wb.save(out_xlsx)
print("Saved cross-validation workbook:", out_xlsx)
print("Saved charts:", p5, p6)
