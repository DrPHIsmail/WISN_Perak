import os
import re
import json
import math
import shutil
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.colors import BoundaryNorm, ListedColormap

REP_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "repaired_workbooks")
OUT_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "outputs")
CHART_DIR = os.path.join(OUT_DIR, "charts")
ARTIFACT_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "outputs", "charts")

WORKBOOK_CONFIG = {
    "CDC": {"file": "WISN CDC.xlsx", "district_sheets": ["LMS", "KTA", "MJG", "KK", "KRN", "KAMPAR", "BTG PDG", "MUA", "HUP", "PRK TGH", "HIP", "BGN DTH"], "summary_sheet": "Summary", "summary_rows": (2, 13, 2, 3, 4, 5, 6, 7, 8, 9, 10)},
    "KPAS": {"file": "WISN KPAS.xlsx", "district_sheets": ["LMS ", "KINTA ", "MANJUNG ", "KUALA KANGSAR ", "KERIAN ", "KAMPAR ", "BATANG PADANG ", "MUALLIM ", "HULU PERAK ", "PERAK TENGAH ", "HILIR PERAK ", "BAGAN DATUK "], "summary_sheet": "Summary", "summary_rows": (9, 20, 2, 3, 4, 5, 6, 7, 8, 9, 10)},
    "MCH": {"file": "WISN MCH.xlsx", "district_sheets": ["LMS", "KINTA", "MANJUNG", "KUALA KANGSAR", "KERIAN", "KAMPAR", "BTG PDG", "MUALLIM", "HULU PERAK", "PERAK TENGAH", "HILIR PERAK", "BAGAN DATUK"], "summary_sheet": "SUMMARY", "summary_rows": (7, 18, 2, 3, 4, 5, 6, 7, 8, 9, 10)},
    "NCDC": {"file": "WISN NCDC.xlsx", "district_sheets": ["PKD LMS", "PKD KINTA", "PKD MANJUNG", "PKD KUALA KANGSAR", "PKD KERIAN", "PKD KAMPAR", "PKD BATANG PADANG", "PKD MUALLIM", "PKD HULU PERAK", "PKD PERAK TENGAH", "PKD HILIR PERAK", "PKD BAGAN DATUK"], "summary_sheet": "Summary", "summary_rows": (7, 18, 2, 3, 4, 5, 6, 7, 8, 9, 10)},
    "PKS": {"file": "WISN PKS.xlsx", "district_sheets": ["LMS", "Kinta", "Manjung", "K.Kangsar", "Kerian", "Kampar", "Batangpadang", "Muallim", "HuluPerak", "PerakTengah", "HilirPerak", "BaganDatuk"], "summary_sheet": "SUMMARY", "summary_rows": (7, 18, 2, 3, 4, 5, 6, 7, 8, 9, 10)},
    "PRIMER": {"file": "WISN PRIMER.xlsx", "district_sheets": ["PKD LARUT MATANG SELAMA", "PKD KINTA", "PKD MANJUNG", "PKD KUALA KANGSAR", "PKD KERIAN", "PKD KAMPAR", "PKD BATANG PADANG", "PKD MUALIM", "PKD HULU PERAK", "PKD PERAK TENGAH", "PKD HILIR PERAK", "PKD BAGAN DATUK"], "summary_sheet": "Summary PKD", "summary_rows": (7, 18, 2, 3, 4, 5, 6, 7, 8, 9, 10)},
    "TB_KUSTA": {"file": "WISN TB KUSTA.xlsx", "district_sheets": ["LMS", "Kinta1", "Manjung", "Kuala Kangsar", "Kerian", "Kampar", "Batang Padang", "Muallim", "Hulu Perak", "Perak Tengah", "HilirPerak", "Bagan Datuk"], "summary_sheet": "Summary", "summary_rows": (7, 18, 2, 3, 4, 5, 6, 7, 8, 9, 10)},
    "UPKA": {"file": "WISN UPKA.xlsx", "district_sheets": ["LMS", "Kinta", "Manjung", "Kuala Kangsar", "Kerian", "Kampar", "Batang Padang", "Muallim", "Hulu Perak", "Perak Tengah", "Hilir Perak", "Bagan Datuk"], "summary_sheet": "Summary", "summary_rows": (4, 15, 2, 3, 4, 5, 6, 7, 8, 9, 10)},
    "VEKTOR": {"file": "WISN VEKTOR.xlsx", "district_sheets": ["LMS", "Kinta", "Manjung.", "Kuala Kangsar", "Kerian", "Kampar", "Batang Padang", "Muallim", "Hulu Perak", "Perak Tengah", "Hilir Perak", "Bagan Datuk"], "summary_sheet": "Summary", "summary_rows": (7, 18, 2, 3, 4, 5, 6, 7, 8, 9, 10)},
}

def normalize_pkd(name):
    s = re.sub(r"\s+", " ", str(name or "").upper().replace("\xa0", " ").replace(".", " ")).strip()
    s = re.sub(r"^(PKD|PEJABAT KESIHATAN DAERAH|PKS)\s+", "", s)
    m = {"LMS": "Larut, Matang dan Selama", "LARUT MATANG SELAMA": "Larut, Matang dan Selama", "LARUT, MATANG DAN SELAMA": "Larut, Matang dan Selama",
         "KTA": "Kinta", "KINTA": "Kinta", "KINTA1": "Kinta", "MJG": "Manjung", "MANJUNG": "Manjung",
         "KK": "Kuala Kangsar", "K KANGSAR": "Kuala Kangsar", "KUALA KANGSAR": "Kuala Kangsar",
         "KRN": "Kerian", "KERIAN": "Kerian", "KAMPAR": "Kampar", "BTG PDG": "Batang Padang", "BATANG PADANG": "Batang Padang", "BATANGPADANG": "Batang Padang",
         "MUA": "Muallim", "MUALIM": "Muallim", "MUALLIM": "Muallim", "HUP": "Hulu Perak", "HULU PERAK": "Hulu Perak", "HULUPERAK": "Hulu Perak",
         "PRK TGH": "Perak Tengah", "PERAK TGH": "Perak Tengah", "PERAK TENGAH": "Perak Tengah", "PERAKTENGAH": "Perak Tengah",
         "HIP": "Hilir Perak", "HILIR PERAK": "Hilir Perak", "HILIRPERAK": "Hilir Perak", "BGN DTH": "Bagan Datuk", "BGN DATUK": "Bagan Datuk", "BAGAN DATUK": "Bagan Datuk", "BAGANDATUK": "Bagan Datuk"}
    return m.get(s, s)

def eval_simple_expr(val, awt_days=200.0, awt_hours=1600.0):
    """Evaluate our standardized row-level Excel expressions cleanly for any AWT."""
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if not s.startswith("="):
        try:
            return float(s)
        except:
            return 0.0
    expr = s[1:].strip()
    expr = expr.replace("$K$8", str(awt_days)).replace("$L$8", str(awt_hours)).replace("$M$8", str(awt_hours))
    # Pure arithmetic expression like 1/24, 17*12, 0.6*200.0
    if re.match(r"^[\d\.\+\-\*\/\(\)\s]+$", expr):
        return float(eval(expr))
    return None

def evaluate_repaired_sheet(unit, sname, ws, awt_days=200.0):
    awt_hours = awt_days * 8.0
    is_kpas = (unit == "KPAS")
    act_col = 2 if is_kpas else 1
    rate_col = 4 if is_kpas else 3
    sw_col = 5 if is_kpas else 4
    wl_col = 6 if is_kpas else 5
    res_col = 7 if is_kpas else 6

    # Verify Row 8 AWT formulas exist
    awt_f_col = 13 if is_kpas else 12
    assert str(ws.cell(8, awt_f_col).value).startswith("="), f"Missing live AWT formula on {unit} {sname}!"

    # Locate boundaries
    max_r = ws.max_row or 0
    hsa_hdr = cas_hdr = ias_hdr = req_r = act24_r = rat_r = None
    for r in range(9, min(max_r + 1, 130)):
        ta = str(ws.cell(r, act_col).value or "").strip().lower()
        t1 = str(ws.cell(r, 1).value or "").strip().lower()
        comb = ta + " " + t1
        if "health service activities" in comb and hsa_hdr is None: hsa_hdr = r
        elif ta.startswith("category allowance") and cas_hdr is None: cas_hdr = r
        elif ta.startswith("individual allowance") and ias_hdr is None: ias_hdr = r
        elif "total number of doctors required" in comb and req_r is None: req_r = r
        elif "actual number of doctors by dec" in comb and act24_r is None: act24_r = r
        elif ta.startswith("wisn ratio") and rat_r is None: rat_r = r

    # Evaluate HSA
    hsa_sum = 0.0
    hsa_tot_r = None
    first_hsa_r = None
    last_hsa_r = None
    for r in range(hsa_hdr + 1, cas_hdr):
        aname = ws.cell(r, act_col).value
        f_res = str(ws.cell(r, res_col).value or "")
        if "SUM(" in f_res.upper() or str(aname or "").strip().lower() == "total":
            hsa_tot_r = r
            break
        if aname is None and ws.cell(r, rate_col).value is None:
            continue
        if first_hsa_r is None: first_hsa_r = r
        last_hsa_r = r
        rate = eval_simple_expr(ws.cell(r, rate_col).value, awt_days, awt_hours)
        wl = eval_simple_expr(ws.cell(r, wl_col).value, awt_days, awt_hours)
        sw = rate * awt_hours if rate else 0.0
        row_req = (wl / sw) if sw > 0 else 0.0
        hsa_sum += row_req

    # Verify HSA SUM formula covers first_hsa_r..last_hsa_r!
    hsa_sum_f = str(ws.cell(hsa_tot_r, res_col).value)
    m_sum = re.search(r"SUM\([A-Z]+(\d+):[A-Z]+(\d+)\)", hsa_sum_f.upper())
    assert m_sum, f"Missing HSA SUM on {unit} {sname}: {hsa_sum_f}"
    assert int(m_sum.group(1)) <= first_hsa_r and int(m_sum.group(2)) >= last_hsa_r, \
        f"Truncated HSA SUM on {unit} {sname}: {hsa_sum_f} vs {first_hsa_r}..{last_hsa_r}"

    # Evaluate CAS
    tcas = 0.0
    cas_tot_r = None
    first_cas_r = last_cas_r = None
    for r in range(cas_hdr + 1, ias_hdr):
        if "total cas" in str(ws.cell(r, rate_col).value or "").lower():
            cas_tot_r = r
            break
        aname = ws.cell(r, act_col).value
        if aname is not None and str(aname).strip() != "":
            if first_cas_r is None: first_cas_r = r
            last_cas_r = r
            hrs = eval_simple_expr(ws.cell(r, rate_col).value, awt_days, awt_hours)
            tcas += hrs / awt_hours

    cas_sum_f = str(ws.cell(cas_tot_r, sw_col).value)
    m_csum = re.search(r"SUM\([A-Z]+(\d+):[A-Z]+(\d+)\)", cas_sum_f.upper())
    assert m_csum and int(m_csum.group(1)) <= first_cas_r and int(m_csum.group(2)) >= last_cas_r, \
        f"Truncated CAS SUM on {unit} {sname}: {cas_sum_f} vs {first_cas_r}..{last_cas_r}"
    caf = 1.0 / (1.0 - tcas)

    # Evaluate IAS
    tias_hrs = 0.0
    ias_tot_r = None
    first_ias_r = last_ias_r = None
    for r in range(ias_hdr + 1, req_r):
        if "total ias" in str(ws.cell(r, sw_col).value or "").lower():
            ias_tot_r = r
            break
        aname = ws.cell(r, act_col).value
        if aname is not None and str(aname).strip() != "":
            if first_ias_r is None: first_ias_r = r
            last_ias_r = r
            hrs = eval_simple_expr(ws.cell(r, rate_col).value, awt_days, awt_hours)
            nst = eval_simple_expr(ws.cell(r, sw_col).value, awt_days, awt_hours)
            f_prod = str(ws.cell(r, wl_col).value or "")
            assert f_prod.startswith("=") and "*" in f_prod, f"Non-formula IAS row on {unit} {sname} R{r}: {f_prod}"
            tias_hrs += hrs * nst

    ias_sum_f = str(ws.cell(ias_tot_r, wl_col).value)
    m_isum = re.search(r"SUM\([A-Z]+(\d+):[A-Z]+(\d+)\)", ias_sum_f.upper())
    assert m_isum and int(m_isum.group(1)) <= first_ias_r and int(m_isum.group(2)) >= last_ias_r, \
        f"Truncated IAS SUM on {unit} {sname}: {ias_sum_f} vs {first_ias_r}..{last_ias_r}"
    iaf = tias_hrs / awt_hours

    # Verify Required formula uses multiplication + addition (NEVER =SUM!)
    req_f = str(ws.cell(req_r, res_col).value)
    assert "*" in req_f and "+" in req_f and "SUM" not in req_f.upper(), \
        f"Invalid Required formula on {unit} {sname}: {req_f}"

    req = (hsa_sum * caf) + iaf
    act24 = eval_simple_expr(ws.cell(act24_r, res_col).value, awt_days, awt_hours)
    ratio = act24 / req if req > 0 else 0.0
    return {
        "unit": unit,
        "pkd": normalize_pkd(sname),
        "sheet": sname,
        "hsa": hsa_sum,
        "tcas": tcas,
        "caf": caf,
        "tias_hrs": tias_hrs,
        "iaf": iaf,
        "req": req,
        "act24": act24,
        "ratio": ratio,
        "gap": act24 - req,
    }

# 1. Verify all 9 repaired workbooks for syntax, formula errors, and evaluate across 1600h, 1624h, 1656h
EXCEL_ERRS = {"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!"}
total_formula_cells = 0
error_strings_found = []

results_1600 = []
results_1624 = []
results_1656 = []

for unit, cfg in WORKBOOK_CONFIG.items():
    fpath = os.path.join(REP_DIR, cfg["file"])
    wb = openpyxl.load_workbook(fpath, data_only=False)
    for s in wb.sheetnames:
        ws = wb[s]
        for r in range(1, (ws.max_row or 0) + 1):
            for c in range(1, (ws.max_column or 0) + 1):
                v = ws.cell(r, c).value
                if isinstance(v, str):
                    if v.startswith("="):
                        total_formula_cells += 1
                    if any(e in v for e in EXCEL_ERRS):
                        error_strings_found.append((cfg["file"], s, ws.cell(r, c).coordinate, v))

    # Verify Summary sheet links dynamically to all 12 district sheets and uses =G/F for state ratio
    ws_sum = wb[cfg["summary_sheet"]]
    r_s, r_e, c_pkd, c_hsa, c_caf, c_iaf, c_req, c_a24, c_rat, c_a25, c_war = cfg["summary_rows"]
    for r in range(r_s, r_e + 1):
        for col_chk in (c_hsa, c_caf, c_iaf, c_req, c_a24, c_rat):
            fv = str(ws_sum.cell(r, col_chk).value or "")
            assert fv.startswith("=") and "!" in fv, f"Non-linked Summary cell in {cfg['file']} R{r}C{col_chk}: {fv}"

    # Evaluate all 12 district sheets across the 3 AWT policy points (200d=1600h, 203d=1624h, 207d=1656h)
    for ds in cfg["district_sheets"]:
        results_1600.append(evaluate_repaired_sheet(unit, ds, wb[ds], awt_days=200.0))
        results_1624.append(evaluate_repaired_sheet(unit, ds, wb[ds], awt_days=203.0))
        results_1656.append(evaluate_repaired_sheet(unit, ds, wb[ds], awt_days=207.0))

assert len(error_strings_found) == 0, f"Found error strings in repaired workbooks: {error_strings_found}"
print(f"VERIFICATION PASSED: 108/108 district sheets & 9/9 summaries passed all assertions! Total live formulas verified: {total_formula_cells}, Errors: 0")

df1600 = pd.DataFrame(results_1600)
df1624 = pd.DataFrame(results_1624)
df1656 = pd.DataFrame(results_1656)

df1600["req_1624"] = df1624["req"]
df1600["req_1656"] = df1656["req"]

# Merge Tier 1 original reported numbers for comparison
orig_df = pd.read_csv(os.path.join(OUT_DIR, "synthesized_3tier_wisn.csv"))
merged = df1600.merge(orig_df[["unit", "pkd", "sum_req", "t2_req"]], on=["unit", "pkd"])
merged.to_csv(os.path.join(OUT_DIR, "final_repaired_benchmarks.csv"), index=False)

def who_round(val):
    if val <= 0: return 0
    if val < 1.0: return 1 if val > 0.1 else 0
    w = int(np.floor(val))
    thresh = min(0.5, 0.1 * w)
    return w if (val - w) <= thresh + 1e-9 else w + 1

print("\n=== FINAL APPROVED POLICY BENCHMARK BY UNIT (AWT = 1,600h – 1,656h, Constrained PKS, Shared Coord, Imputed) ===")
usum = merged.groupby("unit", sort=False).agg(
    Orig_Reported=("sum_req", "sum"),
    Orig_FormulaFixed_1696=("t2_req", "sum"),
    Final_1656h_25dAL=("req_1656", "sum"),
    Final_1624h_Mid=("req_1624", "sum"),
    Final_1600h_25dAL_7dMat=("req", "sum"),
    Actual_Dec24=("act24", "sum"),
    HSA_1600=("hsa", "sum"),
    IAF_1600=("iaf", "sum"),
)
usum["CAF_Uplift_1600"] = usum["Final_1600h_25dAL_7dMat"] - usum["HSA_1600"] - usum["IAF_1600"]
usum["Ratio_1600h"] = usum["Actual_Dec24"] / usum["Final_1600h_25dAL_7dMat"]
usum["Ratio_1656h"] = usum["Actual_Dec24"] / usum["Final_1656h_25dAL"]
usum["Gap_1600h"] = usum["Actual_Dec24"] - usum["Final_1600h_25dAL_7dMat"]
usum["Gap_1656h"] = usum["Actual_Dec24"] - usum["Final_1656h_25dAL"]
print(usum.round(2).to_string())
print("\nPERAK STATE TOTALS:")
print(usum[["Orig_Reported", "Orig_FormulaFixed_1696", "Final_1656h_25dAL", "Final_1624h_Mid", "Final_1600h_25dAL_7dMat", "Actual_Dec24", "Gap_1656h", "Gap_1600h"]].sum().round(2).to_string())

pkd_order = [
    "Kinta", "Larut, Matang dan Selama", "Manjung", "Kuala Kangsar", "Batang Padang",
    "Hilir Perak", "Kerian", "Kampar", "Hulu Perak", "Perak Tengah", "Muallim", "Bagan Datuk"
]
psum = merged.groupby("pkd").agg(
    Orig_Reported=("sum_req", "sum"),
    Final_1656h=("req_1656", "sum"),
    Final_1624h=("req_1624", "sum"),
    Final_1600h=("req", "sum"),
    Actual_Dec24=("act24", "sum"),
).reindex(pkd_order)
psum["Pooled_Posts_1600h"] = psum["Final_1600h"].apply(who_round)
psum["Pooled_Posts_1656h"] = psum["Final_1656h"].apply(who_round)
psum["Ratio_1600h"] = psum["Actual_Dec24"] / psum["Final_1600h"]
psum["Gap_1600h"] = psum["Actual_Dec24"] - psum["Final_1600h"]
print("\n=== FINAL DISTRICT (PKD) BENCHMARKS ===")
print(psum.round(2).to_string())
print(f"Pooled PKD WHO-Rounded Posts: {psum['Pooled_Posts_1656h'].sum()} (@1,656h) to {psum['Pooled_Posts_1600h'].sum()} (@1,600h)")

# ==============================================================================
# 2. BUILD 10th DELIVERABLE: WISN_PERAK_MASTER_CONSOLIDATED.xlsx
# ==============================================================================
mwb = openpyxl.Workbook()
hdr_fill = PatternFill("solid", fgColor="1E3A8A")
sub_fill = PatternFill("solid", fgColor="DBEAFE")
tot_fill = PatternFill("solid", fgColor="EFF6FF")
hdr_font = Font(bold=True, color="FFFFFF", size=10)
bold_font = Font(bold=True, size=10)
thin_b = Border(left=Side(style="thin", color="CBD5E1"), right=Side(style="thin", color="CBD5E1"),
                top=Side(style="thin", color="CBD5E1"), bottom=Side(style="thin", color="CBD5E1"))

# Tab 1: Executive_Summary
ws1 = mwb.active
ws1.title = "Executive_Summary"
ws1["A1"] = "JKN PERAK — MASTER CONSOLIDATED PKD MEDICAL OFFICER WISN BENCHMARK (TASK FORCE REPAIRED EDITION)"
ws1["A1"].font = Font(bold=True, size=13, color="1E3A8A")
ws1["A2"] = "Policy Baseline: 25 Days Annual Leave + Weighted Maternity Leave Pool (AWT = 1,600 – 1,656 hrs/yr) | Constrained 2024 PKS Exams | Co-Shared PRIMER/UPKA Portfolios | Harmonized Vector e-Notifikasi & Imputations"
ws1["A2"].font = Font(italic=True, size=9.5, color="334155")

headers1 = [
    "Program Unit", "Original Reported Req (FTE)", "Formula-Fixed @ 1,696h (FTE)",
    "Repaired @ 1,656h [25d AL] (FTE)", "Repaired @ 1,624h [25d AL+4d Mat] (FTE)",
    "Repaired @ 1,600h [25d AL+7d Mat] (FTE)", "Reported Actual (Dec 2024)",
    "Net Gap @ 1,600h (FTE)", "WISN Ratio @ 1,600h", "Net Gap @ 1,656h (FTE)", "WISN Ratio @ 1,656h"
]
for c_i, h_txt in enumerate(headers1, 1):
    cell = ws1.cell(4, c_i, h_txt)
    cell.fill = hdr_fill
    cell.font = hdr_font
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

units_list = ["PRIMER", "PKS", "NCDC", "VEKTOR", "UPKA", "TB_KUSTA", "CDC", "KPAS", "MCH"]
for idx_u, u in enumerate(units_list, 5):
    r_u = usum.loc[u]
    ws1.cell(idx_u, 1, u).font = bold_font
    ws1.cell(idx_u, 2, round(float(r_u["Orig_Reported"]), 3))
    ws1.cell(idx_u, 3, round(float(r_u["Orig_FormulaFixed_1696"]), 3))
    ws1.cell(idx_u, 4, round(float(r_u["Final_1656h_25dAL"]), 3))
    ws1.cell(idx_u, 5, round(float(r_u["Final_1624h_Mid"]), 3))
    ws1.cell(idx_u, 6, f"= '12x9_District_Unit_Matrix'!{get_column_letter(2 + units_list.index(u))}17")
    ws1.cell(idx_u, 7, f"= '12x9_District_Unit_Matrix'!{get_column_letter(2 + units_list.index(u))}33")
    ws1.cell(idx_u, 8, f"=G{idx_u}-F{idx_u}")
    ws1.cell(idx_u, 9, f"=G{idx_u}/F{idx_u}")
    ws1.cell(idx_u, 10, f"=G{idx_u}-D{idx_u}")
    ws1.cell(idx_u, 11, f"=G{idx_u}/D{idx_u}")
    for c_i in range(1, 12):
        ws1.cell(idx_u, c_i).border = thin_b
        if c_i >= 2:
            ws1.cell(idx_u, c_i).number_format = "0.00"

tr = 14
ws1.cell(tr, 1, "PERAK STATE TOTAL").font = bold_font
for col_i in [2, 3, 4, 5, 6, 7]:
    col_L = get_column_letter(col_i)
    ws1.cell(tr, col_i, f"=SUM({col_L}5:{col_L}13)")
ws1.cell(tr, 8, f"=G{tr}-F{tr}")
ws1.cell(tr, 9, f"=G{tr}/F{tr}")
ws1.cell(tr, 10, f"=G{tr}-D{tr}")
ws1.cell(tr, 11, f"=G{tr}/D{tr}")
for c_i in range(1, 12):
    ws1.cell(tr, c_i).fill = tot_fill
    ws1.cell(tr, c_i).font = bold_font
    ws1.cell(tr, c_i).border = thin_b
    if c_i >= 2:
        ws1.cell(tr, c_i).number_format = "0.00"
    ws1.column_dimensions[get_column_letter(c_i)].width = 18

# Tab 2: 12x9_District_Unit_Matrix
ws2 = mwb.create_sheet("12x9_District_Unit_Matrix")
ws2["A1"] = "TABLE A: REPAIRED REQUIRED MO FTE (@ AWT = 1,600 HOURS/YEAR: 25d AL + 7d MATERNITY POOL)"
ws2["A1"].font = Font(bold=True, size=11, color="1E3A8A")

def write_matrix_block(ws, start_row, val_col, is_formula_ratio=False, req_start=4, act_start=20):
    ws.cell(start_row - 1, 1, "District (PKD)").fill = hdr_fill
    ws.cell(start_row - 1, 1).font = hdr_font
    for j, u in enumerate(units_list, 2):
        c = ws.cell(start_row - 1, j, u)
        c.fill = hdr_fill; c.font = hdr_font; c.alignment = Alignment(horizontal="center")
    c_tot = ws.cell(start_row - 1, 11, "PKD TOTAL" if not is_formula_ratio else "PKD AGG RATIO")
    c_tot.fill = hdr_fill; c_tot.font = hdr_font
    if not is_formula_ratio and val_col == "req":
        c_rnd = ws.cell(start_row - 1, 12, "WHO Pooled Posts")
        c_rnd.fill = hdr_fill; c_rnd.font = hdr_font

    piv = merged.pivot(index="pkd", columns="unit", values=val_col).reindex(index=pkd_order, columns=units_list) if not is_formula_ratio else None
    for i, pkd in enumerate(pkd_order):
        r_curr = start_row + i
        ws.cell(r_curr, 1, pkd).font = bold_font
        ws.cell(r_curr, 1).border = thin_b
        for j, u in enumerate(units_list, 2):
            col_L = get_column_letter(j)
            if is_formula_ratio:
                ws.cell(r_curr, j, f"=IFERROR({col_L}{act_start+i}/{col_L}{req_start+i}, 0)")
            else:
                ws.cell(r_curr, j, round(float(piv.loc[pkd, u]), 4))
            ws.cell(r_curr, j).number_format = "0.00"
            ws.cell(r_curr, j).border = thin_b
        if is_formula_ratio:
            ws.cell(r_curr, 11, f"=K{act_start+i}/K{req_start+i}")
        else:
            ws.cell(r_curr, 11, f"=SUM(B{r_curr}:J{r_curr})")
        ws.cell(r_curr, 11).font = bold_font
        ws.cell(r_curr, 11).number_format = "0.00"
        ws.cell(r_curr, 11).border = thin_b
        if not is_formula_ratio and val_col == "req":
            ws.cell(r_curr, 12, who_round(float(psum.loc[pkd, "Final_1600h"])))
            ws.cell(r_curr, 12).font = bold_font
            ws.cell(r_curr, 12).border = thin_b

    r_tot = start_row + 12
    ws.cell(r_tot, 1, "PERAK STATE TOTAL").font = bold_font
    ws.cell(r_tot, 1).fill = tot_fill
    for j in range(2, 12):
        col_L = get_column_letter(j)
        if is_formula_ratio:
            ws.cell(r_tot, j, f"={col_L}{act_start+12}/{col_L}{req_start+12}")
        else:
            ws.cell(r_tot, j, f"=SUM({col_L}{start_row}:{col_L}{r_tot-1})")
        ws.cell(r_tot, j).font = bold_font
        ws.cell(r_tot, j).fill = tot_fill
        ws.cell(r_tot, j).number_format = "0.00"
        ws.cell(r_tot, j).border = thin_b
    if not is_formula_ratio and val_col == "req":
        ws.cell(r_tot, 12, f"=SUM(L{start_row}:L{r_tot-1})")
        ws.cell(r_tot, 12).font = bold_font
        ws.cell(r_tot, 12).fill = tot_fill
        ws.cell(r_tot, 12).border = thin_b

write_matrix_block(ws2, 4, "req")
ws2["A19"] = "TABLE B: REPORTED ACTUAL DOCTORS BY DEC 2024 (DISTRICT SHEETS)"
ws2["A19"].font = Font(bold=True, size=11, color="1E3A8A")
write_matrix_block(ws2, 21, "act24")
ws2["A36"] = "TABLE C: REPAIRED WISN RATIO (@ AWT = 1,600 HOURS/YEAR)"
ws2["A36"].font = Font(bold=True, size=11, color="1E3A8A")
write_matrix_block(ws2, 38, "", is_formula_ratio=True, req_start=4, act_start=21)
ws2.column_dimensions["A"].width = 28
for c_i in range(2, 13):
    ws2.column_dimensions[get_column_letter(c_i)].width = 13

# Tab 3: Shared_Coordinator_Governance
ws3 = mwb.create_sheet("Shared_Coordinator_Governance")
ws3["A1"] = "FLEXIBLE DISTRICT SHARED-COORDINATOR PORTFOLIO ALLOCATION MATRIX (PRIMER vs. UPKA)"
ws3["A1"].font = Font(bold=True, size=12, color="1E3A8A")
ws3["A2"] = "WHO WISN Conservation of District Workload Rule: Primer_Share + UPKA_Share <= 1.0 (100% of District Annual Time Budget). Districts may adjust shares (e.g. 1.0/0.0, 0.5/0.5, 0.7/0.3) without double-counting."
ws3["A2"].font = Font(italic=True, size=9.5)

SHARED_PORTFOLIOS = [
    ("MEET", "penyelaras meet", "program meet", 36.0),
    ("RMK_Dev", "projek rmk", "projek rmk", 24.0),
    ("Pelan_Induk", "pelan induk fasiliti", "pelan induk fasiliti", 4.0),
    ("IPTA_Students", "pelajar ipta", "pelajar ipta", 16.0),
    ("MO_Placement", "penempatan pegawai perubatan", "penempatan pegawai perubatan", 20.0),
    ("MO_Relief", "penggantian pegawai perubatan", "penggantian pegawai perubatan", 16.0),
    ("Dev_Monitoring", "pemantauan kerja-kerja dan projek pembangunan", "pemantauan kerja-kerja dan projek pembangunan", 20.0),
    ("MO_Reten_JKN", "data reten dan perjawatan pegawai perubatan", "data reten dan perjawatan pegawai perubatan", 60.0),
    ("Tatatertib", "lembaga tatatertib", "lembaga tatatertib", 80.0),
]
records_orig = json.load(open(os.path.join(OUT_DIR, "all_108_parsed.json")))
pr_o = {r["pkd"]: r for r in records_orig if r["unit"] == "PRIMER"}
up_o = {r["pkd"]: r for r in records_orig if r["unit"] == "UPKA"}
sharing_matrix = {}
for pkd_k in pr_o:
    for code, kw_p, kw_u, std_hrs in SHARED_PORTFOLIOS:
        pa = any((x["sheet_ias_hrs"] > 0 or (x["n_staff"] or 0) > 0) for x in pr_o[pkd_k]["ias_rows"] if kw_p in x["activity"].lower())
        ua = any((x["sheet_ias_hrs"] > 0 or (x["n_staff"] or 0) > 0) for x in up_o[pkd_k]["ias_rows"] if kw_u in x["activity"].lower())
        if pa and ua: sharing_matrix[(pkd_k, code)] = (0.5, 0.5, std_hrs, "Co-shared (50% Primer / 50% UPKA)")
        elif pa: sharing_matrix[(pkd_k, code)] = (1.0, 0.0, std_hrs, "100% Primer")
        elif ua: sharing_matrix[(pkd_k, code)] = (0.0, 1.0, std_hrs, "100% UPKA")
        else: sharing_matrix[(pkd_k, code)] = (0.0, 0.0, std_hrs, "Not active in district")
h3 = ["District (PKD)", "Portfolio Code", "Annual District Budget (Hours/Yr)", "PRIMER Share (α_P)", "UPKA Share (α_U)", "Total District Allocation (=α_P+α_U)", "PRIMER Allocated Hours", "UPKA Allocated Hours", "Governance Status"]
for j, ht in enumerate(h3, 1):
    c = ws3.cell(4, j, ht)
    c.fill = hdr_fill; c.font = hdr_font; c.alignment = Alignment(horizontal="center", wrap_text=True)

row3 = 5
for pkd in pkd_order:
    for code, _, _, std_h in SHARED_PORTFOLIOS:
        ap, au, hs, desc = sharing_matrix[(pkd, code)]
        ws3.cell(row3, 1, pkd)
        ws3.cell(row3, 2, code)
        ws3.cell(row3, 3, hs)
        ws3.cell(row3, 4, ap)
        ws3.cell(row3, 5, au)
        ws3.cell(row3, 6, f"=D{row3}+E{row3}")
        ws3.cell(row3, 7, f"=C{row3}*D{row3}")
        ws3.cell(row3, 8, f"=C{row3}*E{row3}")
        ws3.cell(row3, 9, desc)
        for j in range(1, 10):
            ws3.cell(row3, j).border = thin_b
        row3 += 1
for j, w in enumerate([26, 18, 18, 16, 16, 18, 18, 18, 34], 1):
    ws3.column_dimensions[get_column_letter(j)].width = w

# Tab 4: Audit_&_Imputation_Log
ws4 = mwb.create_sheet("Audit_&_Imputation_Log")
audit_entries = json.load(open(os.path.join(OUT_DIR, "repair_audit_log.json")))
h4 = ["Workbook", "Sheet", "Cell/Range", "Action Category", "Original Value/Formula", "Repaired Value/Formula", "Task Force Rationale"]
for j, ht in enumerate(h4, 1):
    c = ws4.cell(1, j, ht)
    c.fill = hdr_fill; c.font = hdr_font
for i, entry in enumerate(audit_entries, 2):
    ws4.cell(i, 1, entry["workbook"])
    ws4.cell(i, 2, entry["sheet"])
    ws4.cell(i, 3, entry["cell"])
    ws4.cell(i, 4, entry["category"])
    ws4.cell(i, 5, entry["old"])
    ws4.cell(i, 6, entry["new"])
    ws4.cell(i, 7, entry["rationale"])
for j, w in enumerate([20, 22, 16, 30, 34, 34, 60], 1):
    ws4.column_dimensions[get_column_letter(j)].width = w

master_xlsx_path = os.path.join(REP_DIR, "WISN_PERAK_MASTER_CONSOLIDATED.xlsx")
mwb.save(master_xlsx_path)
print("Saved Master Consolidated Workbook:", master_xlsx_path)

# ==============================================================================
# 3. REGENERATE UPDATED DIAGNOSTIC CHARTS REFLECTING APPROVED POLICY BASELINE
# ==============================================================================
plt.rcParams["font.sans-serif"] = "DejaVu Sans"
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

# Fig 1: Original Reported vs Repaired @ 1,656h vs Repaired @ 1,600h vs Actual
fig, ax = plt.subplots(figsize=(12, 6.6), dpi=220)
u_ord = usum.sort_values("Final_1600h_25dAL_7dMat", ascending=True).index.tolist()
y = np.arange(len(u_ord))
h = 0.20

b1 = ax.barh(y + 1.5*h, [usum.loc[u, "Orig_Reported"] for u in u_ord], height=h, label="Original Reported Summary (1,696h, Unfixed)", color="#94A3B8")
b2 = ax.barh(y + 0.5*h, [usum.loc[u, "Final_1656h_25dAL"] for u in u_ord], height=h, label="Repaired Task-Force Benchmark @ 1,656h (25d AL)", color="#3B82F6")
b3 = ax.barh(y - 0.5*h, [usum.loc[u, "Final_1600h_25dAL_7dMat"] for u in u_ord], height=h, label="Repaired Task-Force Benchmark @ 1,600h (25d AL + 7d Mat Pool)", color="#1D4ED8")
b4 = ax.barh(y - 1.5*h, [usum.loc[u, "Actual_Dec24"] for u in u_ord], height=h, label="Actual Doctors (Dec 2024, District Sheets)", color="#10B981")

for bars, col in [(b1, "#475569"), (b2, "#1D4ED8"), (b3, "#1E3A8A"), (b4, "#065F46")]:
    for bar in bars:
        w = bar.get_width()
        ax.text(w + 0.28, bar.get_y() + bar.get_height()/2, f"{w:.1f}", va="center", ha="left", fontsize=7.5, color=col, fontweight="bold")

ax.set_yticks(y)
ax.set_yticklabels([unit_labels[u] for u in u_ord], fontsize=9.5, fontweight="bold")
ax.set_xlabel("Medical Officer Full-Time Equivalents (FTE)", fontsize=10, fontweight="bold")
ax.set_title("Final Repaired Perak PKD Medical Officer WISN by Program Unit:\nOriginal Reported vs. Approved Policy Range (AWT = 1,600 – 1,656 hrs/yr, Co-Shared & Imputed)", fontsize=11.5, fontweight="bold", pad=12)
ax.set_xlim(0, 34.5)
ax.grid(axis="x", linestyle="--", alpha=0.4)
ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.10), ncol=2, frameon=True, facecolor="white", framealpha=0.96, fontsize=8.6)
plt.tight_layout()
p1 = os.path.join(CHART_DIR, "fig1_reported_vs_corrected_by_unit.png")
plt.savefig(p1, bbox_inches="tight"); plt.close()

# Fig 2: Final Repaired Heatmap (@ 1,656h vs @ 1,600h)
fig, axes = plt.subplots(1, 2, figsize=(15, 6.8), dpi=220, sharey=True)
units_col_order = ["NCDC", "PRIMER", "TB_KUSTA", "KPAS", "CDC", "VEKTOR", "PKS", "UPKA", "MCH"]
short_pkd = {p: ("LMS" if "Larut" in p else p) for p in pkd_order}
cmap = ListedColormap(["#7F1D1D", "#DC2626", "#F97316", "#FACC15", "#22C55E", "#38BDF8"])
norm = BoundaryNorm([0.0, 0.30, 0.50, 0.70, 0.90, 1.20, 4.0], cmap.N)

merged["ratio_1656"] = merged["act24"] / merged["req_1656"]
for ax_i, (col_m, t_sub) in enumerate([
    ("ratio_1656", "A. Repaired WISN Ratio @ AWT = 1,656 hrs/yr\n(25d Annual Leave Upper-AWT Bound)"),
    ("ratio", "B. Repaired WISN Ratio @ AWT = 1,600 hrs/yr\n(25d Annual Leave + 7d Maternity Pool Baseline)"),
]):
    piv = merged.pivot(index="pkd", columns="unit", values=col_m).reindex(index=pkd_order, columns=units_col_order)
    axes[ax_i].imshow(piv.values, cmap=cmap, norm=norm, aspect="auto")
    axes[ax_i].set_xticks(np.arange(len(units_col_order)))
    axes[ax_i].set_xticklabels([u.replace("_", "\n") for u in units_col_order], fontsize=8.5, fontweight="bold")
    if ax_i == 0:
        axes[ax_i].set_yticks(np.arange(len(pkd_order)))
        axes[ax_i].set_yticklabels([short_pkd[p] for p in pkd_order], fontsize=9.5, fontweight="bold")
    axes[ax_i].set_title(t_sub, fontsize=10.5, fontweight="bold", pad=10)
    for r_i in range(len(pkd_order)):
        for c_i in range(len(units_col_order)):
            val = piv.values[r_i, c_i]
            tc = "white" if (val < 0.50 or (0.90 <= val < 1.20)) else "#0F172A"
            axes[ax_i].text(c_i, r_i, f"{val:.2f}", ha="center", va="center", fontsize=8, fontweight="bold", color=tc)

legend_patches = [
    mpatches.Patch(color="#7F1D1D", label="<0.30 Extremely High Pressure"),
    mpatches.Patch(color="#DC2626", label="0.30–0.49 Very High Pressure"),
    mpatches.Patch(color="#F97316", label="0.50–0.69 High Pressure"),
    mpatches.Patch(color="#FACC15", label="0.70–0.89 Moderately High"),
    mpatches.Patch(color="#22C55E", label="0.90–1.19 Normal (Balanced)"),
    mpatches.Patch(color="#38BDF8", label="≥1.20 Low Pressure (Surplus)"),
]
fig.legend(handles=legend_patches, loc="lower center", ncol=6, fontsize=8, frameon=True, bbox_to_anchor=(0.5, -0.01))
fig.suptitle("Final Repaired Perak PKD Medical Officer Workload Pressure Matrix Across All 12 Districts & 9 Units", fontsize=12, fontweight="bold", y=0.99)
plt.tight_layout(rect=[0, 0.05, 1, 0.95])
p2 = os.path.join(CHART_DIR, "fig2_wisn_ratio_heatmap.png")
plt.savefig(p2); plt.close()

# Fig 3: Final Repaired Structural Composition (@ 1,600h)
fig, ax = plt.subplots(figsize=(11, 5.8), dpi=220)
u_dec = usum.loc[u_ord]
x = np.arange(len(u_ord))
hsa_v = u_dec["HSA_1600"].values
caf_v = u_dec["CAF_Uplift_1600"].values
iaf_v = u_dec["IAF_1600"].values
tots = hsa_v + caf_v + iaf_v

ax.bar(x, hsa_v, width=0.55, label="Core Health Service Activities (HSA)", color="#1D4ED8")
ax.bar(x, caf_v, width=0.55, bottom=hsa_v, label="Support Activities Uplift [HSA × (CAF − 1)]", color="#F59E0B")
ax.bar(x, iaf_v, width=0.55, bottom=hsa_v + caf_v, label="Additional Activities (IAF, Co-Shared)", color="#8B5CF6")
for i in range(len(x)):
    nh_pct = (caf_v[i] + iaf_v[i]) / tots[i] * 100
    ax.text(x[i], tots[i] + 0.35, f"{tots[i]:.1f} FTE\n({nh_pct:.0f}% allow.)", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
ax.set_xticks(x)
ax.set_xticklabels([u.replace("_", "\n") for u in u_ord], fontsize=9, fontweight="bold")
ax.set_ylabel("Repaired Required MO FTE (@ 1,600 hrs/yr)", fontsize=10, fontweight="bold")
ax.set_title("Repaired Workload Component Composition (@ 1,600 hrs/yr): Core HSA vs. Support (CAF) vs. Co-Shared IAS (IAF)", fontsize=11, fontweight="bold", pad=12)
ax.set_ylim(0, max(tots) * 1.18)
ax.grid(axis="y", linestyle="--", alpha=0.4)
ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
plt.tight_layout()
p3 = os.path.join(CHART_DIR, "fig3_workload_decomposition.png")
plt.savefig(p3); plt.close()

# Fig 4: District Gap & Final Policy Range Summary
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(14, 5.8), dpi=220, gridspec_kw={"width_ratios": [1.35, 1.0]})
y_d = np.arange(len(pkd_order))[::-1]
ax1.barh(y_d + 0.16, psum["Final_1600h"], height=0.28, label="Repaired @ 1,600h (25d AL + 7d Mat Pool)", color="#1D4ED8")
ax1.barh(y_d - 0.14, psum["Final_1656h"], height=0.28, label="Repaired @ 1,656h (25d AL Upper Bound)", color="#60A5FA")
ax1.scatter(psum["Actual_Dec24"], y_d, color="#10B981", edgecolor="#064E3B", s=75, zorder=5, label="Reported Actual FTE (Sum of 9 Units)")
for idx_p, pkd_n in enumerate(pkd_order):
    yd_v = y_d[idx_p]
    r1600 = psum.loc[pkd_n, "Final_1600h"]
    r1656 = psum.loc[pkd_n, "Final_1656h"]
    ac = psum.loc[pkd_n, "Actual_Dec24"]
    ax1.text(max(r1600, ac) + 0.4, yd_v, f"{r1656:.1f}–{r1600:.1f} | Act: {ac:.1f} ({ac-r1600:+.1f})", va="center", fontsize=7.8, fontweight="bold")
ax1.set_yticks(y_d)
ax1.set_yticklabels([short_pkd[p] for p in pkd_order], fontsize=9.5, fontweight="bold")
ax1.set_xlabel("Medical Officer FTE Across All 9 PKD Units", fontsize=9.5, fontweight="bold")
ax1.set_title("A. District-Level PKD Required Range (1,600–1,656h) vs. Actual FTE", fontsize=10.5, fontweight="bold")
ax1.set_xlim(0, max(psum["Final_1600h"]) * 1.42)
ax1.grid(axis="x", linestyle="--", alpha=0.4)
ax1.legend(loc="lower right", fontsize=8)

s_names = [
    "Original\nReported",
    "Repaired @ 1,656h\n(25d AL)",
    "Repaired @ 1,624h\n(25d AL+4d Mat)",
    "Repaired @ 1,600h\n(25d AL+7d Mat)",
    "Pooled PKD Posts\n(@ 1,656h)",
    "Pooled PKD Posts\n(@ 1,600h)",
]
s_vals = [
    usum["Orig_Reported"].sum(),
    usum["Final_1656h_25dAL"].sum(),
    usum["Final_1624h_Mid"].sum(),
    usum["Final_1600h_25dAL_7dMat"].sum(),
    psum["Pooled_Posts_1656h"].sum(),
    psum["Pooled_Posts_1600h"].sum(),
]
s_cols = ["#94A3B8", "#3B82F6", "#2563EB", "#1D4ED8", "#0D9488", "#0F766E"]
xs = np.arange(len(s_names))
bs = ax2.bar(xs, s_vals, color=s_cols, width=0.56)
ax2.axhline(usum["Actual_Dec24"].sum(), color="#10B981", linestyle="--", linewidth=1.8, label=f"Sheet Actual Sum ({usum['Actual_Dec24'].sum():.1f} FTE)")
for b in bs:
    hv = b.get_height()
    ax2.text(b.get_x() + b.get_width()/2, hv + 1.8, f"{hv:.1f}", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
ax2.set_xticks(xs)
ax2.set_xticklabels(s_names, rotation=28, ha="right", fontsize=8.2, fontweight="bold")
ax2.set_ylabel("Perak Total PKD Medical Officers (FTE / Posts)", fontsize=9.5, fontweight="bold")
ax2.set_title("B. Final Approved Perak MO WISN Policy Window\n(1,600 – 1,656 hrs/yr & Cluster-Pooled Posts)", fontsize=10.5, fontweight="bold")
ax2.set_ylim(0, max(s_vals) * 1.15)
ax2.grid(axis="y", linestyle="--", alpha=0.4)
ax2.legend(loc="lower right", fontsize=8.5)
plt.tight_layout()
p4 = os.path.join(CHART_DIR, "fig4_district_total_gap_and_awt_sensitivity.png")
plt.savefig(p4); plt.close()

for p in [p1, p2, p3, p4]:
    shutil.copy2(p, os.path.join(ARTIFACT_DIR, os.path.basename(p)))
print("Updated all 4 charts and copied to artifact directory.")
