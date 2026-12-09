import os
import re
import json
import math
import openpyxl
import pandas as pd
import numpy as np

DATA_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "data")
OUT_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "outputs")
os.makedirs(OUT_DIR, exist_ok=True)

# Canonical 12 districts of Perak
CANONICAL_PKDS = [
    "Larut, Matang dan Selama",
    "Kinta",
    "Manjung",
    "Kuala Kangsar",
    "Kerian",
    "Kampar",
    "Batang Padang",
    "Muallim",
    "Hulu Perak",
    "Perak Tengah",
    "Hilir Perak",
    "Bagan Datuk",
]

def normalize_pkd(name):
    if not name:
        return None
    s = str(name).upper().strip()
    s = s.replace("\xa0", " ").replace(".", " ")
    s = re.sub(r"\s+", " ", s)
    s = re.sub(r"^PKD\s+", "", s)
    s = re.sub(r"^PEJABAT KESIHATAN DAERAH\s+", "", s)
    s = re.sub(r"^PKS\s+", "", s)
    mapping = {
        "LMS": "Larut, Matang dan Selama",
        "LARUT MATANG SELAMA": "Larut, Matang dan Selama",
        "LARUT, MATANG DAN SELAMA": "Larut, Matang dan Selama",
        "LARUT MATANG DAN SELAMA": "Larut, Matang dan Selama",
        "KTA": "Kinta",
        "KINTA": "Kinta",
        "KINTA1": "Kinta",
        "MJG": "Manjung",
        "MANJUNG": "Manjung",
        "KK": "Kuala Kangsar",
        "K KANGSAR": "Kuala Kangsar",
        "KUALA KANGSAR": "Kuala Kangsar",
        "KRN": "Kerian",
        "KERIAN": "Kerian",
        "KAMPAR": "Kampar",
        "BTG PDG": "Batang Padang",
        "BATANG PADANG": "Batang Padang",
        "BATANGPADANG": "Batang Padang",
        "MUA": "Muallim",
        "MUALIM": "Muallim",
        "MUALLIM": "Muallim",
        "HUP": "Hulu Perak",
        "HULU PERAK": "Hulu Perak",
        "HULUPERAK": "Hulu Perak",
        "PRK TGH": "Perak Tengah",
        "PERAK TGH": "Perak Tengah",
        "PERAK TENGAH": "Perak Tengah",
        "PERAKTENGAH": "Perak Tengah",
        "HIP": "Hilir Perak",
        "HILIR PERAK": "Hilir Perak",
        "HILIRPERAK": "Hilir Perak",
        "BGN DTH": "Bagan Datuk",
        "BGN DATUK": "Bagan Datuk",
        "BAGAN DATUK": "Bagan Datuk",
        "BAGANDATUK": "Bagan Datuk",
    }
    if s in mapping:
        return mapping[s]
    for k, v in mapping.items():
        if k in s and len(k) >= 4:
            return v
    return None

# Map each workbook to its 12 visible district sheets
WORKBOOK_CONFIG = {
    "CDC": {
        "file": "WISN CDC.xlsx",
        "district_sheets": ["LMS", "KTA", "MJG", "KK", "KRN", "KAMPAR", "BTG PDG", "MUA", "HUP", "PRK TGH", "HIP", "BGN DTH"],
        "summary_sheet": "Summary",
        "summary_rows": (2, 13, 2, 3, 4, 5, 6, 7, 8, 9, 10), # (r_start, r_end, pkd_col, hsa_col, caf_col, iaf_col, req_col, act24_col, ratio_col, act25_col, war_col)
    },
    "KPAS": {
        "file": "WISN KPAS.xlsx",
        "district_sheets": ["LMS ", "KINTA ", "MANJUNG ", "KUALA KANGSAR ", "KERIAN ", "KAMPAR ", "BATANG PADANG ", "MUALLIM ", "HULU PERAK ", "PERAK TENGAH ", "HILIR PERAK ", "BAGAN DATUK "],
        "summary_sheet": "Summary",
        "summary_rows": (9, 20, 2, 3, 4, 5, 6, 7, 8, 9, 10),
    },
    "MCH": {
        "file": "WISN MCH.xlsx",
        "district_sheets": ["LMS", "KINTA", "MANJUNG", "KUALA KANGSAR", "KERIAN", "KAMPAR", "BTG PDG", "MUALLIM", "HULU PERAK", "PERAK TENGAH", "HILIR PERAK", "BAGAN DATUK"],
        "summary_sheet": "SUMMARY",
        "summary_rows": (7, 18, 2, 3, 4, 5, 6, 7, 8, 9, 10),
    },
    "NCDC": {
        "file": "WISN NCDC.xlsx",
        "district_sheets": ["PKD LMS", "PKD KINTA", "PKD MANJUNG", "PKD KUALA KANGSAR", "PKD KERIAN", "PKD KAMPAR", "PKD BATANG PADANG", "PKD MUALLIM", "PKD HULU PERAK", "PKD PERAK TENGAH", "PKD HILIR PERAK", "PKD BAGAN DATUK"],
        "summary_sheet": "Summary",
        "summary_rows": (7, 18, 2, 3, 4, 5, 6, 7, 8, 9, 10),
    },
    "PKS": {
        "file": "WISN PKS.xlsx",
        "district_sheets": ["LMS", "Kinta", "Manjung", "K.Kangsar", "Kerian", "Kampar", "Batangpadang", "Muallim", "HuluPerak", "PerakTengah", "HilirPerak", "BaganDatuk"],
        "summary_sheet": "SUMMARY",
        "summary_rows": (7, 18, 2, 3, 4, 5, 6, 7, 8, 9, 10),
    },
    "PRIMER": {
        "file": "WISN PRIMER.xlsx",
        "district_sheets": ["PKD LARUT MATANG SELAMA", "PKD KINTA", "PKD MANJUNG", "PKD KUALA KANGSAR", "PKD KERIAN", "PKD KAMPAR", "PKD BATANG PADANG", "PKD MUALIM", "PKD HULU PERAK", "PKD PERAK TENGAH", "PKD HILIR PERAK", "PKD BAGAN DATUK"],
        "summary_sheet": "Summary PKD",
        "summary_rows": (7, 18, 2, 3, 4, 5, 6, 7, 8, 9, 10),
    },
    "TB_KUSTA": {
        "file": "WISN TB KUSTA.xlsx",
        "district_sheets": ["LMS", "Kinta1", "Manjung", "Kuala Kangsar", "Kerian", "Kampar", "Batang Padang", "Muallim", "Hulu Perak", "Perak Tengah", "HilirPerak", "Bagan Datuk"],
        "summary_sheet": "Summary",
        "summary_rows": (7, 18, 2, 3, 4, 5, 6, 7, 8, 9, 10),
    },
    "UPKA": {
        "file": "WISN UPKA.xlsx",
        "district_sheets": ["LMS", "Kinta", "Manjung", "Kuala Kangsar", "Kerian", "Kampar", "Batang Padang", "Muallim", "Hulu Perak", "Perak Tengah", "Hilir Perak", "Bagan Datuk"],
        "summary_sheet": "Summary",
        "summary_rows": (4, 15, 2, 3, 4, 5, 6, 7, 8, 9, 10),
    },
    "VEKTOR": {
        "file": "WISN VEKTOR.xlsx",
        "district_sheets": ["LMS", "Kinta", "Manjung.", "Kuala Kangsar", "Kerian", "Kampar", "Batang Padang", "Muallim", "Hulu Perak", "Perak Tengah", "Hilir Perak", "Bagan Datuk"],
        "summary_sheet": "Summary",
        "summary_rows": (7, 18, 2, 3, 4, 5, 6, 7, 8, 9, 10),
    },
}

def to_float(x):
    if x is None:
        return None
    if isinstance(x, (int, float)):
        return float(x)
    s = str(x).strip()
    if not s or s.startswith("#") or s.startswith("="):
        return None
    try:
        return float(s)
    except:
        return None

def parse_district_sheet(unit, sname, ws_f, ws_v):
    """
    Generic parser for a district sheet across both standard (col A=activity, col F=result)
    and KPAS (col B=activity, col G=result) layouts.
    """
    is_kpas = (unit == "KPAS")
    act_col = 2 if is_kpas else 1
    wt_text_col = 3 if is_kpas else 2
    rate_or_hrs_col = 4 if is_kpas else 3
    sw_or_pct_or_n_col = 5 if is_kpas else 4
    wl_or_ias_col = 6 if is_kpas else 5
    res_col = 7 if is_kpas else 6
    awt_col = 13 if is_kpas else 12  # M8 in KPAS, L8 in others

    # Metadata rows 2-4
    meta = {}
    for r in [2, 3, 4]:
        row_strs = [str(ws_v.cell(r, c).value).strip() for c in range(1, 8) if ws_v.cell(r, c).value is not None and str(ws_v.cell(r, c).value).strip() not in ("", ":")]
        meta[f"r{r}"] = " | ".join(row_strs)

    # AWT row 8
    c_start = 3 if is_kpas else 2
    awt_vals = [to_float(ws_v.cell(8, c).value) for c in range(c_start, c_start + 12)]
    awt_hours = to_float(ws_v.cell(8, awt_col).value)

    # Locate section boundaries dynamically
    max_r = ws_f.max_row or 0
    hsa_header_r = None
    cas_header_r = None
    ias_header_r = None
    req_r = None
    act24_r = None
    ratio_r = None
    act25_r = None
    warrant_r = None
    max_acc_r = None

    for r in range(9, min(max_r + 1, 130)):
        txt_a = str(ws_v.cell(r, act_col).value or "").strip().lower()
        txt_prev = str(ws_v.cell(r, 1).value or "").strip().lower()
        combined = txt_a + " " + txt_prev
        if "health service activities" in combined and hsa_header_r is None:
            hsa_header_r = r
        elif txt_a.startswith("category allowance") and cas_header_r is None:
            cas_header_r = r
        elif txt_a.startswith("individual allowance") and ias_header_r is None:
            ias_header_r = r
        elif "total number of doctors required" in combined and req_r is None:
            req_r = r
        elif "actual number of doctors by dec" in combined and act24_r is None:
            act24_r = r
        elif txt_a.startswith("wisn ratio") and ratio_r is None:
            ratio_r = r
        elif "actual number of doctors by" in combined and r != act24_r and act25_r is None:
            act25_r = r
        elif "according to warrant" in combined and warrant_r is None:
            warrant_r = r
        elif "maximum number of doctors" in combined and max_acc_r is None:
            max_acc_r = r

    # Parse HSA rows: between hsa_header_r+1 and cas_header_r-1
    hsa_rows = []
    hsa_total_r = None
    for r in range(hsa_header_r + 1, cas_header_r):
        act_name = ws_v.cell(r, act_col).value
        f_res = ws_f.cell(r, res_col).value
        v_res = to_float(ws_v.cell(r, res_col).value)
        # Check if this is the HSA Total row
        if (isinstance(f_res, str) and ("SUM(" in f_res.upper() or "SUMMARY!" in f_res.upper())) and (
            act_name is None or str(act_name).strip().lower() == "total"
        ):
            hsa_total_r = r
            break
        if str(act_name or "").strip().lower() == "total":
            hsa_total_r = r
            break
        # Skip pure section headers in KPAS (like PELAKSANAAN, PEMANTAUAN, AUDIT) where activity col is empty
        if act_name is None and ws_v.cell(r, wt_text_col).value is None and v_res is None:
            continue
        wt_txt = ws_v.cell(r, wt_text_col).value
        c_val = to_float(ws_v.cell(r, rate_or_hrs_col).value)
        c_form = ws_f.cell(r, rate_or_hrs_col).value
        sw_val = to_float(ws_v.cell(r, sw_or_pct_or_n_col).value)
        sw_form = ws_f.cell(r, sw_or_pct_or_n_col).value
        wl_val = to_float(ws_v.cell(r, wl_or_ias_col).value)
        wl_raw = ws_v.cell(r, wl_or_ias_col).value
        calc_req = (wl_val / sw_val) if (wl_val is not None and sw_val and sw_val != 0) else 0.0
        hsa_rows.append({
            "row": r,
            "activity": str(act_name).strip() if act_name else "",
            "wt_text": str(wt_txt).strip() if wt_txt else "",
            "rate_val": c_val,
            "rate_form": str(c_form),
            "sw_val": sw_val,
            "sw_form": str(sw_form),
            "annual_workload": wl_val,
            "workload_is_blank": (wl_raw is None or str(wl_raw).strip() == ""),
            "sheet_req": v_res if v_res is not None else 0.0,
            "sheet_req_form": str(f_res),
            "true_row_req": calc_req,
        })

    sheet_hsa_total = to_float(ws_v.cell(hsa_total_r, res_col).value) if hsa_total_r else None
    sheet_hsa_form = str(ws_f.cell(hsa_total_r, res_col).value) if hsa_total_r else None
    true_hsa_total = sum(x["true_row_req"] for x in hsa_rows)

    # Parse CAS rows: between cas_header_r+1 and ias_header_r-1
    cas_rows = []
    cas_total_r = None
    caf_r = None
    for r in range(cas_header_r + 1, ias_header_r):
        act_name = ws_v.cell(r, act_col).value
        lbl_c = str(ws_v.cell(r, rate_or_hrs_col).value or "").strip().lower()
        lbl_e = str(ws_v.cell(r, wl_or_ias_col).value or "").strip().lower()
        if "total cas" in lbl_c:
            cas_total_r = r
            # check if CAF is on this row or next row
            if ws_v.cell(r, res_col).value is not None:
                caf_r = r
            elif ws_v.cell(r + 1, res_col).value is not None:
                caf_r = r + 1
            break
        if act_name is not None and str(act_name).strip() != "":
            wt_txt = ws_v.cell(r, wt_text_col).value
            hrs_yr = to_float(ws_v.cell(r, rate_or_hrs_col).value)
            hrs_form = ws_f.cell(r, rate_or_hrs_col).value
            pct_val = to_float(ws_v.cell(r, sw_or_pct_or_n_col).value)
            pct_form = ws_f.cell(r, sw_or_pct_or_n_col).value
            true_pct = (hrs_yr / awt_hours) if (hrs_yr is not None and awt_hours) else (pct_val or 0.0)
            cas_rows.append({
                "row": r,
                "activity": str(act_name).strip(),
                "wt_text": str(wt_txt).strip() if wt_txt else "",
                "hrs_yr": hrs_yr,
                "hrs_form": str(hrs_form),
                "sheet_pct": pct_val if pct_val is not None else 0.0,
                "pct_form": str(pct_form),
                "true_pct_from_hrs": true_pct,
            })

    sheet_tcas = to_float(ws_v.cell(cas_total_r, sw_or_pct_or_n_col).value) if cas_total_r else None
    sheet_tcas_form = str(ws_f.cell(cas_total_r, sw_or_pct_or_n_col).value) if cas_total_r else None
    sheet_caf = to_float(ws_v.cell(caf_r, res_col).value) if caf_r else None
    sheet_caf_form = str(ws_f.cell(caf_r, res_col).value) if caf_r else None
    true_tcas_sheet_pcts = sum(x["sheet_pct"] for x in cas_rows)
    true_tcas_from_hrs = sum(x["true_pct_from_hrs"] for x in cas_rows)
    true_caf_sheet_pcts = 1.0 / (1.0 - true_tcas_sheet_pcts)
    true_caf_from_hrs = 1.0 / (1.0 - true_tcas_from_hrs)

    # Parse IAS rows: between ias_header_r+1 and req_r-1
    ias_rows = []
    ias_total_r = None
    for r in range(ias_header_r + 1, req_r):
        act_name = ws_v.cell(r, act_col).value
        lbl_d = str(ws_v.cell(r, sw_or_pct_or_n_col).value or "").strip().lower()
        if "total ias" in lbl_d:
            ias_total_r = r
            break
        if act_name is not None and str(act_name).strip() != "":
            wt_txt = ws_v.cell(r, wt_text_col).value
            hrs_yr = to_float(ws_v.cell(r, rate_or_hrs_col).value)
            hrs_raw = ws_v.cell(r, rate_or_hrs_col).value
            hrs_form = ws_f.cell(r, rate_or_hrs_col).value
            n_staff = to_float(ws_v.cell(r, sw_or_pct_or_n_col).value)
            n_raw = ws_v.cell(r, sw_or_pct_or_n_col).value
            ias_hrs = to_float(ws_v.cell(r, wl_or_ias_col).value)
            ias_form = ws_f.cell(r, wl_or_ias_col).value
            # Note: in KPAS, col F (wl_or_ias_col=6) is IAS hours! Wait: let's check KPAS IAS formula!
            true_ias_hrs = (hrs_yr or 0.0) * (n_staff if n_staff is not None else 0.0)
            ias_rows.append({
                "row": r,
                "activity": str(act_name).strip(),
                "wt_text": str(wt_txt).strip() if wt_txt else "",
                "hrs_yr": hrs_yr,
                "hrs_is_blank": (hrs_raw is None or str(hrs_raw).strip() == ""),
                "hrs_form": str(hrs_form),
                "n_staff": n_staff,
                "n_is_blank": (n_raw is None or str(n_raw).strip() == ""),
                "sheet_ias_hrs": ias_hrs if ias_hrs is not None else 0.0,
                "ias_form": str(ias_form),
                "true_ias_hrs": true_ias_hrs,
            })

    sheet_tias_hrs = to_float(ws_v.cell(ias_total_r, wl_or_ias_col).value) if ias_total_r else None
    sheet_tias_form = str(ws_f.cell(ias_total_r, wl_or_ias_col).value) if ias_total_r else None
    sheet_iaf = to_float(ws_v.cell(ias_total_r, res_col).value) if ias_total_r else None
    sheet_iaf_form = str(ws_f.cell(ias_total_r, res_col).value) if ias_total_r else None

    # Notice in Muallim TB_KUSTA, E41:E48 were hardcoded differently from C*D; track both sum(sheet_ias_hrs) and sum(C*D)
    sum_sheet_ias_hrs = sum(x["sheet_ias_hrs"] for x in ias_rows)
    sum_cd_ias_hrs = sum(x["true_ias_hrs"] for x in ias_rows)
    true_iaf_from_sheet_rows = sum_sheet_ias_hrs / awt_hours if awt_hours else 0.0
    true_iaf_from_cd = sum_cd_ias_hrs / awt_hours if awt_hours else 0.0

    sheet_req = to_float(ws_v.cell(req_r, res_col).value) if req_r else None
    sheet_req_form = str(ws_f.cell(req_r, res_col).value) if req_r else None
    act24 = to_float(ws_v.cell(act24_r, res_col).value) if act24_r else None
    sheet_ratio = to_float(ws_v.cell(ratio_r, res_col).value) if ratio_r else None
    sheet_ratio_form = str(ws_f.cell(ratio_r, res_col).value) if ratio_r else None
    act25 = to_float(ws_v.cell(act25_r, res_col).value) if act25_r else None
    warrant = to_float(ws_v.cell(warrant_r, res_col).value) if warrant_r else None
    max_acc = to_float(ws_v.cell(max_acc_r, res_col).value) if max_acc_r else None

    # Recompute Required using true row sums (fixing truncated SUMs and fixing MCH SUM(HSA,CAF,IAF) bug)
    recalc_req = (true_hsa_total * true_caf_sheet_pcts) + true_iaf_from_sheet_rows
    recalc_ratio = (act24 / recalc_req) if (act24 is not None and recalc_req > 0) else None

    return {
        "unit": unit,
        "sheet": sname,
        "pkd": normalize_pkd(sname),
        "meta": meta,
        "awt_vals": awt_vals,
        "awt_hours": awt_hours,
        "hsa_count": len(hsa_rows),
        "cas_count": len(cas_rows),
        "ias_count": len(ias_rows),
        "sheet_hsa": sheet_hsa_total,
        "sheet_hsa_form": sheet_hsa_form,
        "true_hsa": true_hsa_total,
        "sheet_tcas": sheet_tcas,
        "sheet_tcas_form": sheet_tcas_form,
        "true_tcas": true_tcas_sheet_pcts,
        "true_tcas_from_hrs": true_tcas_from_hrs,
        "sheet_caf": sheet_caf,
        "sheet_caf_form": sheet_caf_form,
        "true_caf": true_caf_sheet_pcts,
        "true_caf_from_hrs": true_caf_from_hrs,
        "sheet_tias_hrs": sheet_tias_hrs,
        "sheet_tias_form": sheet_tias_form,
        "sum_sheet_ias_hrs": sum_sheet_ias_hrs,
        "sum_cd_ias_hrs": sum_cd_ias_hrs,
        "sheet_iaf": sheet_iaf,
        "sheet_iaf_form": sheet_iaf_form,
        "true_iaf": true_iaf_from_sheet_rows,
        "true_iaf_cd": true_iaf_from_cd,
        "sheet_req": sheet_req,
        "sheet_req_form": sheet_req_form,
        "recalc_req": recalc_req,
        "act24": act24,
        "sheet_ratio": sheet_ratio,
        "sheet_ratio_form": sheet_ratio_form,
        "recalc_ratio": recalc_ratio,
        "act25": act25,
        "warrant": warrant,
        "max_acc": max_acc,
        "hsa_rows": hsa_rows,
        "cas_rows": cas_rows,
        "ias_rows": ias_rows,
    }

all_records = []
summary_records = []

for unit, cfg in WORKBOOK_CONFIG.items():
    fpath = os.path.join(DATA_DIR, cfg["file"])
    wb_f = openpyxl.load_workbook(fpath, data_only=False)
    wb_v = openpyxl.load_workbook(fpath, data_only=True)

    # Parse Summary sheet
    r_s, r_e, c_pkd, c_hsa, c_caf, c_iaf, c_req, c_a24, c_rat, c_a25, c_war = cfg["summary_rows"]
    ws_sf = wb_f[cfg["summary_sheet"]]
    ws_sv = wb_v[cfg["summary_sheet"]]
    for r in range(r_s, r_e + 1):
        raw_pkd = ws_sv.cell(r, c_pkd).value
        pkd = normalize_pkd(raw_pkd)
        # Note: in PRIMER Summary PKD, B7 is merged B2:D2 reference, let's fallback to formula sheet name if needed
        if not pkd:
            f_pkd = str(ws_sf.cell(r, c_pkd).value or "")
            m = re.search(r"'?([^'!]+)'?!", f_pkd)
            if m:
                pkd = normalize_pkd(m.group(1))
        summary_records.append({
            "unit": unit,
            "pkd": pkd,
            "raw_pkd": str(raw_pkd),
            "sum_hsa": to_float(ws_sv.cell(r, c_hsa).value),
            "sum_caf": to_float(ws_sv.cell(r, c_caf).value),
            "sum_iaf": to_float(ws_sv.cell(r, c_iaf).value),
            "sum_req": to_float(ws_sv.cell(r, c_req).value),
            "sum_act24": to_float(ws_sv.cell(r, c_a24).value),
            "sum_ratio": to_float(ws_sv.cell(r, c_rat).value),
            "sum_act25": to_float(ws_sv.cell(r, c_a25).value),
            "sum_warrant": to_float(ws_sv.cell(r, c_war).value),
            "f_req": str(ws_sf.cell(r, c_req).value),
            "f_act24": str(ws_sf.cell(r, c_a24).value),
            "f_iaf": str(ws_sf.cell(r, c_iaf).value),
            "f_warrant": str(ws_sf.cell(r, c_war).value),
        })

    # Parse all 12 district sheets
    for sname in cfg["district_sheets"]:
        rec = parse_district_sheet(unit, sname, wb_f[sname], wb_v[sname])
        all_records.append(rec)

print(f"Parsed {len(all_records)} district sheets and {len(summary_records)} summary rows.")

# Merge summary_records with district sheet records
sum_map = {(x["unit"], x["pkd"]): x for x in summary_records}

flat_rows = []
discrepancies = []

for rec in all_records:
    key = (rec["unit"], rec["pkd"])
    srec = sum_map.get(key, {})
    
    # Check discrepancies
    # 1. Sheet HSA vs True HSA (truncated SUM)
    if rec["sheet_hsa"] is not None and abs(rec["sheet_hsa"] - rec["true_hsa"]) > 1e-4:
        discrepancies.append({
            "type": "TRUNCATED_OR_WRONG_HSA_SUM",
            "unit": rec["unit"], "pkd": rec["pkd"], "sheet": rec["sheet"],
            "sheet_val": rec["sheet_hsa"], "true_val": rec["true_hsa"],
            "diff": rec["true_hsa"] - rec["sheet_hsa"], "formula": rec["sheet_hsa_form"]
        })
    # 2. Sheet TCAS vs True TCAS
    if rec["sheet_tcas"] is not None and abs(rec["sheet_tcas"] - rec["true_tcas"]) > 1e-4:
        discrepancies.append({
            "type": "TRUNCATED_OR_WRONG_CAS_SUM",
            "unit": rec["unit"], "pkd": rec["pkd"], "sheet": rec["sheet"],
            "sheet_val": rec["sheet_tcas"], "true_val": rec["true_tcas"],
            "diff": rec["true_tcas"] - rec["sheet_tcas"], "formula": rec["sheet_tcas_form"]
        })
    # 3. Sheet TIAS vs Sum of sheet IAS rows
    if rec["sheet_tias_hrs"] is not None and abs(rec["sheet_tias_hrs"] - rec["sum_sheet_ias_hrs"]) > 1e-3:
        discrepancies.append({
            "type": "TRUNCATED_OR_WRONG_IAS_SUM",
            "unit": rec["unit"], "pkd": rec["pkd"], "sheet": rec["sheet"],
            "sheet_val": rec["sheet_tias_hrs"], "true_val": rec["sum_sheet_ias_hrs"],
            "diff": rec["sum_sheet_ias_hrs"] - rec["sheet_tias_hrs"], "formula": rec["sheet_tias_form"]
        })
    # 4. IAS row hardcoded override (sheet_ias_hrs != C*D)
    if abs(rec["sum_sheet_ias_hrs"] - rec["sum_cd_ias_hrs"]) > 1e-3:
        discrepancies.append({
            "type": "IAS_ROW_FORMULA_OVERWRITTEN",
            "unit": rec["unit"], "pkd": rec["pkd"], "sheet": rec["sheet"],
            "sheet_val": rec["sum_sheet_ias_hrs"], "true_val": rec["sum_cd_ias_hrs"],
            "diff": rec["sum_cd_ias_hrs"] - rec["sum_sheet_ias_hrs"], "formula": "Row E != C*D"
        })
    # 5. Sheet Required vs Recalc Required (catches MCH =SUM(HSA,CAF,IAF) + cascading truncated SUMs)
    if rec["sheet_req"] is not None and abs(rec["sheet_req"] - rec["recalc_req"]) > 1e-3:
        discrepancies.append({
            "type": "SHEET_REQUIRED_FORMULA_ERROR",
            "unit": rec["unit"], "pkd": rec["pkd"], "sheet": rec["sheet"],
            "sheet_val": rec["sheet_req"], "true_val": rec["recalc_req"],
            "diff": rec["recalc_req"] - rec["sheet_req"], "formula": rec["sheet_req_form"]
        })
    # 6. Summary vs District Sheet mismatches
    if srec:
        if srec["sum_req"] is not None and rec["sheet_req"] is not None and abs(srec["sum_req"] - rec["sheet_req"]) > 1e-2:
            discrepancies.append({
                "type": "SUMMARY_VS_SHEET_REQ_MISMATCH",
                "unit": rec["unit"], "pkd": rec["pkd"], "sheet": rec["sheet"],
                "sheet_val": rec["sheet_req"], "summary_val": srec["sum_req"],
                "diff": srec["sum_req"] - rec["sheet_req"], "formula": srec["f_req"]
            })
        if srec["sum_act24"] is not None and rec["act24"] is not None and abs(srec["sum_act24"] - rec["act24"]) > 1e-2:
            discrepancies.append({
                "type": "SUMMARY_VS_SHEET_ACT24_MISMATCH",
                "unit": rec["unit"], "pkd": rec["pkd"], "sheet": rec["sheet"],
                "sheet_val": rec["act24"], "summary_val": srec["sum_act24"],
                "diff": srec["sum_act24"] - rec["act24"], "formula": srec["f_act24"]
            })
        if srec["sum_hsa"] is not None and rec["sheet_hsa"] is not None and abs(srec["sum_hsa"] - rec["sheet_hsa"]) > 1e-2:
            discrepancies.append({
                "type": "SUMMARY_VS_SHEET_HSA_MISMATCH",
                "unit": rec["unit"], "pkd": rec["pkd"], "sheet": rec["sheet"],
                "sheet_val": rec["sheet_hsa"], "summary_val": srec["sum_hsa"],
                "diff": srec["sum_hsa"] - rec["sheet_hsa"], "formula": "Summary HSA"
            })
        if srec["sum_iaf"] is not None and rec["sheet_iaf"] is not None and abs(srec["sum_iaf"] - rec["sheet_iaf"]) > 1e-2:
            discrepancies.append({
                "type": "SUMMARY_VS_SHEET_IAF_MISMATCH",
                "unit": rec["unit"], "pkd": rec["pkd"], "sheet": rec["sheet"],
                "sheet_val": rec["sheet_iaf"], "summary_val": srec["sum_iaf"],
                "diff": srec["sum_iaf"] - rec["sheet_iaf"], "formula": srec["f_iaf"]
            })

    flat_rows.append({
        "unit": rec["unit"],
        "pkd": rec["pkd"],
        "sheet": rec["sheet"],
        "meta_r2": rec["meta"]["r2"],
        "meta_r3": rec["meta"]["r3"],
        "meta_r4": rec["meta"]["r4"],
        "awt_hours": rec["awt_hours"],
        "sum_req": srec.get("sum_req"),
        "sheet_req": rec["sheet_req"],
        "recalc_req": rec["recalc_req"],
        "sum_act24": srec.get("sum_act24"),
        "sheet_act24": rec["act24"],
        "sum_act25": srec.get("sum_act25"),
        "sheet_act25": rec["act25"],
        "sum_warrant": srec.get("sum_warrant"),
        "sheet_warrant": rec["warrant"],
        "sheet_hsa": rec["sheet_hsa"],
        "true_hsa": rec["true_hsa"],
        "sheet_tcas": rec["sheet_tcas"],
        "true_tcas": rec["true_tcas"],
        "sheet_caf": rec["sheet_caf"],
        "true_caf": rec["true_caf"],
        "sheet_iaf": rec["sheet_iaf"],
        "true_iaf": rec["true_iaf"],
        "sum_ratio": srec.get("sum_ratio"),
        "sheet_ratio": rec["sheet_ratio"],
        "recalc_ratio": rec["recalc_ratio"],
    })

df = pd.DataFrame(flat_rows)
df.to_csv(os.path.join(OUT_DIR, "master_108_wisn.csv"), index=False)

with open(os.path.join(OUT_DIR, "all_108_parsed.json"), "w") as f:
    json.dump(all_records, f, indent=2)

with open(os.path.join(OUT_DIR, "discrepancies.json"), "w") as f:
    json.dump(discrepancies, f, indent=2)

print(f"\nTotal formula/link discrepancies detected across 108 sheets: {len(discrepancies)}")
disc_df = pd.DataFrame(discrepancies)
if not disc_df.empty:
    print(disc_df.groupby(["unit", "type"]).size().to_string())

print("\n=== UNIT-LEVEL COMPARISON: REPORTED SUMMARY vs DISTRICT SHEET vs FORMULA-CORRECTED WHO WISN ===")
for unit, g in df.groupby("unit", sort=False):
    s_req = g["sum_req"].sum()
    d_req = g["sheet_req"].sum()
    r_req = g["recalc_req"].sum()
    s_act = g["sum_act24"].sum()
    d_act = g["sheet_act24"].sum()
    print(f"{unit:9s} | Sum_Req={s_req:6.2f} | Sheet_Req={d_req:6.2f} | True_Formula_Req={r_req:6.2f} (diff vs Sum={r_req-s_req:+6.2f}) | Sum_Act24={s_act:5.2f} | Sheet_Act24={d_act:5.2f} | True_Ratio(SheetAct/TrueReq)={d_act/r_req:.3f}")

print("\nGRAND TOTAL ACROSS ALL 9 UNITS IN PERAK:")
print(f"  Summary Reported Required : {df['sum_req'].sum():.2f}")
print(f"  District Sheet Required   : {df['sheet_req'].sum():.2f}")
print(f"  Formula-Corrected Required: {df['recalc_req'].sum():.2f}")
print(f"  Summary Reported Actual24 : {df['sum_act24'].sum():.2f}")
print(f"  District Sheet Actual24   : {df['sheet_act24'].sum():.2f}")
