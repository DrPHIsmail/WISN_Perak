import os
import re
import json
import openpyxl

REP_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "repaired_workbooks")
OUT_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "outputs")

WORKBOOK_CONFIG = {
    "CDC": {"file": "WISN CDC.xlsx", "district_sheets": ["LMS", "KTA", "MJG", "KK", "KRN", "KAMPAR", "BTG PDG", "MUA", "HUP", "PRK TGH", "HIP", "BGN DTH"]},
    "KPAS": {"file": "WISN KPAS.xlsx", "district_sheets": ["LMS ", "KINTA ", "MANJUNG ", "KUALA KANGSAR ", "KERIAN ", "KAMPAR ", "BATANG PADANG ", "MUALLIM ", "HULU PERAK ", "PERAK TENGAH ", "HILIR PERAK ", "BAGAN DATUK "]},
    "MCH": {"file": "WISN MCH.xlsx", "district_sheets": ["LMS", "KINTA", "MANJUNG", "KUALA KANGSAR", "KERIAN", "KAMPAR", "BTG PDG", "MUALLIM", "HULU PERAK", "PERAK TENGAH", "HILIR PERAK", "BAGAN DATUK"]},
    "NCDC": {"file": "WISN NCDC.xlsx", "district_sheets": ["PKD LMS", "PKD KINTA", "PKD MANJUNG", "PKD KUALA KANGSAR", "PKD KERIAN", "PKD KAMPAR", "PKD BATANG PADANG", "PKD MUALLIM", "PKD HULU PERAK", "PKD PERAK TENGAH", "PKD HILIR PERAK", "PKD BAGAN DATUK"]},
    "PKS": {"file": "WISN PKS.xlsx", "district_sheets": ["LMS", "Kinta", "Manjung", "K.Kangsar", "Kerian", "Kampar", "Batangpadang", "Muallim", "HuluPerak", "PerakTengah", "HilirPerak", "BaganDatuk"]},
    "PRIMER": {"file": "WISN PRIMER.xlsx", "district_sheets": ["PKD LARUT MATANG SELAMA", "PKD KINTA", "PKD MANJUNG", "PKD KUALA KANGSAR", "PKD KERIAN", "PKD KAMPAR", "PKD BATANG PADANG", "PKD MUALIM", "PKD HULU PERAK", "PKD PERAK TENGAH", "PKD HILIR PERAK", "PKD BAGAN DATUK"]},
    "TB_KUSTA": {"file": "WISN TB KUSTA.xlsx", "district_sheets": ["LMS", "Kinta1", "Manjung", "Kuala Kangsar", "Kerian", "Kampar", "Batang Padang", "Muallim", "Hulu Perak", "Perak Tengah", "HilirPerak", "Bagan Datuk"]},
    "UPKA": {"file": "WISN UPKA.xlsx", "district_sheets": ["LMS", "Kinta", "Manjung", "Kuala Kangsar", "Kerian", "Kampar", "Batang Padang", "Muallim", "Hulu Perak", "Perak Tengah", "Hilir Perak", "Bagan Datuk"]},
    "VEKTOR": {"file": "WISN VEKTOR.xlsx", "district_sheets": ["LMS", "Kinta", "Manjung.", "Kuala Kangsar", "Kerian", "Kampar", "Batang Padang", "Muallim", "Hulu Perak", "Perak Tengah", "Hilir Perak", "Bagan Datuk"]},
}

def normalize_pkd(name):
    s = re.sub(r"\s+", " ", str(name or "").upper().replace("\xa0", " ").replace(".", " ")).strip()
    s = re.sub(r"^(PKD|PEJABAT KESIHATAN DAERAH|PKS)\s+", "", s)
    m = {
        "LMS": "Larut, Matang dan Selama", "LARUT MATANG SELAMA": "Larut, Matang dan Selama", "LARUT, MATANG DAN SELAMA": "Larut, Matang dan Selama",
        "KTA": "Kinta", "KINTA": "Kinta", "KINTA1": "Kinta", "MJG": "Manjung", "MANJUNG": "Manjung",
        "KK": "Kuala Kangsar", "K KANGSAR": "Kuala Kangsar", "KUALA KANGSAR": "Kuala Kangsar",
        "KRN": "Kerian", "KERIAN": "Kerian", "KAMPAR": "Kampar",
        "BTG PDG": "Batang Padang", "BATANG PADANG": "Batang Padang", "BATANGPADANG": "Batang Padang",
        "MUA": "Muallim", "MUALIM": "Muallim", "MUALLIM": "Muallim",
        "HUP": "Hulu Perak", "HULU PERAK": "Hulu Perak", "HULUPERAK": "Hulu Perak",
        "PRK TGH": "Perak Tengah", "PERAK TGH": "Perak Tengah", "PERAK TENGAH": "Perak Tengah", "PERAKTENGAH": "Perak Tengah",
        "HIP": "Hilir Perak", "HILIR PERAK": "Hilir Perak", "HILIRPERAK": "Hilir Perak",
        "BGN DTH": "Bagan Datuk", "BGN DATUK": "Bagan Datuk", "BAGAN DATUK": "Bagan Datuk", "BAGANDATUK": "Bagan Datuk",
    }
    return m.get(s, s)

def eval_expr(val, awt_days=200.0, awt_hours=1600.0):
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if not s.startswith("="):
        try:
            return float(s)
        except Exception:
            return 0.0
    expr = s[1:].strip()
    expr = expr.replace("$K$8", str(awt_days)).replace("$L$8", str(awt_hours)).replace("$M$8", str(awt_hours))
    if re.match(r"^[\d\.\+\-\*\/\(\)\s]+$", expr):
        return float(eval(expr))
    return 0.0

def clean_label(txt):
    s = re.sub(r"\s+", " ", str(txt or "")).strip()
    s = re.sub(r"^\d+[\.\)\-\s]+", "", s).strip()
    return s

records = []
unit_cas_catalog = {}

for unit, cfg in WORKBOOK_CONFIG.items():
    wb = openpyxl.load_workbook(os.path.join(REP_DIR, cfg["file"]), data_only=False)
    is_kpas = (unit == "KPAS")
    act_col = 2 if is_kpas else 1
    rate_col = 4 if is_kpas else 3
    sw_col = 5 if is_kpas else 4
    wl_col = 6 if is_kpas else 5
    res_col = 7 if is_kpas else 6

    for idx_s, sname in enumerate(cfg["district_sheets"]):
        ws = wb[sname]
        pkd = normalize_pkd(sname)
        max_r = ws.max_row or 0
        hsa_hdr = cas_hdr = ias_hdr = req_r = act24_r = None
        for r in range(9, min(max_r + 1, 130)):
            ta = str(ws.cell(r, act_col).value or "").strip().lower()
            t1 = str(ws.cell(r, 1).value or "").strip().lower()
            comb = ta + " " + t1
            if "health service activities" in comb and hsa_hdr is None: hsa_hdr = r
            elif ta.startswith("category allowance") and cas_hdr is None: cas_hdr = r
            elif ta.startswith("individual allowance") and ias_hdr is None: ias_hdr = r
            elif "total number of doctors required" in comb and req_r is None: req_r = r
            elif "actual number of doctors by dec" in comb and act24_r is None: act24_r = r

        scenarios = {}
        hsa_items = []
        ias_items = []
        cas_items = []

        for awt_h, awt_d in [(1600, 200.0), (1624, 203.0), (1656, 207.0)]:
            hsa_sum = 0.0
            for r in range(hsa_hdr + 1, cas_hdr):
                aname = ws.cell(r, act_col).value
                f_res = str(ws.cell(r, res_col).value or "")
                if "SUM(" in f_res.upper() or str(aname or "").strip().lower() == "total":
                    break
                if aname is None and ws.cell(r, rate_col).value is None:
                    continue
                rate = eval_expr(ws.cell(r, rate_col).value, awt_d, awt_h)
                wl = eval_expr(ws.cell(r, wl_col).value, awt_d, awt_h)
                sw = rate * awt_h if rate else 0.0
                row_req = (wl / sw) if sw > 0 else 0.0
                hsa_sum += row_req
                if awt_h == 1600 and row_req > 0.0005:
                    hrs_req = row_req * 1600.0
                    hsa_items.append({
                        "a": clean_label(aname)[:85],
                        "v": round(wl, 1) if wl % 1 != 0 else int(round(wl)),
                        "h": round(hrs_req, 1),
                    })

            tcas = 0.0
            for r in range(cas_hdr + 1, ias_hdr):
                if "total cas" in str(ws.cell(r, rate_col).value or "").lower():
                    break
                aname = ws.cell(r, act_col).value
                if aname is not None and str(aname).strip() != "":
                    hrs = eval_expr(ws.cell(r, rate_col).value, awt_d, awt_h)
                    tcas += hrs / awt_h
                    if awt_h == 1600 and idx_s == 0 and hrs > 0:
                        cas_items.append({
                            "a": clean_label(aname)[:75],
                            "h": round(hrs, 1),
                        })
            caf = 1.0 / (1.0 - tcas)

            tias_hrs = 0.0
            for r in range(ias_hdr + 1, req_r):
                if "total ias" in str(ws.cell(r, sw_col).value or "").lower():
                    break
                aname = ws.cell(r, act_col).value
                if aname is not None and str(aname).strip() != "":
                    hrs = eval_expr(ws.cell(r, rate_col).value, awt_d, awt_h)
                    nst = eval_expr(ws.cell(r, sw_col).value, awt_d, awt_h)
                    tot_h = hrs * nst
                    tias_hrs += tot_h
                    if awt_h == 1600 and tot_h > 0.1:
                        ias_items.append({
                            "a": clean_label(aname)[:80],
                            "h": round(tot_h, 1),
                        })

            iaf = tias_hrs / awt_h
            req = (hsa_sum * caf) + iaf
            act24 = eval_expr(ws.cell(act24_r, res_col).value, awt_d, awt_h)
            scenarios[str(awt_h)] = {
                "hsa": round(hsa_sum, 4),
                "caf": round(caf, 4),
                "tcas": round(tcas * 100.0, 2),
                "iaf": round(iaf, 4),
                "ias_h": round(tias_hrs, 1),
                "req": round(req, 4),
                "gap": round(act24 - req, 4),
                "rat": round(act24 / req, 4) if req > 0 else 0.0,
            }

        if idx_s == 0:
            unit_cas_catalog[unit] = sorted(cas_items, key=lambda x: -x["h"])

        hsa_items.sort(key=lambda x: -x["h"])
        ias_items.sort(key=lambda x: -x["h"])
        act24_val = eval_expr(ws.cell(act24_r, res_col).value, 200.0, 1600.0)
        records.append({
            "u": unit,
            "d": pkd,
            "act": round(act24_val, 2),
            "s": scenarios,
            "hsa_top": hsa_items[:6],
            "hsa_n": len(hsa_items),
            "ias_top": ias_items[:5],
            "ias_n": len(ias_items),
        })

out_obj = {"cas_catalog": unit_cas_catalog, "records": records}
out_path = os.path.join(OUT_DIR, "presentation_data.json")
with open(out_path, "w") as f:
    json.dump(out_obj, f, separators=(",", ":"))

print(f"Extracted {len(records)} district-unit records. JSON size: {os.path.getsize(out_path)} bytes")
for awt_k in ["1600", "1624", "1656"]:
    tot_req = sum(r["s"][awt_k]["req"] for r in records)
    tot_act = sum(r["act"] for r in records)
    print(f"AWT {awt_k}: Req={tot_req:.2f}, Act={tot_act:.2f}, Gap={tot_act - tot_req:.2f}, Ratio={tot_act / tot_req:.4f}")
