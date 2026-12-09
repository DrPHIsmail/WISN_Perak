import os
import re
import json
import openpyxl

REP_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "repaired_workbooks")
DATA_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "data")
OUT_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "outputs")

wb = openpyxl.load_workbook(os.path.join(DATA_DIR, "COMPILED_PKD.xlsx"), data_only=True)
wb_f = openpyxl.load_workbook(os.path.join(DATA_DIR, "COMPILED_PKD.xlsx"), data_only=False)

def parse_hours(val):
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return float(val)
    m = re.search(r"(\d+(?:\.\d+)?)", str(val))
    return float(m.group(1)) if m else None

def parse_nec(val):
    if val is None:
        return None
    try:
        v = int(round(float(str(val).strip())))
        return v if v in (1, 2, 3) else None
    except Exception:
        return None

# Parse all 8 unit tabs of COMPILED_PKD.xlsx into a uniform catalog
parsed_compiled = {}

# 1. CDC & Survelan (rows 4..41)
ws = wb["CDC & Survelan"]
wsf = wb_f["CDC & Survelan"]
items = []
for r in range(4, 42):
    atype = str(ws.cell(r, 2).value or "").strip()
    desc = str(ws.cell(r, 4).value or "").strip()
    if not atype or not desc:
        continue
    items.append({
        "row": r,
        "type": atype,
        "sub": str(ws.cell(r, 3).value or "").strip(),
        "desc": re.sub(r"\s+", " ", desc),
        "indicator": str(ws.cell(r, 9).value or "").strip(),
        "freq": str(ws.cell(r, 8).value or ("Yearly" if "Support" in atype else "")).strip(),
        "t_nec": parse_nec(ws.cell(r, 5).value),
        "c_nec": parse_nec(ws.cell(r, 6).value),
        "std_hrs": parse_hours(ws.cell(r, 10).value),
        "annual_hrs_if_cas": parse_hours(ws.cell(r, 11).value) if "Support" in atype else None,
        "dummy_n": ws.cell(r, 13).value,
        "dummy_ann": ws.cell(r, 14).value,
        "formula_ann": wsf.cell(r, 14).value,
    })
parsed_compiled["CDC"] = items

# 2. NCDC (rows 6..23)
ws = wb["NCDC"]
items = []
for r in range(6, 24):
    atype = str(ws.cell(r, 2).value or "").strip()
    desc = str(ws.cell(r, 4).value or "").strip()
    if not atype or not desc:
        continue
    k_raw = str(ws.cell(r, 11).value or "").strip()
    freq = str(ws.cell(r, 10).value or "").strip()
    if not freq:
        if "/week" in k_raw.lower(): freq = "Weekly"
        elif "/month" in k_raw.lower(): freq = "Monthly"
        else: freq = "Yearly"
    items.append({
        "row": r,
        "type": atype,
        "sub": str(ws.cell(r, 3).value or "").strip(),
        "desc": re.sub(r"\s+", " ", desc),
        "indicator": re.sub(r"\s+", " ", str(ws.cell(r, 5).value or "").strip()),
        "freq": freq,
        "t_nec": parse_nec(ws.cell(r, 7).value),
        "c_nec": parse_nec(ws.cell(r, 8).value),
        "std_hrs": parse_hours(k_raw),
        "raw_std": k_raw,
        "dummy_n": ws.cell(r, 12).value,
    })
parsed_compiled["NCDC"] = items

# 3. MCH (rows 5..24)
ws = wb["MCH"]
items = []
for r in range(5, 25):
    atype = str(ws.cell(r, 2).value or "").strip()
    desc = str(ws.cell(r, 4).value or "").strip()
    if not atype or not desc:
        continue
    items.append({
        "row": r,
        "type": atype,
        "sub": str(ws.cell(r, 3).value or "").strip(),
        "desc": re.sub(r"\s+", " ", desc),
        "indicator": re.sub(r"\s+", " ", str(ws.cell(r, 5).value or "").strip()),
        "freq": str(ws.cell(r, 9).value or "").strip(),
        "t_nec": parse_nec(ws.cell(r, 6).value),
        "c_nec": parse_nec(ws.cell(r, 7).value),
        "std_hrs": parse_hours(ws.cell(r, 10).value),
        "dummy_n": ws.cell(r, 11).value,
    })
parsed_compiled["MCH"] = items

# 4. TBLeprosy (rows 6..31)
ws = wb["TBLeprosy"]
items = []
for r in range(6, 32):
    atype = str(ws.cell(r, 2).value or "").strip()
    desc = str(ws.cell(r, 4).value or "").strip()
    if not atype or not desc:
        continue
    items.append({
        "row": r,
        "type": atype,
        "sub": str(ws.cell(r, 3).value or "").strip(),
        "desc": re.sub(r"\s+", " ", desc),
        "indicator": re.sub(r"\s+", " ", str(ws.cell(r, 5).value or "").strip()),
        "freq": str(ws.cell(r, 9).value or "").strip(),
        "t_nec": parse_nec(ws.cell(r, 6).value),
        "c_nec": parse_nec(ws.cell(r, 7).value),
        "std_hrs": parse_hours(ws.cell(r, 10).value),
        "dummy_n": ws.cell(r, 11).value,
    })
parsed_compiled["TB_KUSTA"] = items

# 5. UPKA (rows 3..37)
ws = wb["UPKA"]
items = []
for r in range(3, 38):
    atype = str(ws.cell(r, 2).value or "").strip()
    desc = str(ws.cell(r, 4).value or "").strip()
    if not atype or not desc:
        continue
    items.append({
        "row": r,
        "type": atype,
        "sub": str(ws.cell(r, 3).value or "").strip(),
        "desc": re.sub(r"\s+", " ", desc),
        "indicator": re.sub(r"\s+", " ", str(ws.cell(r, 5).value or "").strip()),
        "freq": str(ws.cell(r, 9).value or "").strip(),
        "t_nec": parse_nec(ws.cell(r, 6).value),
        "c_nec": parse_nec(ws.cell(r, 7).value),
        "std_hrs": parse_hours(ws.cell(r, 10).value),
        "dummy_n": ws.cell(r, 11).value,
        "remarks": str(ws.cell(r, 13).value or "").strip(),
    })
parsed_compiled["UPKA"] = items

# 6. Primer (rows 4..45)
ws = wb["Primer"]
items = []
last_sub = ""
for r in range(4, 46):
    atype = str(ws.cell(r, 2).value or "").strip()
    desc = str(ws.cell(r, 5).value or "").strip()
    sub = str(ws.cell(r, 3).value or "").strip()
    if sub: last_sub = sub
    if not atype or not desc:
        continue
    items.append({
        "row": r,
        "type": atype,
        "sub": last_sub,
        "desc": re.sub(r"\s+", " ", desc),
        "indicator": re.sub(r"\s+", " ", str(ws.cell(r, 6).value or "").strip()),
        "freq": str(ws.cell(r, 7).value or "").strip(),
        "t_nec": parse_nec(ws.cell(r, 8).value),
        "c_nec": parse_nec(ws.cell(r, 9).value),
        "std_hrs": parse_hours(ws.cell(r, 11).value),
        "dummy_n": ws.cell(r, 12).value,
    })
parsed_compiled["PRIMER"] = items

# 7. HIVSTD (rows 4..56)
ws = wb["HIVSTD"]
items = []
last_sub = ""
for r in range(4, 57):
    atype = str(ws.cell(r, 1).value or "").strip()
    desc = str(ws.cell(r, 4).value or "").strip()
    sub = str(ws.cell(r, 2).value or ws.cell(r, 3).value or "").strip()
    if sub: last_sub = sub
    if not atype or not desc:
        continue
    items.append({
        "row": r,
        "type": atype,
        "sub": last_sub,
        "desc": re.sub(r"\s+", " ", desc),
        "indicator": re.sub(r"\s+", " ", str(ws.cell(r, 5).value or "").strip()),
        "freq_f": str(ws.cell(r, 6).value or "").strip(),
        "freq": str(ws.cell(r, 10).value or "").strip(),
        "t_nec": parse_nec(ws.cell(r, 7).value),
        "c_nec": parse_nec(ws.cell(r, 8).value),
        "std_hrs": parse_hours(ws.cell(r, 11).value),
        "dummy_n": ws.cell(r, 12).value,
    })
parsed_compiled["HIVSTD"] = items

# 8. Vector (rows 4..58)
ws = wb["Vector"]
items = []
last_sub = ""
for r in range(4, 59):
    atype = str(ws.cell(r, 2).value or "").strip()
    desc = str(ws.cell(r, 5).value or "").strip()
    sub = str(ws.cell(r, 3).value or ws.cell(r, 4).value or "").strip()
    if sub: last_sub = sub
    if not atype or not desc:
        continue
    items.append({
        "row": r,
        "type": atype,
        "sub": last_sub,
        "desc": re.sub(r"\s+", " ", desc),
        "indicator": re.sub(r"\s+", " ", str(ws.cell(r, 6).value or "").strip()),
        "freq": str(ws.cell(r, 10).value or "").strip(),
        "t_nec": parse_nec(ws.cell(r, 7).value),
        "c_nec": parse_nec(ws.cell(r, 8).value),
        "std_hrs": parse_hours(ws.cell(r, 11).value),
        "dummy_n": ws.cell(r, 12).value,
    })
parsed_compiled["VEKTOR"] = items

with open(os.path.join(OUT_DIR, "compiled_pkd_parsed.json"), "w") as f:
    json.dump(parsed_compiled, f, indent=2)

print("=== COMPILED PKD SUMMARY BY UNIT ===")
for u, items in parsed_compiled.items():
    std_cnt = sum(1 for x in items if "standard" in x["type"].lower())
    sup_cnt = sum(1 for x in items if "support" in x["type"].lower())
    nec_dist = {}
    for x in items:
        k = f"({x['t_nec']},{x['c_nec']})"
        nec_dist[k] = nec_dist.get(k, 0) + 1
    print(f"{u:10s}: total={len(items):2d} (Standard={std_cnt:2d}, Support={sup_cnt:2d}) | Nec(Task,Cadre)={nec_dist}")

# Now inspect ALL 2024 empirical HSA rows across all 12 PKDs from our repaired workbooks!
WORKBOOK_CONFIG = {
    "CDC": ("WISN CDC.xlsx", "KTA"),
    "NCDC": ("WISN NCDC.xlsx", "PKD KINTA"),
    "MCH": ("WISN MCH.xlsx", "KINTA"),
    "TB_KUSTA": ("WISN TB KUSTA.xlsx", "Kinta1"),
    "UPKA": ("WISN UPKA.xlsx", "Kinta"),
    "PRIMER": ("WISN PRIMER.xlsx", "PKD KINTA"),
    "VEKTOR": ("WISN VEKTOR.xlsx", "Kinta"),
}

print("\n=== ALL 2024 HSA & IAS ROWS ON KINTA FOR EACH MATCHED UNIT ===")
for u, (fn, sh) in WORKBOOK_CONFIG.items():
    wb24 = openpyxl.load_workbook(os.path.join(REP_DIR, fn), data_only=False)
    ws24 = wb24[sh]
    print(f"\n--- 2024 {u} ({sh}) ---")
    for r in range(11, min(ws24.max_row + 1, 75)):
        a = ws24.cell(r, 1).value
        c = ws24.cell(r, 3).value
        d = ws24.cell(r, 4).value
        e = ws24.cell(r, 5).value
        if a is not None:
            print(f"  R{r:02d}: A={str(a).strip()[:72]!r} | C={c!r} | D={d!r} | E={e!r}")
