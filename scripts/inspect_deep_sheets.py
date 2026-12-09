import os
import json
import openpyxl

DATA_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "data")
OUT_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "outputs")

# Inspect remaining sheets we haven't seen in full:
# 1. WISN TB KUSTA.xlsx: Kuala Kangsar, Muallim, Batang Padang, Bagan Datuk, Kinta1, LMS, Manjung
# 2. WISN PRIMER.xlsx: PKD KUALA KANGSAR, PKD HILIR PERAK, KK (14), KK (15), Sheet2
# 3. WISN VEKTOR.xlsx: Kinta, Manjung., Manjung, HR&$, MALA WISN, StaffCatMO, denggi_Chik, WISN MO VEKTOR PKD
# 4. WISN KPAS.xlsx: MASTER SHEET, Template WISN KPAS, KINTA 
# 5. WISN NCDC.xlsx: PKD PERAK TENGAH, PKD MUALLIM
# 6. WISN UPKA.xlsx: Perak Tengah

targets = [
    ("WISN TB KUSTA.xlsx", ["Kuala Kangsar", "Muallim", "Batang Padang", "Bagan Datuk", "Kinta1", "LMS", "Manjung"]),
    ("WISN PRIMER.xlsx", ["PKD KUALA KANGSAR", "PKD HILIR PERAK", " KK (15)", "Sheet2"]),
    ("WISN VEKTOR.xlsx", ["Kinta", "Manjung.", "Manjung", "WISN MO VEKTOR PKD", "StaffCatMO", "denggi_Chik", "HR&$", "MALA WISN"]),
    ("WISN KPAS.xlsx", ["MASTER SHEET", "Template WISN KPAS", "KINTA "]),
    ("WISN NCDC.xlsx", ["PKD PERAK TENGAH", "PKD MUALLIM"]),
    ("WISN UPKA.xlsx", ["Perak Tengah"]),
]

out_lines = []
for fname, sheets in targets:
    wb_f = openpyxl.load_workbook(os.path.join(DATA_DIR, fname), data_only=False)
    wb_v = openpyxl.load_workbook(os.path.join(DATA_DIR, fname), data_only=True)
    out_lines.append(f"\n{'='*80}\nFILE: {fname}\n{'='*80}")
    for s in sheets:
        ws_f, ws_v = wb_f[s], wb_v[s]
        out_lines.append(f"\n--- SHEET: [{s}] state={ws_f.sheet_state} ---")
        for r in range(1, min((ws_f.max_row or 0) + 1, 115)):
            vals = [ws_v.cell(r, c).value for c in range(1, min((ws_f.max_column or 0) + 1, 15))]
            forms = [ws_f.cell(r, c).value for c in range(1, min((ws_f.max_column or 0) + 1, 15))]
            while vals and vals[-1] is None: vals.pop()
            while forms and forms[-1] is None: forms.pop()
            if vals or forms:
                out_lines.append(f"  R{r:03d} V: {vals}")
                if any(isinstance(x, str) and x.startswith("=") for x in forms if x is not None):
                    out_lines.append(f"  R{r:03d} F: {forms}")

p = os.path.join(OUT_DIR, "deep_sheets_dump.txt")
with open(p, "w") as f:
    f.write("\n".join(out_lines))
print("Wrote", p, "lines:", len(out_lines))
