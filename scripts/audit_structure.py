import os
import json
import openpyxl

DATA_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "data")
OUT_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "outputs")
os.makedirs(OUT_DIR, exist_ok=True)

files = sorted([f for f in os.listdir(DATA_DIR) if f.endswith(".xlsx")])

EXCEL_ERRORS = {"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!"}

inventory = {}

for fname in files:
    fpath = os.path.join(DATA_DIR, fname)
    wb_f = openpyxl.load_workbook(fpath, data_only=False)
    wb_v = openpyxl.load_workbook(fpath, data_only=True)
    
    file_info = {
        "sheets": [],
        "defined_names": list(wb_f.defined_names.keys()),
    }
    print(f"============================================================")
    print(f"FILE: {fname} (Sheets: {len(wb_f.sheetnames)})")
    print(f"Sheet names: {wb_f.sheetnames}")
    
    for sname in wb_f.sheetnames:
        ws_f = wb_f[sname]
        ws_v = wb_v[sname]
        
        non_empty_rows = 0
        formula_count = 0
        error_cells = []
        comments = []
        sample_rows = []
        
        max_r = ws_f.max_row or 0
        max_c = ws_f.max_column or 0
        
        for r in range(1, max_r + 1):
            row_has_data = False
            for c in range(1, max_c + 1):
                cf = ws_f.cell(r, c)
                cv = ws_v.cell(r, c)
                vf = cf.value
                vv = cv.value
                if vf is not None or vv is not None:
                    row_has_data = True
                if isinstance(vf, str) and vf.startswith("="):
                    formula_count += 1
                if isinstance(vv, str) and any(vv.startswith(err) for err in EXCEL_ERRORS):
                    error_cells.append((cf.coordinate, vf, vv))
                elif isinstance(vf, str) and any(err in vf for err in EXCEL_ERRORS):
                    error_cells.append((cf.coordinate, vf, vv))
                if cf.comment is not None:
                    comments.append((cf.coordinate, cf.comment.author, cf.comment.text))
            if row_has_data:
                non_empty_rows += 1
                if len(sample_rows) < 12:
                    vals = [ws_v.cell(r, c).value for c in range(1, min(max_c + 1, 16))]
                    # trim trailing Nones
                    while vals and vals[-1] is None:
                        vals.pop()
                    sample_rows.append((r, vals))
        
        sheet_info = {
            "name": sname,
            "state": ws_f.sheet_state,
            "max_row": max_r,
            "max_col": max_c,
            "non_empty_rows": non_empty_rows,
            "formula_count": formula_count,
            "merged_ranges_count": len(ws_f.merged_cells.ranges),
            "error_count": len(error_cells),
            "errors_sample": error_cells[:20],
            "comments": comments,
            "sample_rows": sample_rows,
        }
        file_info["sheets"].append(sheet_info)
        print(f"  [{sname}] state={ws_f.sheet_state} dim={max_r}x{max_c} non_empty_rows={non_empty_rows} formulas={formula_count} errors={len(error_cells)} comments={len(comments)}")
        if error_cells:
            print(f"    ERRORS (up to 5): {error_cells[:5]}")
        if comments:
            print(f"    COMMENTS (up to 3): {comments[:3]}")
        for r_idx, svals in sample_rows[:5]:
            print(f"    R{r_idx:03d}: {svals[:8]}")
            
    inventory[fname] = file_info

with open(os.path.join(OUT_DIR, "inventory.json"), "w") as f:
    json.dump(inventory, f, indent=2, default=str)

print("\nSaved full inventory to", os.path.join(OUT_DIR, "inventory.json"))
