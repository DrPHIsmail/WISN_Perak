import os
import openpyxl

DATA_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "data")
OUT_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "outputs")

files = sorted([f for f in os.listdir(DATA_DIR) if f.endswith(".xlsx")])

def dump_sheet(ws_f, ws_v, max_rows=120, max_cols=16):
    lines = []
    mr = min(ws_f.max_row or 0, max_rows)
    mc = min(ws_f.max_column or 0, max_cols)
    for r in range(1, mr + 1):
        vals = [ws_v.cell(r, c).value for c in range(1, mc + 1)]
        forms = [ws_f.cell(r, c).value for c in range(1, mc + 1)]
        while vals and vals[-1] is None:
            vals.pop()
        while forms and forms[-1] is None:
            forms.pop()
        if vals or forms:
            lines.append(f"  R{r:03d} VAL : {vals}")
            if any(isinstance(x, str) and x.startswith("=") for x in forms if x is not None):
                lines.append(f"  R{r:03d} FORM: {forms}")
    return "\n".join(lines)

report_chunks = []

for fname in files:
    fpath = os.path.join(DATA_DIR, fname)
    wb_f = openpyxl.load_workbook(fpath, data_only=False)
    wb_v = openpyxl.load_workbook(fpath, data_only=True)
    
    chunk = [f"\n{'='*80}\nWORKBOOK: {fname}\nSheets: {wb_f.sheetnames}\n{'='*80}"]
    
    # Print all comments in workbook
    all_comments = []
    for s in wb_f.sheetnames:
        ws = wb_f[s]
        for r in range(1, (ws.max_row or 0) + 1):
            for c in range(1, (ws.max_column or 0) + 1):
                cell = ws.cell(r, c)
                if cell.comment:
                    all_comments.append((s, cell.coordinate, cell.comment.author, cell.comment.text.strip()))
    if all_comments:
        chunk.append(f"COMMENTS ({len(all_comments)}):")
        for cmt in all_comments:
            chunk.append(f"  {cmt}")

    # Identify special/summary tabs vs district tabs
    for idx, s in enumerate(wb_f.sheetnames):
        s_low = s.strip().lower()
        is_special = any(k in s_low for k in [
            "summary", "sheet", "master", "perjawatan", "sekolah", "klasifikasi",
            "cadangan", "template", "hr", "mala", "filariasis", "jetyphus", "staffcat", "denggi", "vektor", "kk ("
        ])
        # Also dump first 2 district tabs per workbook, and first 15 rows of Definisi
        if "definisi" in s_low:
            chunk.append(f"\n--- SHEET: {s} (state={wb_f[s].sheet_state}) [Definisi preview] ---")
            chunk.append(dump_sheet(wb_f[s], wb_v[s], max_rows=30, max_cols=10))
        elif is_special:
            # For KK (15)..(25), only dump KK (14), KK (15), KK (16)
            if s.strip().startswith("KK (") and s.strip() not in ("KK (14)", "KK (15)", "KK (16)"):
                continue
            chunk.append(f"\n--- SHEET: {s} (state={wb_f[s].sheet_state}) ---")
            chunk.append(dump_sheet(wb_f[s], wb_v[s], max_rows=120, max_cols=16))
        else:
            # District sheet: dump first one completely and header of others
            # Check if we already dumped a full district sheet for this workbook
            if not any("[FULL DISTRICT SAMPLE]" in c for c in chunk):
                chunk.append(f"\n--- SHEET: {s} (state={wb_f[s].sheet_state}) [FULL DISTRICT SAMPLE] ---")
                chunk.append(dump_sheet(wb_f[s], wb_v[s], max_rows=130, max_cols=18))
                
    report_chunks.append("\n".join(chunk))

out_path = os.path.join(OUT_DIR, "workbook_dump.txt")
with open(out_path, "w") as f:
    f.write("\n".join(report_chunks))

print(f"Wrote {out_path}, size={os.path.getsize(out_path)} bytes, lines={sum(c.count(chr(10)) for c in report_chunks)}")
