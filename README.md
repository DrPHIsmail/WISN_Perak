# Perak PKD Medical Officer WHO WISN Workforce Assessment (2024–2025)

Comprehensive **World Health Organization Workload Indicators of Staffing Need (WHO WISN)** audit, formula-repaired workbook suite, **2024 vs. 2025 (`COMPILED PKD`) cross-validation & necessity-adjusted sensitivity modeling**, interactive executive presentation, and boardroom briefing playbook for **District Health Office (Pejabat Kesihatan Daerah, PKD) Medical Officers** across all **12 districts** and **program units** in **Perak State, Malaysia (Jabatan Kesihatan Negeri Perak)**.

---

## Executive Snapshot: The Three-Horizon Policy Corridor

Rather than relying on a single uncalibrated headcount figure, this repository establishes **Perak's Three-Horizon WHO WISN Workforce Reform Trajectory** under realistic Malaysian civil-service Available Working Time (`AWT = 1,600 – 1,656 hours/year`, incorporating `25 days` annual leave plus a weighted maternity-leave pool):

```mermaid
flowchart LR
  H1["HORIZON 1: 2024 Empirical Baseline<br/>(9 Units: 162.91 – 170.39 FTE)<br/>WISN Ratio 0.70–0.73 • -44.3 to -51.8 FTE<br/>48.6% absorbed by CAS/IAS overhead"] -->|"Streamline CAS/IAS &<br/>Eliminate Duplication<br/>(-33.86 FTE @ 1,600h)"| H2["HORIZON 2: 2025 Unshifted Ceiling (S1)<br/>(10 Units: 131.27 – 136.53 FTE)<br/>WISN Ratio 0.87–0.90 • -12.7 to -17.9 FTE<br/>Incl. PKS, KPAS & separated HIV/STD"]
  H2 -->|"Task-Shift Scale 1 (100%) &<br/>Co-Share Scale 2 (50%) with PPKP/PPP<br/>(-18.35 FTE, IF allied capacity exists)"| H3["HORIZON 3: 2025 Skill-Mix Target (S2)<br/>(10 Units: 113.73 – 118.18 FTE)<br/>WISN Ratio 1.00–1.04 vs 118.60 Existing<br/>Requires Major Inter-Unit Rebalancing"]
```

| Model Tier / Policy Scenario | Unit Scope | Required FTE (`1,600h`) | Required FTE (`1,656h`) | Existing FTE (Dec 2024) | Net Gap (`1,600h`) | WISN Ratio (`1,600h`) | Strategic Interpretation |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :--- |
| **1. 2024 Repaired Empirical Baseline** | **9 Units** (`108` cells) | **170.39** | **162.91** | 118.60 | **-51.79** | **0.70** | Current operational reality under existing workflows (`1.44x` standard load); `82.87 FTE` (`48.6%`) tied up in `CAS`/`IAS` governance duties. |
| **2. 2025 `COMPILED PKD` Unadjusted (`S1`)** | **10 Units** *(+`HIV/STD`, carry-over `PKS` & `KPAS`)* | **136.53** | **131.27** | 118.60 | **-17.93** | **0.87** | **Defensible KKM `ABM` Ceiling** before allied-cadre task-shifting; strips `33.86 FTE` of administrative bloat while preserving `r = 0.9933` district spatial concordance. |
| **3. 2025 `COMPILED PKD` Necessity-Adjusted (`S2`)** | **10 Units** *(Scale-1 `0%`, Scale-2 `50%`)* | **118.18** | **113.73** | 118.60 | **+0.42** | **1.00** | **Internal Skill-Mix Target**—feasible *only if* `PPKP`/`PPP` cadres have verified capacity to absorb `18.35 FTE` (`~29,400 hrs/yr`) and MOs rebalance toward `CDC` + `HIV/STD`. |
| **4. Matched 7-Unit Direct Comparison (`2024` vs. `2025 S1` / `S2`)** | **7 Matched Units** *(`CDC`, `NCDC`, `MCH`, `TB`, `UPKA`, `PRIMER`, `VEKTOR`)* | **130.14** *(2024)* → **90.49** *(`S1`)* → **73.11** *(`S2`)* | **124.16** *(2024)* → **87.43** *(`S1`)* → **70.64** *(`S2`)* | 88.30 | -41.84 → -2.19 → +15.19 | 0.68 → 0.98 → 1.21 | Core clinical/surveillance workload is virtually invariant (`68.70 FTE` in 2024 `HSA` vs. `67.58 FTE` in 2025 `S2 Standard Service`); reduction comes almost entirely from allowance reform. |

---

## Key Deliverables & Quick Navigation

### 1. Interactive Executive HTML Presentation (`7` Slides)
- **[`perak_mo_wisn_presentation.html`](perak_mo_wisn_presentation.html)** — Self-contained interactive 7-slide dashboard covering:
  1. *State Overview & Workload Anatomy* (live `AWT` toggle: `1,600h` / `1,624h` / `1,656h`)
  2. *State Requirement by Program Unit (`9` Core Units)*
  3. *District Requirements & PKD Cluster-Pooled Posts (`12` Districts — saving `35` warrant posts)*
  4. *Interactive `12 × 9` (`108`-Cell) Workload Pressure Heatmap*
  5. *Granular District & Unit Explorer* (all `108` unit-in-district profiles with top `HSA`/`IAS` drivers)
  6. *Strategic Priorities & Phased Implementation Roadmap*
  7. *2025 `COMPILED PKD` Cross-Validation & Necessity Sensitivity Explorer (`S1` / `S2` / `S3`)*
  > **How to View:** Download or clone the repository and open `perak_mo_wisn_presentation.html` directly in Chrome, Safari, or Edge (zero server or internet connection required after load).

### 2. Formal Task Force Reports & Boardroom Playbook (`docs/`)
- **[`docs/01_wisn_2024_critical_review_report.md`](docs/01_wisn_2024_critical_review_report.md)** — Forensic audit of all 9 2024 unit workbooks (`108` sheets), 90 formula/truncation repairs, flexible coordinator sharing governance ($\alpha_{\text{Primer}} + \alpha_{\text{UPKA}} = 1.0$), empirical `Muallim`/`Bagan Datuk` imputations, and 2024 baseline benchmarks.
- **[`docs/02_wisn_2024_vs_2025_cross_validation_report.md`](docs/02_wisn_2024_vs_2025_cross_validation_report.md)** — Full cross-validation and 4-axis sensitivity analysis comparing 2024 empirical baselines against the 2025 `COMPILED PKD` consensus & 2D Task/Cadre Necessity framework, including 7 pre-collection template safeguards.
- **[`docs/03_executive_briefing_playbook_pkn_ppka_who.md`](docs/03_executive_briefing_playbook_pkn_ppka_who.md)** — Boardroom presentation playbook tailored simultaneously for **Pengarah Kesihatan Negeri (PKN) Perak**, **Senior PPKAs across Perak**, and the **WHO Regional Director**, with a 15-minute slide-mapped spoken script, 6-question Q&A defense matrix, and 4 Chair resolutions.
- **[`docs/04_task_force_discussion_and_methodology_qa.md`](docs/04_task_force_discussion_and_methodology_qa.md)** — Complete chronological record of all methodological questions, governance rulings, and mathematical derivations from the Task Force review session.

### 3. Master Consolidated & Repaired Excel Workbooks (`repaired_workbooks/`)
- **[`repaired_workbooks/WISN_PERAK_MASTER_CONSOLIDATED.xlsx`](repaired_workbooks/WISN_PERAK_MASTER_CONSOLIDATED.xlsx)** — Master 2024 state/district/unit synthesis workbook (`11,163` live Excel formulas verified across the suite with `0` formula errors).
- **[`repaired_workbooks/WISN_2024_vs_2025_COMPILED_CROSSVAL_SENSITIVITY.xlsx`](repaired_workbooks/WISN_2024_vs_2025_COMPILED_CROSSVAL_SENSITIVITY.xlsx)** — 5-tab cross-validation & sensitivity workbook (`Executive_Comparison`, `Unit_CrossValidation`, `District_CrossValidation`, `Unit_x_PKD_120_Detail`, `Audit_Flags_2025_Template`).
- **9 Formula-Repaired 2024 Program Workbooks:** [`WISN CDC.xlsx`](repaired_workbooks/WISN%20CDC.xlsx), [`WISN KPAS.xlsx`](repaired_workbooks/WISN%20KPAS.xlsx), [`WISN MCH.xlsx`](repaired_workbooks/WISN%20MCH.xlsx), [`WISN NCDC.xlsx`](repaired_workbooks/WISN%20NCDC.xlsx), [`WISN PKS.xlsx`](repaired_workbooks/WISN%20PKS.xlsx), [`WISN PRIMER.xlsx`](repaired_workbooks/WISN%20PRIMER.xlsx), [`WISN TB KUSTA.xlsx`](repaired_workbooks/WISN%20TB%20KUSTA.xlsx), [`WISN UPKA.xlsx`](repaired_workbooks/WISN%20UPKA.xlsx), and [`WISN VEKTOR.xlsx`](repaired_workbooks/WISN%20VEKTOR.xlsx).

---

## Diagnostic Visualizations (`outputs/charts/`)

### 2024 Empirical Baseline & Structural Workload Anatomy
![Figure 1: Statewide Medical Officer Requirement by Unit](outputs/charts/fig1_reported_vs_corrected_by_unit.png)

![Figure 2: 12 Districts × 9 Units WISN Ratio Heatmap](outputs/charts/fig2_wisn_ratio_heatmap.png)

![Figure 3: Workload Component Anatomy (HSA vs CAF vs IAF)](outputs/charts/fig3_workload_decomposition.png)

![Figure 4: District Staffing Gap & AWT Sensitivity Corridor](outputs/charts/fig4_district_total_gap_and_awt_sensitivity.png)

### 2024 Empirical Baseline vs. 2025 `COMPILED PKD` Cross-Validation & Sensitivity
![Figure 5: 2024 Baseline vs 2025 COMPILED PKD Sensitivity by Unit](outputs/charts/fig5_crossval_2024_vs_2025_by_unit.png)

![Figure 6: District Spatial Concordance (r = 0.993) & Statewide Waterfall](outputs/charts/fig6_crossval_district_concordance_and_waterfall.png)

---

## Repository Structure

```text
WISN_Perak/
├── README.md                                              # Project overview, key tables, visual gallery & navigation
├── perak_mo_wisn_presentation.html                        # Self-contained 7-slide interactive HTML executive presentation
├── perak_mo_wisn_critical_review.ipynb                    # Reproducible 13-cell Jupyter notebook (2024 audit + 2025 cross-val)
├── docs/
│   ├── 01_wisn_2024_critical_review_report.md             # Forensic audit & 2024 empirical WISN technical report
│   ├── 02_wisn_2024_vs_2025_cross_validation_report.md    # 2024 vs. 2025 COMPILED PKD cross-validation & sensitivity report
│   ├── 03_executive_briefing_playbook_pkn_ppka_who.md     # Boardroom script & Q&A playbook (PKN Perak, PPKAs & WHO RD)
│   └── 04_task_force_discussion_and_methodology_qa.md     # Full chronological Task Force discussion & methodology Q&A log
├── repaired_workbooks/
│   ├── WISN_PERAK_MASTER_CONSOLIDATED.xlsx                # Consolidated 2024 master workbook (State, 12 PKDs, 108 cells)
│   ├── WISN_2024_vs_2025_COMPILED_CROSSVAL_SENSITIVITY.xlsx # 5-tab 2024 vs. 2025 cross-validation & sensitivity workbook
│   └── WISN [CDC|KPAS|MCH|NCDC|PKS|PRIMER|TB KUSTA|UPKA|VEKTOR].xlsx
├── data/
│   ├── COMPILED_PKD.xlsx                                  # Unmodified exported 2025 consensus schedule & necessity matrix
│   └── WISN [CDC|KPAS|MCH|NCDC|PKS|PRIMER|TB KUSTA|UPKA|VEKTOR].xlsx # Unmodified exported 2024 source workbooks
├── outputs/
│   ├── charts/                                            # High-resolution PNG figures (fig1 through fig6)
│   ├── final_repaired_benchmarks.csv                      # Clean 108-cell 2024 repaired dataset across AWT baselines
│   ├── master_108_wisn.csv                                # Raw vs. formula-audited 108-cell comparison table
│   ├── synthesized_3tier_wisn.csv                         # 3-tier forensic progression dataset (Reported → Formula → Cleaned)
│   ├── compiled_pkd_sensitivity_all.csv                   # Full 2025 sensitivity grid (Units × 12 PKDs × AWT × S1..S4)
│   ├── crossval_unit_summary.csv                          # Unit-level 2024 vs. 2025 cross-validation summary
│   ├── crossval_district_summary.csv                      # District-level 2024 vs. 2025 concordance & gap summary
│   ├── discrepancies.json                                 # Machine-readable log of all 90 original spreadsheet formula defects
│   └── repair_audit_log.json                              # Cell-level audit log of workbook repairs & imputations
└── scripts/
    ├── inspect_all_workbooks.py                           # Workbook inventory & sheet schema scanner
    ├── audit_structure.py                                 # Formula & cross-sheet reference structural auditor
    ├── inspect_deep_sheets.py                             # Hidden reference sheet & dengue e-Notifikasi extractor
    ├── comprehensive_wisn_engine.py                       # First-principles WHO WISN recalculation engine (108 sheets)
    ├── audit_duplicates_outliers_and_benchmarks.py        # Duplicate vector, outlier & inter-unit overlap detector
    ├── deep_anomalies_and_crossunit.py                    # Cross-unit gunasama MO & coordinator overlap analyzer
    ├── synthesize_and_visualize.py                        # 3-tier synthesis & diagnostic visualization generator
    ├── build_repaired_workbooks.py                        # Non-destructive openpyxl formula repair & imputation builder
    ├── verify_and_build_master_consolidated.py            # 11,163-formula verifier & master consolidated workbook builder
    ├── extract_presentation_data.py                       # Interactive HTML presentation JSON payload builder
    ├── audit_compiled_pkd.py                              # 2025 COMPILED PKD structural & necessity-matrix parser
    ├── run_compiled_crossval_sensitivity.py               # 2024-to-2025 empirical volume mapper & sensitivity engine
    └── build_crossval_deliverables.py                     # 2024-vs-2025 Excel workbook & fig5/fig6 chart generator
```

---

## Reproducing the Analysis Pipeline

All scripts run deterministically with Python `3.11+` (`pandas`, `numpy`, `openpyxl`, `matplotlib`; runnable directly via [`uv`](https://docs.astral.sh/uv/)):

```bash
# 1. Re-run the 2024 workbook repairs & 11,163-formula verification suite
uv run --with pandas --with numpy --with openpyxl --with matplotlib python scripts/build_repaired_workbooks.py
uv run --with pandas --with numpy --with openpyxl --with matplotlib python scripts/verify_and_build_master_consolidated.py

# 2. Re-run the 2025 COMPILED PKD audit, cross-validation & sensitivity deliverables
uv run --with pandas --with numpy --with openpyxl --with matplotlib python scripts/audit_compiled_pkd.py
uv run --with pandas --with numpy --with openpyxl --with matplotlib python scripts/run_compiled_crossval_sensitivity.py
uv run --with pandas --with numpy --with openpyxl --with matplotlib python scripts/build_crossval_deliverables.py
```
