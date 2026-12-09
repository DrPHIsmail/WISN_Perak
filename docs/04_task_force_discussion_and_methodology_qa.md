# Perak PKD Medical Officer WHO WISN Task Force — Complete Discussion & Methodological Q&A Record

This document preserves the full chronological technical discussion, governance decisions, mathematical derivations, and executive briefings from the **Perak State Health Department (JKN Perak) District Health Office (PKD) Medical Officer WHO WISN Review (2024–2025)**.

---

## Session 1 — Forensic Audit of 2024 Perak PKD MO WISN Workbooks (9 Units × 12 Districts)

### Prompt / Policy Question
> You are the expert task force for WISN. I need you to critically review all dataset in this folder:
> https://drive.google.com/drive/folders/11djlk1R0AZ3X6wB_LV6UGdPpgQyT1OhY?usp=sharing
>
> Proceed with details analysis fro WISN from this dataset

### WISN Task Force Response

The full forensic WHO WISN review across all 9 workbooks (108 district-unit sheets across all 12 Perak PKDs) is complete and compiled in **[wisn_critical_review_report.md](./01_wisn_2024_critical_review_report.md)**.

All downloaded datasets, audit scripts, extracted CSVs ([master_108_wisn.csv](../outputs/master_108_wisn.csv), [synthesized_3tier_wisn.csv](../outputs/synthesized_3tier_wisn.csv), [discrepancies.json](../outputs/discrepancies.json)), charts, and an interactive analysis notebook ([perak_mo_wisn_critical_review.ipynb](../perak_mo_wisn_critical_review.ipynb)) have been saved under `WISN_Perak`—I recommend setting that subdirectory as your active workspace.

### Key Decisions & Next Steps Requiring Your Input
1. **Generate Formula-Repaired `.xlsx` Workbooks?** Would you like me to generate corrected local `.xlsx` versions of the workbooks patching all 90 Excel formula, truncated `SUM()`, `#DIV/0!`, and cross-sheet link defects (without altering your original Google Drive files unless requested)?
2. **Governance Rule for Duplicated `PRIMER` vs. `UPKA` Coordinator Tasks:** Which unit should officially hold the 10 duplicated district-level coordinator roles (*RMK development, Pelan Induk, IPTA students, MO placement/relief, MO staffing reten, Disciplinary Board, MEET, SISPAA*), or should each PKD assign each role to strictly one unit via a single master checklist?
3. **AWT & Enrolment Policy Baseline for BSM/KKM Submission:** Do you want the final state submission anchored on the current `1,696 hours/year` AWT (`20 days` annual leave, `0 days` maternity leave) or recalibrated to Malaysia civil-service norms (`25 days` annual leave + weighted maternity pool $\rightarrow$ `1,600–1,656 hours/year`), and should `WISN PKS` use 100% target school cohort enrolment rather than 2024 constrained exam counts?
4. **Re-Verification of Flagged Source Data:** Can PKD Bagan Datuk / PKD Muallim re-supply their true 2024 `CDC` e-Notifikasi statistics (to replace the identical 24/24 copy-pasted dataset), and should all 12 PKDs harmonize `VEKTOR` Row 13 to total e-Notifikasi alerts?

---

## Session 2 — Governance Rulings: Flexible Coordinator Task-Sharing, Civil-Service AWT (1,600–1,656h), Imputation & Local Workbook Repair

### Prompt / Policy Question
> 1. Yes produce local file without altering the original google drive files
> 2. The duplicated district level coordinator task is flexible across district. Some district shared the coordinator task (as an expert how should we address this?
> 3. use 25 days annual leave + weighted maternity pool → 1,600–1,656 hours/year. Use 2024 constrained exam counts
> 4. This is not possible for both PKD Bagan Datuk and Muallim. But they are the same district with similar population served. You might want to impute for any missing/inconsistency identified. Yes for '2 PKDs harmonize VEKTOR Row 13 to total e-Notifikasi alerts'

### WISN Task Force Response

All requested repairs, harmonizations, imputations, and policy recalculations (`AWT = 1,600–1,656 hours/year` and `2024` constrained `PKS` exam counts) are complete. Your original Google Drive files were **not modified**.

The updated final report is ready in [wisn_critical_review_report.md](./01_wisn_2024_critical_review_report.md).

---

### Expert Governance Answer: How to Handle Flexible & Co-Shared District Coordinator Tasks (`PRIMER` vs. `UPKA`)

In WHO WISN, when a district-level Individual Allowance Standard (`IAS`) portfolio can sit in Unit A, Unit B, or be co-shared across both depending on the Pegawai Kesihatan Daerah's local delegation, the standard solution is **Conservation of a Single District Portfolio Time Budget ($H_t$) via Explicit Allocation Weights ($\alpha$)** rather than hard-assigning the task statewide to one unit:

1. **Standardize One District Annual Time Budget ($H_t$) per Portfolio:** Define one state-approved annual hour allowance per district for each shared coordinator role (`MEET 36h`, `RMK 24h`, `Pelan Induk 4h`, `IPTA 16h`, `MO Placement 20h`, `MO Relief 16h`, `Dev Monitoring 20h`, `MO Reten JKN 60h`, `Tatatertib 80h` — `276h/yr` total across all 9 portfolios).
2. **Apply District-Level Allocation Weights ($\alpha_{\text{Primer},d,t} + \alpha_{\text{UPKA},d,t} \le 1.0$):**
   $$
   \text{IAF}_{u,d,t} = \frac{\alpha_{u,d,t} \cdot H_t}{\text{AWT}}
   $$
   - Single-owner district (`PRIMER` only or `UPKA` only): $\alpha = 1.0 / 0.0$ (or $0.0 / 1.0$).
   - Co-shared district (where both units actively manage the portfolio): $\alpha_P = 0.5, \alpha_U = 0.5$ by default (or any signed PKD split such as `0.7 / 0.3` summing to `1.0`). This preserves district flexibility while guaranteeing zero inter-unit double-counting (`100%` rather than `200%` of the district task is funded).
3. **Separate Secretariat Governance from Clinical Investigation (`SISPAA`):** Keep district portal administration, triage, and tracking in `UPKA` (`HSA Row 14`, `8h/complaint`), while retaining a distinct `60h/yr` (`5h/month`) `IAS` allowance inside clinical units (`PRIMER` / `MCH`) strictly for assigned *Pegawai Penyiasat* clinical root-cause investigations.

---

### Local Repaired Deliverables (`11,163` Live Formulas Verified, `0` Errors)

- **Master Consolidated Workbook (4 Tabs — Executive Summary, $12 \times 9$ Matrix, Editable `Shared_Coordinator_Governance` Split Table, and `346`-Row Cell Audit & Imputation Log):**
  - [WISN_PERAK_MASTER_CONSOLIDATED.xlsx](../repaired_workbooks/WISN_PERAK_MASTER_CONSOLIDATED.xlsx)
- **9 Formula-Repaired, Harmonized & Imputed Unit Workbooks (`AWT = 1,600h` live default; change cell `M8` / `E10` to `1656` to toggle the upper-AWT bound dynamically):**
  - [WISN CDC.xlsx](../repaired_workbooks/WISN%20CDC.xlsx) | [WISN KPAS.xlsx](../repaired_workbooks/WISN%20KPAS.xlsx) | [WISN MCH.xlsx](../repaired_workbooks/WISN%20MCH.xlsx) | [WISN NCDC.xlsx](../repaired_workbooks/WISN%20NCDC.xlsx) | [WISN PKS.xlsx](../repaired_workbooks/WISN%20PKS.xlsx) | [WISN PRIMER.xlsx](../repaired_workbooks/WISN%20PRIMER.xlsx) | [WISN TB KUSTA.xlsx](../repaired_workbooks/WISN%20TB%20KUSTA.xlsx) | [WISN UPKA.xlsx](../repaired_workbooks/WISN%20UPKA.xlsx) | [WISN VEKTOR.xlsx](../repaired_workbooks/WISN%20VEKTOR.xlsx)
- **Reproducible Analysis Notebook:**
  - [perak_mo_wisn_critical_review.ipynb](../perak_mo_wisn_critical_review.ipynb)

### Key Open Operational Actions for JKN Perak
1. **Adjust Any Non-50/50 Co-Shared Splits:** In [WISN_PERAK_MASTER_CONSOLIDATED.xlsx](../repaired_workbooks/WISN_PERAK_MASTER_CONSOLIDATED.xlsx) (`Shared_Coordinator_Governance` tab), any PKD where `PRIMER` and `UPKA` co-share a portfolio unevenly (e.g., `0.7 / 0.3` rather than `0.5 / 0.5`) can update Columns D–E directly while keeping `D + E = 1.0`.
2. **Named-MO Roster Reconciliation:** Before submitting the **`44.3 – 51.8` FTE** (`162.91 – 170.39` required vs. `118.60` sheet actuals) gap for `ABM` warrant creation, reconcile a unique named-doctor PKD roster so shared (*gunasama*) MOs sum to `<= 1.0` FTE across all 9 units.

*(Tip: Set `WISN_Perak` as your active workspace to browse the repaired workbooks, scripts, and notebook directly in the explorer.)*

---

## Session 3 — Interactive Multi-Level HTML Presentation (State, 12 Districts & 108 Unit-in-District Profiles)

### Prompt / Policy Question
> from the analysis, create 1 html presentation (interactive). Just include the results and interpretation. No need to include data/sheet cleaning.
>
> Please include details state level requirement, district and each unit in district.

### WISN Task Force Response

The interactive HTML presentation is ready:

- **Interactive Presentation (Side-Pane Artifact):** [perak_mo_wisn_presentation.html](../perak_mo_wisn_presentation.html)
- **Standalone Browser Copy (for direct viewing/presenting in Chrome, Safari, or Edge):** [perak_mo_wisn_presentation.html](../perak_mo_wisn_presentation.html)

### How to Use the Interactive Controls
- **Live AWT Policy Switcher (`1,600h` / `1,624h` / `1,656h`):** Dynamically updates all state, district, and 108 unit-in-district staffing requirements, gaps, WISN ratios, and cluster-pooled post targets across all 6 slides.
- **6-Slide Navigation & Print View:** Step through slides (`1. State Overview`, `2. State by Unit (9)`, `3. District Needs (12)`, `4. 12×9 Pressure Matrix`, `5. District & Unit Explorer`, `6. Priorities & Action Plan`) using the top slide tabs, `← Prev` / `Next →` buttons, keyboard arrow keys, or click **All Slides View** for continuous scrolling/PDF export.
- **One-Click Drill-Down to Any District & Unit (`Slide 4` → `Slide 5`):** Click any district bar, hotspot row, or any of the **108 cells** in the $12 \times 9$ heatmap to inspect that unit-in-district's Required vs. Existing FTE, formula component split (`HSA`, `CAF`, `IAF`), top 2024 workload drivers, coordinator duties, and operational interpretation.

---

## Session 4 — Cross-Validation & Multi-Axis Sensitivity Analysis Against 2025 `COMPILED PKD` Consensus Framework

### Prompt / Policy Question
> @[COMPILED PKD](https://docs.google.com/spreadsheets/d/1HvBD6MtFgVfGfXUQsJcgyIpQKkeiI31TDfFzdmoTj6Q/edit?usp=drivesdk) 
> cross validate the results with the above dataset. with similar approach run as sensitivity. hThe data is for year 2024
>
> *(Clarification)*: sorry the data is for year 2025. The initial dataset is year 2024

### WISN Task Force Response

The cross-validation and 2025 sensitivity analysis comparing your **2024 Perak PKD WISN Baseline** against the **2025 `COMPILED PKD` Consensus & Necessity Framework** is complete (the original Google Sheet was not modified).

### Deliverables
- **Cross-Validation & 2025 Sensitivity Report:** [wisn_2024_vs_2025_cross_validation_report.md](./02_wisn_2024_vs_2025_cross_validation_report.md)
- **Updated Interactive HTML Presentation (added `Slide 7: 2025 Sensitivity`):** [perak_mo_wisn_presentation.html](../perak_mo_wisn_presentation.html) *(standalone browser copy: [perak_mo_wisn_presentation.html](../perak_mo_wisn_presentation.html))*
- **5-Tab Cross-Validation & Pre-Collection QA Excel Workbook:** [WISN_2024_vs_2025_COMPILED_CROSSVAL_SENSITIVITY.xlsx](../repaired_workbooks/WISN_2024_vs_2025_COMPILED_CROSSVAL_SENSITIVITY.xlsx)
- **Updated Reproducible Notebook:** [perak_mo_wisn_critical_review.ipynb](../perak_mo_wisn_critical_review.ipynb)

---

### Key Policy & Pre-Collection Decisions Needed Before 2025 Field Rollout
1. **Task-Sharing Capacity Assumption (`136.53` FTE Unadjusted `S1` vs. `118.18` FTE Necessity-Adjusted `S2` @ `1,600h`):** Decide whether PKD allied cadres (`PPKP`, `PPP`, and Nurse Supervisors) have sufficient staffing capacity to absorb `100%` of Scale-1 and `50%` of Scale-2 tasks (`S2`), or whether JKN Perak should use the **`118.2 – 136.5` FTE** (`113.7 – 131.3` FTE @ `1,656h`) corridor for `ABM` planning.
2. **Add Missing `PKS` & `KPAS` Schedules to `COMPILED PKD`:** Confirm whether 2025 consensus and necessity schedules will be added for `PKS` (`24.3–25.1` FTE) and `KPAS` (`14.4–15.1` FTE), which represent `23.6%` of total PKD Medical Officer demand.
3. **Resolve 2025 Template Frequency & Formula Ambiguities Before Distributing to the 12 PKDs** *(full cell-level checklist in Tab 5 of [WISN_2024_vs_2025_COMPILED_CROSSVAL_SENSITIVITY.xlsx](../repaired_workbooks/WISN_2024_vs_2025_COMPILED_CROSSVAL_SENSITIVITY.xlsx))*:
   - **`Vector` (`Rows 4, 8, 9, 11`):** Clarify whether `1.26–1.28h` is a *weekly batch* (`Col J = Weekly`) or *per-alert* time (literal per-alert multiplication inflates `VEKTOR` from `14.18` to `49.05` FTE).
   - **`HIVSTD` (`Rows 15–35`) & `CDC & Survelan!N30`:** Change `HIVSTD` outbreak rows from `'Weekly'` (`156` outbreaks/yr = `25.16` FTE) to `'Yearly'`, and fix `CDC!N30` (`=M29*1` $\rightarrow$ `=M30*1`).
   - **`NCDC` (`Rows 21–22`) & `MCH` (`Row 21`):** Decide whether to tier `NCDC`'s flat `4h/wk` planning/monitoring by PKD clinic count (so `19-KK Kinta` is not compressed to the same hours as `6-KK Muallim`) and remove `MCH`'s duplicate `160h/yr` CPD allowance.

Would you like me to produce a **local repaired 2025 `COMPILED_PKD_2025_READY.xlsx` template** incorporating those 7 pre-collection fixes (without altering the Google Sheet)?

---

## Session 5 — Methodological Deep-Dive: Calculating WISN, Cross-Validating & Sensitivity-Testing 2025 Schedules Without `CAS %` or `IAS`

### Prompt / Policy Question
> 2025 data has no cas or ias right? how do you calculate WISN, cross validate and do sensitivity analysis with 2024 data?

### WISN Task Force Response

### 1. Does the 2025 `COMPILED PKD` Dataset Have `CAS` or `IAS`?

Almost completely **no**:
- **Zero `IAS` (`0` of 8 unit tabs):** Open-ended `Individual Allowance` (`IAS` / `IAF`) blocks were **100% abolished** across [COMPILED_PKD.xlsx](../data/COMPILED_PKD.xlsx). Officer-assigned duties that sat in 2024 `IAS` (e.g., SIRIM/ISO audits, SISPAA/IR/RCA investigations, QA/KIK/research projects, District Risk Profiles, MO placement/replacement, preparedness simulations) were converted into **countable activity rows** with explicit indicators, frequencies, and standard hours.
- **No `CAS %` block on 7 of 8 unit tabs (`NCDC`, `MCH`, `TBLeprosy`, `UPKA`, `Primer`, `HIVSTD`, `Vector`):** Instead of a percentage `CAS` / `CAF` block, Column B tags each row as either **`Standard Service`** or **`Support Service`**, and *both* have countable volumes (`Calculated Hours = Proposed Standard Hours × Number of Activities`).
- **One transitional exception (`CDC & Survelan!A37:O42`, copied into `Compiled`):** Still retains a small 4-row `Category Allowance` (`CAS`) block at the bottom (`Total CAS = 9.91%`, `CAF = 1.111` covering clinic audits `8h`, ABM budget `32h`, asset checklist `32h`, and QA/ISO `96h`).

Also note that 2025 [COMPILED_PKD.xlsx](../data/COMPILED_PKD.xlsx) currently contains **consensus time standards (`Hours`) and 2D Necessity scores (`Task 1–3`, `Cadre 1–3`)**, while actual 2025 district workload counts for the 12 PKDs are still blank/prototype (`"DUMMY - to be collected"`).

---

### 2. How WISN Is Calculated Without `CAS %` and `IAS`

In WHO WISN, staffing need always reduces to **annual required hours divided by Available Working Time (`AWT`)**:

1. **2024 Classic 3-Block Formula (`HSA × CAF + IAF`):**
   $$
   \text{FTE}_{2024,d} = \underbrace{\left(\frac{\sum_{i \in \text{HSA}} V_{i,d} \cdot t_i}{\text{AWT}}\right)}_{\text{Core HSA}} \times \underbrace{\left(\frac{1}{1 - \sum_{j \in \text{CAS}} \frac{H_j}{\text{AWT}}}\right)}_{\text{CAF Multiplier}} + \underbrace{\left(\frac{\sum_{k \in \text{IAS}} n_{k,d} \cdot H_k}{\text{AWT}}\right)}_{\text{IAF}}
   $$

2. **2025 Direct-Hours Formula (No `IAS`, Itemized `Standard` + `Support` Hours $\times$ Necessity Weight $w_i$):**
   For each activity $i$ in district $d$, annual MO hours are $H_{i,d}(w) = V_{i,d} \cdot t_i^{2025} \cdot w_i$. You can aggregate `Standard Service` ($H_{\text{Std},d}$) and `Support Service` ($H_{\text{Sup},d}$) in two ways—and **comparing both is itself a core structural check**:
   - **Pure Additive Direct-Hours (No `CAF`, No `IAF` — matching Columns `K × L` on the 7 tabs):**
     $$
     \text{FTE}_{2025,\text{Additive},d} = \frac{H_{\text{Std},d} + H_{\text{Sup},d}}{\text{AWT}}
     $$
     *(Theoretically exact when `Support Service` items—e.g., 1 PKD annual report, 1 PKD ABM budget, or $N$ facility audits—are **district/facility outputs** rather than per-doctor time percentages.)*
   - **Hybrid `CAF`-Multiplied (`CDC & Survelan` bottom-block style):**
     $$
     \text{FTE}_{2025,\text{CAF},d} = \frac{H_{\text{Std},d}}{\text{AWT}} \times \frac{1}{1 - (H_{\text{Sup},d} / \text{AWT})}
     $$

Because 2025 `Support Service` is already very small (`~6%–10%` of hours in 7 of 8 units), **Pure Additive and `CAF`-mode produce virtually identical Perak totals** (`@ AWT = 1,600h` across the 7 matched units):

| 2025 Aggregation Method (`7 Matched Units @ 1,600h`) | `S1` Unadjusted ($w=1.0$) | `S2` Cadre/Min Necessity | `S3` Multiplicative Necessity |
| :--- | :---: | :---: | :---: |
| **Pure Additive (`[Standard + Support] / AWT`, No `CAF`/`IAF`)** | **89.32 FTE** | **73.58 FTE** | **72.87 FTE** |
| **Hybrid `CAF`-Mode (`[Standard / AWT] × CAF`, No `IAF`)** | **90.49 FTE** | **73.11 FTE** | **72.53 FTE** |
| *Standard-Service Only (`Standard / AWT`, `0` Support)* | *80.45 FTE* | *67.58 FTE* | *67.12 FTE* |

*(Difference between Pure Additive and `CAF`-mode is only **`0.34 – 1.17` FTE [`0.5% – 1.3%`]** statewide.)*

---

### 3. How Cross-Validation Works Between 2024 and 2025 ("Counterfactual Standards Back-Testing")

Because 2024 has **verified empirical 12-PKD activity volumes ($V_{i,d}^{2024}$)** while 2025 defines **revised consensus unit times ($t_i^{2025}$) and task-shifting rules ($w_i$)**, cross-validation is done in three steps:

1. **Fix Empirical Volumes & AWT, Swap the Standards ($V^{2024} \times t^{2025}$):** Map each PKD's 2024 empirical events (e.g., e-Notifikasi alerts, registered cases, outbreaks, TB cases/deaths/LTBI, clinic counts, SISPAA complaints, mortality reviews) into the 2025 activity lines at the **same AWT (`1,600–1,656h`)**. Holding district demand constant isolates pure **instrument & time-standard changes** from year-to-year disease changes.
2. **Decompose the 2024-vs-2025 Difference into Core Work vs. Allowance Overhead:**
   Across the **7 matched units** (`PRIMER`, `NCDC`, `VEKTOR`, `UPKA`, `TB_KUSTA`, `CDC`, `MCH` `@ 1,600h`):

   | Workload Layer (`7 Matched Units @ 1,600h`) | 2024 Baseline | 2025 `S1` Unadjusted (Additive) | 2025 `S2` Necessity-Adjusted (Additive) | What Cross-Validation Proves |
   | :--- | :---: | :---: | :---: | :--- |
   | **Core Service (`2024 HSA` vs. `2025 Standard Service`)** | **68.70 FTE** | **80.45 FTE** | **67.58 FTE** | **Core MO work cross-validates closely** (`68.70` vs. `67.58` FTE after necessity filtering; `+11.75` FTE higher unadjusted because former legitimate `IAS` tasks like ISO/IR/RCA moved into `Standard Service` and `CDC` case verification quadrupled to `1.0h`). |
   | **Overhead (`2024 CAF+IAF` vs. `2025 Support Service`)** | **61.44 FTE** *(37.4 CAF + 24.0 IAF)* | **8.87 FTE** | **6.00 FTE** | **100% of the net reduction (`-40.8` to `-56.6` FTE)** comes from stripping lump-sum `2024 CAS` (`23%–45.5%`) and generic `IAS` allowances. |
   | **7-Unit Total Required FTE** | **130.14 FTE** | **89.32 FTE** *(90.49 CAF)* | **73.58 FTE** *(73.11 CAF)* | Against `88.30` existing FTE in those 7 units. |

3. **Test Spatial Rank Invariance Across the 12 Districts:** Compare district totals across all 12 PKDs (`Pearson r = 0.985` on the 7 matched units; `r = 0.993`, `Spearman ρ = 0.986` on full PKD totals)—proving that both instruments rank district staffing needs identically even though total allowance overhead changed.

---

### 4. How the Sensitivity Analysis Is Run

Once on a common 2024 empirical volume base ( documented in [WISN_2024_vs_2025_COMPILED_CROSSVAL_SENSITIVITY.xlsx](../repaired_workbooks/WISN_2024_vs_2025_COMPILED_CROSSVAL_SENSITIVITY.xlsx) ), we vary four policy levers one at a time:

1. **Task & Cadre Necessity Rule (`Neccessity Score` tab, resolving `"TBR"`):**
   - **`S1` ($w = 1.0$):** No task-shifting (`136.5` FTE full 10-unit system `@ 1,600h`) — benchmark if `PPKP`/`PPP` have no spare capacity to absorb MO duties.
   - **`S2` ($w = \min(w_{\text{task}}, w_{\text{cadre}}) \in \{1.0, 0.5, 0.0\}$):** Scale-1 tasks (`0.0`) delegated out; Scale-2 tasks (`0.5`) co-shared 50/50 (`118.2` FTE `@ 1,600h`).
   - **`S3` ($w = w_{\text{task}} \times w_{\text{cadre}} \in \{1.0, 0.5, 0.25, 0.0\}$):** Multiplicative discount (`117.6` FTE `@ 1,600h`).
   - **`S4` ($w = 1.0$ only if `(3,3)`, else `0.0`):** Strict MO-only clinical floor.
2. **Scope Alignment (`7` vs. `9` vs. `10` Units):** Carries over omitted `PKS` (`25.14` FTE) and `KPAS` (`15.11` FTE) so full PKD establishments remain comparable (`9` units), then tests adding the newly separated `HIV/STD` schedule (`+4.8` to `+5.8` FTE $\rightarrow$ `10` units).
3. **Available Working Time (`AWT`):** `1,600h` (`25d` AL + `7d` maternity pool) vs. `1,624h` (midpoint) vs. `1,656h` (`25d` AL).
4. **Indicator-vs-Frequency Stress Test (`Harmonized` vs. `Literal`):** Multiplies raw template numbers literally without frequency reconciliation, catching pre-collection questionnaire hazards (`Vector` `1.26h` weekly-vs-per-alert inflation to `49.1` FTE and `HIVSTD` `'Weekly'` outbreak inflation to `25.2` FTE) before 2025 data collection begins.

---

## Session 6 — Executive Boardroom Presentation Strategy (PKN Perak, Senior PPKAs & WHO Regional Director)

### Prompt / Policy Question
> ok. Now you are presenting this findigns to Pengarah Kesihatan Negeri, senior PPKA across Perak State and WHO regional directior. How would you present this findings?

### WISN Task Force Response

I have prepared the complete boardroom presentation playbook in [wisn_executive_briefing_pkn_ppka_who.md](./03_executive_briefing_playbook_pkn_ppka_who.md), designed to be delivered live alongside your 7-slide interactive deck [perak_mo_wisn_presentation.html](../perak_mo_wisn_presentation.html) (with [WISN_2024_vs_2025_COMPILED_CROSSVAL_SENSITIVITY.xlsx](../repaired_workbooks/WISN_2024_vs_2025_COMPILED_CROSSVAL_SENSITIVITY.xlsx) on standby for cell-level Q&A).

### Key Strategic Decisions Before You Step Into the Room
1. **Commit to the "Three-Horizon Reform Trajectory" (`170.4` → `136.5` → `118.2 FTE` @ `1,600h`) rather than a single static headcount:** Presenting `118.2–136.5 FTE` as Perak's **Reform Policy Corridor** prevents Putrajaya/KKM from prematurely freezing Perak's `ABM` bids (until `PPKP`/`PPP` capacity to absorb `18.4 FTE` of shifted tasks is verified), while validating ground burnout for the 12 PKD PPKAs and showcasing **Necessity-Adjusted WISN** innovation to the WHO Regional Director.
2. **Confirm Presentation Format & Language:** The spoken script in [wisn_executive_briefing_pkn_ppka_who.md](./03_executive_briefing_playbook_pkn_ppka_who.md#L33-L89) is calibrated for a **15-minute English executive briefing** (standard when the WHO Regional Director is present) followed by Q&A.

Would you like me to adapt the script for a different time slot (e.g., a 5-minute executive pitch or 30-minute technical workshop), produce a bilingual Bahasa Melayu / English version, or generate a 1-page printable executive summary sheet for the Chair and WHO Regional Director?

---
