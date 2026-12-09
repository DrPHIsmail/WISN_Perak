# Expert Task Force Critical Review & Repaired WHO WISN Benchmark: Perak District Health Office (PKD) Medical Officers

**Dataset Scope:** 9 Program Workbooks (`MO WISN`) $\times$ 12 District Health Offices (*Pejabat Kesihatan Daerah*, PKD) in JKN Perak = **108 Active Unit-District WISN Sheets** (161 tabs total; **11,163 verified live formulas, 0 errors** in repaired local edition)  
**Approved Policy Parameters:**  
- **Available Working Time (AWT):** **`1,600 – 1,656 hours/year`** (`25 days` Annual Leave + `14 days` Public Holidays + `7 days` Training + `7 days` Sick Leave + `0 to 7 days` Weighted Maternity/Paternity Pool $\rightarrow$ `200 to 207 working days/year`; primary conservative baseline inside repaired workbooks set to **`1,600 hours/year`**)  
- **School Health (`PKS`) Volume Basis:** **2024 Constrained Student Exam Counts** (`106,265` exams across all 12 districts, restoring omitted `Manjung` to state totals and removing non-PKS outpatient clinic hours)  
- **District-Flexible Shared Coordinator Tasks (`PRIMER` vs. `UPKA`):** Governed by the **WHO Conservation of District Time Budget Rule ($\alpha_{\text{Primer}} + \alpha_{\text{UPKA}} \le 1.0$)** (`50% / 50%` co-sharing wherever both units co-claimed the portfolio, `100% / 0%` where held by a single unit)  
- **Data Harmonization & Imputation:** **12-PKD `VEKTOR` Row 13 harmonized to total e-Notifikasi dengue alerts** (recovering `10,000` Kinta & `2,197` Manjung ground-truth alerts from hidden sheets + Perak log-linear $R^2 = 0.94$ model), alongside statistical imputations resolving the `CDC` `Muallim`/`Bagan Datuk` duplicate, `NCDC` `Muallim` `NULL` IAS cells, `KPAS` patient-to-hour unit mismatches, and `VEKTOR` `Muallim` case/outbreak inconsistency.

> [!IMPORTANT]
> **Final Repaired Perak PKD Medical Officer Staffing Requirement:**  
> Across all 9 PKD program units and 12 districts, Perak requires **`162.91` FTE** (at `1,656 hrs/yr`, `25d` AL upper bound) to **`170.39` FTE** (at `1,600 hrs/yr`, `25d` AL + `7d` maternity pool conservative baseline), with an actuarial midpoint of **`167.10` FTE** (`1,624 hrs/yr`, `25d` AL + `4d` maternity pool). Against **`118.60` FTE** reported on the Dec 2024 district sheets, Perak faces a **verified net PKD Medical Officer deficit of `-44.31` to `-51.79` FTE** (statewide WISN Ratio **`0.70 – 0.73`**, **High Workload Pressure**), corresponding to **`162 to 171` cluster-pooled PKD posts**.

---

## 1. Repaired Local Excel Deliverables (Google Drive Originals Untouched)

All 9 repaired program workbooks plus a new unified JKN Perak Master Consolidated workbook have been generated locally under `WISN_Perak/repaired_workbooks/` (**346 logged cell repairs, 11,163 verified live formulas, 0 `#DIV/0!` or `#REF!` errors**):

1. **[WISN_PERAK_MASTER_CONSOLIDATED.xlsx](../repaired_workbooks/WISN_PERAK_MASTER_CONSOLIDATED.xlsx)** — *Unified Executive Dashboard (`1,600h / 1,624h / 1,656h` comparison), `12 × 9` District-Unit Live Matrices, Interactive `PRIMER`/`UPKA` Shared-Coordinator Allocation Matrix, and Full 346-Entry Cell Audit Log.*
2. **[WISN CDC.xlsx](../repaired_workbooks/WISN%20CDC.xlsx)** — *Recalibrated `1,600h` AWT, exact `1/24`, `1/16`, `1/240` reciprocals, covariate-imputed `Muallim` workload resolving 24/24 `Bagan Datuk` duplicate, reconciled `Kinta` `E13` (`3,533` total alerts), fixed `Summary!H14` state ratio.*
3. **[WISN KPAS.xlsx](../repaired_workbooks/WISN%20KPAS.xlsx)** — *Replaced hardcoded `1696` with live `$M$8`, restored overwritten `=D*E` IAS formulas on `LMS`/`KERIAN`/`HILIR PERAK`, converted `Row 70` raw patient counts to hours, resolved `Hilir Perak` duplicate IAS, fixed `Kinta` `n=2` facility-audit double-count, added dynamic `Summary` `TOTAL` row.*
4. **[WISN MCH.xlsx](../repaired_workbooks/WISN%20MCH.xlsx)** — *Fixed critical additive CAF bug (`=SUM(F22,F30,F39)` $\rightarrow$ `=(F22*F30)+F39`) across all 12 PKDs, fixed `SUMMARY!G9` Manjung Actual link (`F40` $\rightarrow$ `F41`), fixed `92` $\rightarrow$ `96` hours in CAS Row 25, capped IAS headcount.*
5. **[WISN NCDC.xlsx](../repaired_workbooks/WISN%20NCDC.xlsx)** — *Fixed inverted weekly/monthly unit-time formulas (`=X/52` $\rightarrow$ `=1/X`, `=8/260` $\rightarrow$ `=1/8`), replaced hardcoded `/1696` with `/$L$8`, imputed 8 `NULL` IAS cells in `PKD MUALLIM`, fixed `Summary!H19` state ratio.*
6. **[WISN PKS.xlsx](../repaired_workbooks/WISN%20PKS.xlsx)** — *Retained 2024 constrained student exam counts (`106,265`), restored omitted `Manjung` to `Perak!E13:E18`, excluded non-PKS KKIA clinical duties (`Row 50`), eliminated 13 `#DIV/0!` rows, unified all 3 summary tables.*
7. **[WISN PRIMER.xlsx](../repaired_workbooks/WISN%20PRIMER.xlsx)** — *Expanded triple truncated `SUM` formulas (`F13:F20`, `D23:D30`, `E33:E52`) across all 12 PKDs, removed intra-sheet duplicate clinic supervision (`CAS Row 30`), applied `50/50` co-sharing weights on portfolios co-claimed with `UPKA`, standardized SISPAA investigator allowance (`60h/yr`), fixed `Summary PKD!E9` Hilir Perak link, cleaned/hid stray `KK (14)..(25)` tabs.*
8. **[WISN TB KUSTA.xlsx](../repaired_workbooks/WISN%20TB%20KUSTA.xlsx)** — *Fixed `Batang Padang!F29` truncated sum and `E17:E18` index-case unit mismatch (`237` $\rightarrow$ `79`), fixed LTBI rate (`1h/case`), removed AWT double-counted `Kursus` (`60h`) and duplicate monthly report row (`204h`) from CAS, restored `Muallim` formulas, fixed `Summary!F18, J11, H19`.*
9. **[WISN UPKA.xlsx](../repaired_workbooks/WISN%20UPKA.xlsx)** — *Recalibrated `1,600h` AWT, applied complementary `50/50` co-sharing weights with `PRIMER`, fixed `15 jam sebulan` (`150` $\rightarrow$ `180h`), fixed `Summary!H16` state WISN ratio.*
10. **[WISN VEKTOR.xlsx](../repaired_workbooks/WISN%20VEKTOR.xlsx)** — *Harmonized `Row 13` across all 12 PKDs to total e-Notifikasi alerts, standardized uniform Vector unit times (fixing `16h` single malaria `0.25` $\rightarrow$ `1/16` 4$\times$ error), imputed `Muallim` outbreak-consistent dengue cases (`85`) & DVSS (`52w`), dynamically wired `Summary` to all 12 district tabs, eliminated `HR&$` `#DIV/0!` and `#REF!` errors.*

---

## 2. Final Approved Statewide & Unit-Level WISN Benchmarks

```mermaid
flowchart LR
    A["Original Reported Summary (169.51 FTE | Misallocated by Buggy Formulas)"] -->|"Patch 90 Formula/Link Bugs + Harmonize Standards & Impute"| B["Approved Policy Window (AWT 1,656h to 1,600h)"]
    B --> C["Upper-AWT Bound @ 1,656h (25d AL, 0d Mat): 162.91 FTE | 162 Pooled Posts"]
    B --> D["Actuarial Midpoint @ 1,624h (25d AL + 4d Mat): 167.10 FTE"]
    B --> E["Conservative Baseline @ 1,600h (25d AL + 7d Mat): 170.39 FTE | 171 Pooled Posts"]
```

### Table 1: Final Repaired Perak PKD Medical Officer WISN Benchmark by Unit (`1,600 – 1,656 hrs/yr`)

| Program Unit | Original Reported Req (FTE) | Repaired @ `1,656h` `[25d AL]` | Repaired @ `1,624h` `[25d AL+4d Mat]` | Repaired @ `1,600h` `[25d AL+7d Mat]` | Sheet Actual (Dec 2024) | Net Gap @ `1,656h` | Net Gap @ `1,600h` | WISN Ratio (`1,600h–1,656h`) | Workload Pressure Classification |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :--- |
| **PRIMER** | 19.24 | **27.78** | **28.67** | **29.38** | 17.00 | -10.78 | **-12.38** | **0.58 – 0.61** | High Pressure |
| **PKS** *(Constrained 2024)* | 24.68 | **24.28** | **24.77** | **25.14** | 21.00 | -3.28 | **-4.14** | **0.84 – 0.86** | Moderately High |
| **NCDC** | 24.16 | **21.23** | **21.80** | **22.24** | 11.49 | -9.74 | **-10.75** | **0.52 – 0.54** | High Pressure (#1 Deficit Ratio) |
| **VEKTOR** *(12-PKD Alerts)* | 14.87 | **18.30** | **18.73** | **19.07** | 12.00 | -6.30 | **-7.07** | **0.63 – 0.66** | High Pressure |
| **UPKA** | 17.00 | **17.16** | **17.51** | **17.79** | 15.00 | -2.16 | **-2.79** | **0.84 – 0.87** | Moderately High |
| **TB & KUSTA** | 18.50 | **16.22** | **16.71** | **17.11** | 10.16 | -6.06 | **-6.95** | **0.59 – 0.63** | High Pressure |
| **CDC** | 14.61 | **15.10** | **15.45** | **15.72** | 9.65 | -5.45 | **-6.07** | **0.61 – 0.64** | High Pressure |
| **KPAS** | 14.20 | **14.36** | **14.78** | **15.11** | 9.30 | -5.06 | **-5.81** | **0.62 – 0.65** | High Pressure |
| **MCH** *(PKD Admin Only)* | 22.24 | **8.48** | **8.68** | **8.83** | 13.00 | +4.52 | **+4.17** | **1.47 – 1.53** | Low Pressure (PKD Admin Surplus) |
| **PERAK STATE TOTAL** | **169.51** | **162.91** | **167.10** | **170.39** | **118.60** | **-44.31** | **-51.79** | **0.70 – 0.73** | **High Statewide Deficit** |

![Final Repaired Perak PKD MO WISN by Unit](../outputs/charts/fig1_reported_vs_corrected_by_unit.png)

---

## 3. Expert Methodology for Flexible / Shared District Coordinator Portfolios (`PRIMER` vs. `UPKA`)

> [!TIP]
> **How WHO WISN Governs District-Flexible & Co-Shared Coordinator Duties:**  
> In district health administration, cross-cutting portfolios (*RMK development papers, Pelan Induk Fasiliti, IPTA/IPTS clinical students, MO placement, MO clinic relief, project monitoring, JKN MO staffing reten, Disciplinary Board No. 2, MEET*) legitimately vary in ownership across PKDs—some assign a role solely to `UPKA`, some solely to `PRIMER`, and some **co-share** execution between both units. Treating both units as `1.0 + 1.0 = 2.0` double-counts the district workload, whereas forcing all 12 PKDs into one rigid unit violates local organizational reality.

The Task Force implemented a **3-Rule WHO WISN Shared-Portfolio Governance Mechanism** (live inside Tab 3 `Shared_Coordinator_Governance` of [WISN_PERAK_MASTER_CONSOLIDATED.xlsx](../repaired_workbooks/WISN_PERAK_MASTER_CONSOLIDATED.xlsx) and wired into both repaired `PRIMER` and `UPKA` workbooks):

1. **Rule 1 — Single Harmonized District Time Budget ($H_t$):** Each district-level coordinator role has **one** standardized annual hour budget $H_t$ for the PKD (e.g., *JKN MO Staffing Reten* $= 60\text{h/yr}$, *MO Placement* $= 20\text{h/yr}$, *MO Relief* $= 16\text{h/yr}$, *RMK Proposals* $= 24\text{h/yr}$, *Project Monitoring* $= 20\text{h/yr}$, *IPTA/IPTS Students* $= 16\text{h/yr}$, *MEET* $= 36\text{h/yr}$, *Disciplinary Board* $= 80\text{h/yr}$, *Pelan Induk* $= 4\text{h/yr}$).
2. **Rule 2 — Conservation of District Allocation Weights ($\alpha_{d,t,\text{Primer}} + \alpha_{d,t,\text{UPKA}} = 1.0$):** Instead of entering raw headcount (`1, 2, 4`) in the IAS participation column (`Col D`) for a single district-wide portfolio, `Col D` stores the unit's **fractional portfolio share $\alpha_{d,t,u} \in [0, 1]$**:
   - **Single-Unit Ownership (`1.0 / 0.0` or `0.0 / 1.0`):** Where only `UPKA` or only `PRIMER` claimed the portfolio in district $d$, that unit receives `100% (1.0)` of $H_t$.
   - **Co-Shared Ownership (`0.5 / 0.5` default, customizable e.g. `0.7 / 0.3`):** Where both units co-claimed the portfolio in district $d$ (45 district-task pairs across the 12 PKDs), each unit is credited `0.5` (`50%` of $H_t$) so $\alpha_{\text{Primer}} + \alpha_{\text{UPKA}} = 1.00$ (`100%` of the district time budget—zero double-counting and full district flexibility).
3. **Rule 3 — Functional Separation of SISPAA Governance vs. Clinical Investigation:**
   - **District Portal Governance & Secretariat** (*receiving complaints, appointing investigators, tracking KPIs*) belongs strictly in **`UPKA` HSA Row 14** (`8 hours/complaint × N_district_complaints`).
   - **Assigned Clinical Investigation (*Pegawai Penyiasat*)** belongs in unit **IAS** at a standardized **`60 hours/year` (`5 hours/month`)** across `PRIMER`, `CDC`, `UPKA`, and `VEKTOR` (correcting `PRIMER`'s `192–384 hours/year` outlier that previously exceeded total annual complaints in small PKDs).

![Structural Composition of Required Staffing](../outputs/charts/fig3_workload_decomposition.png)

---

## 4. Harmonization & Statistical Imputation Specifications

All missing, inconsistent, and copy-pasted data anomalies identified during the forensic audit were resolved transparently with cell-level comments embedded directly inside the repaired `.xlsx` files:

### Table 2: Summary of Empirical Harmonizations & Statistical Imputations Applied

| Workbook & Scope | Identified Inconsistency / Missing Data | Imputation / Harmonization Method Applied | Quantitative Impact |
| :--- | :--- | :--- | :--- |
| **`WISN VEKTOR` Row 13** *(All 12 PKDs)* | 9 PKDs pasted *Registered Cases (`R14`)* into *Notifications (`R13`)* (`ratio = 1.0`), undercounting *abai* verifications. | Recovered **exact ground-truth 2024 alerts** from hidden sheets for **Kinta (`10,000`)** and **Manjung (`2,197`)**, retained ground-truth **Hilir Perak (`1,570`)** & **Hulu Perak (`1,099`)**, and fitted a Perak log-linear alert model $\ln(\text{Alerts}) = 4.3456 + 0.5672\ln(\text{RegCases})$ ($R^2 = 0.938$) to impute the remaining 8 PKDs (`830` to `2,821` alerts). | Raises statewide Vector alerts from `9,231` to **`26,680`** (`+2.7` FTE after CAF) |
| **`WISN VEKTOR` `Muallim`** *(`E14, E26`)* | Reported `5` dengue outbreaks (`R17`) with only `3` registered cases (`R14`)—epidemiologically impossible ($\ge 2$ cases/outbreak)—and `0` DVSS weeks (`R26`). | Imputed `R14 = 85` registered cases (peer median for ~5-outbreak small Perak PKDs between Bagan Datuk `66` & Perak Tengah `111`), `R13 = 958` alerts, and `R26 = 52` DVSS weeks. | Raises Muallim Vector Req from `0.68` to **`1.11` FTE** (`@ 1,600h`) |
| **`WISN CDC` `Muallim` vs. `Bagan Datuk`** | 24/24 HSA counts were 100% identical (`HSA = 0.3949`), with `85` morning briefings matching `0.33`-FTE `Bagan Datuk`. | Retained `[966, 85, 272, ...]` for `0.33`-FTE `Bagan Datuk` and imputed `0.50`-FTE `Muallim` via district school-cohort population proxy (`6,007 / 5,126 = 1.172×` on notification/case rows: `1,132` alerts, `319` reviews, `15` measles, `18` rabies bites; `100` briefings). Also reconciled `Kinta E13` (`1,425` *abai* + `2,108` *daftar* = **`3,533`** total alerts). | Differentiates Muallim (`0.70` FTE) vs Bagan Datuk (`0.63` FTE); Kinta `+0.15` FTE |
| **`WISN NCDC` `PKD MUALLIM`** *(`D48:D55`)* | All 8 IAS `Bilangan anggota` cells were `NULL` (`None`), causing `IAF = 0.000` (vs `0.176` in 9 peer PKDs). | Imputed `D48:D55 = 1.0` officer matching single-MO peer districts (*Bagan Datuk, Hulu Perak, Kampar, Perak Tengah*). | Restores `+0.19` FTE (`299h / 1,600h`) to Muallim NCDC |
| **`WISN KPAS` IAS `Row 70` & `Hilir Perak`** | `Kerian (235)`, `Muallim (127)`, `Bagan Datuk (76)` entered raw patient headcounts instead of hours (`3 pts/hr`); `Hilir Perak` copied `Bagan Datuk`'s IAS. | Divided raw patient counts by `3 pts/hr` (`78.3h, 42.3h, 25.3h`), restored live `=D*E` formulas across `LMS`, `KERIAN`, `HILIR PERAK`, and scaled `Hilir Perak` IAS by facility/cohort ratio (`1.35×`, `8` JKK, `14` OSHWA clinics). | Removes artificial patient-count inflation while preserving true clinical load |

---

## 5. Final District-by-District Workload Pressure Matrix & Staffing Gaps

![Final Repaired Perak MO Workload Pressure Matrix](../outputs/charts/fig2_wisn_ratio_heatmap.png)

### Table 3: Final District (PKD) Medical Officer Requirements Across All 9 Units (`1,600 – 1,656 hrs/yr`)

| District (PKD) | Original Reported Req | Repaired @ `1,656h` `[25d AL]` | Repaired @ `1,624h` `[Midpoint]` | Repaired @ `1,600h` `[25d AL+7d Mat]` | Sheet Actual (Dec 2024) | Net Gap @ `1,656h` | Net Gap @ `1,600h` | WISN Ratio @ `1,600h` | Pooled PKD Posts (`1,656h–1,600h`) | Top Priority Deficit Units (`Ratio @ 1,600h`) |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :--- |
| **Kinta** | 32.00 | **32.81** | **33.66** | **34.32** | 24.00 | -8.81 | **-10.32** | **0.70** | **33 – 34** | Vektor (`0.20`), TB (`0.32`), Primer (`0.52`) |
| **LMS** | 17.16 | **15.71** | **16.11** | **16.43** | 11.33 | -4.38 | **-5.10** | **0.69** | **16** | CDC (`0.27`), Primer (`0.51`), Vektor (`0.53`), NCDC (`0.56`) |
| **Manjung** | 15.89 | **15.12** | **15.52** | **15.83** | 10.33 | -4.79 | **-5.50** | **0.65** | **15 – 16** | TB (`0.21`), Vektor (`0.49`), NCDC (`0.54`), Primer (`0.64`) |
| **Kuala Kangsar** | 15.15 | **14.70** | **15.09** | **15.39** | 11.00 | -3.70 | **-4.39** | **0.71** | **15** | Primer (`0.27`), NCDC (`0.55`), KPAS (`0.68`) |
| **Batang Padang** | 12.74 | **12.23** | **12.54** | **12.79** | 9.17 | -3.06 | **-3.62** | **0.72** | **12 – 13** | NCDC (`0.21`), TB (`0.40`), KPAS (`0.40`), CDC (`0.41`) |
| **Kerian** | 12.35 | **11.23** | **11.52** | **11.75** | 7.23 | -4.00 | **-4.52** | **0.62** | **11 – 12** | CDC (`0.32`), Primer (`0.39`), KPAS (`0.41`), TB (`0.49`) |
| **Hilir Perak** | 12.53 | **11.20** | **11.49** | **11.71** | 7.96 | -3.24 | **-3.75** | **0.68** | **11 – 12** | NCDC (`0.18`), KPAS (`0.25`), CDC (`0.28`), TB (`0.60`) |
| **Kampar** | 11.69 | **11.11** | **11.40** | **11.62** | 7.83 | -3.28 | **-3.79** | **0.67** | **11 – 12** | CDC (`0.34`), KPAS (`0.35`), Primer (`0.50`), NCDC (`0.60`) |
| **Hulu Perak** | 10.99 | **10.35** | **10.61** | **10.82** | 7.80 | -2.55 | **-3.02** | **0.72** | **10 – 11** | KPAS (`0.27`), CDC (`0.48`), NCDC (`0.59`), Primer (`0.59`) |
| **Perak Tengah** | 10.51 | **9.94** | **10.19** | **10.38** | 7.66 | -2.28 | **-2.72** | **0.74** | **10** | CDC (`0.34`), TB (`0.44`), Primer (`0.60`), NCDC (`0.62`) |
| **Muallim** | 9.33 | **9.38** | **9.62** | **9.81** | 8.00 | -1.38 | **-1.81** | **0.82** | **9 – 10** | NCDC (`0.26`), Primer (`0.64`), CDC (`0.71`) |
| **Bagan Datuk** | 9.16 | **9.12** | **9.35** | **9.53** | 6.29 | -2.83 | **-3.24** | **0.66** | **9 – 10** | NCDC (`0.21`), KPAS (`0.34`), TB (`0.37`), Primer (`0.50`) |
| **PERAK TOTAL** | **169.51** | **162.91** | **167.10** | **170.39** | **118.60** | **-44.31** | **-51.79** | **0.70** | **162 – 171** | **12/12 PKDs Require Additional Posts** |

![District Gap and Final Policy Window](../outputs/charts/fig4_district_total_gap_and_awt_sensitivity.png)

> [!WARNING]
> **Final Roster Reconciliation Note Before BSM Submission:**  
> Remember that the `118.60` FTE "Actual" baseline still contains cross-unit headcount double-counting (e.g., *Hilir Perak* counting the same MO as `0.33` in `CDC` and `1.00` in `TB Kusta`; *Muallim* counting 1 shared MO as `1.00` in both `MCH` and `Primer` in Dec 2024; and `PKS`/`MCH` counting 18 borrowed Klinik Kesihatan *gunasama* MOs at `1.00` FTE). Once JKN Perak reconciles physical PKD headcount (`sum <= 1.00 FTE` per unique named officer), **true net physical MO shortage at PKD level is even larger than `44–52` MOs**, strongly justifying formal creation of dedicated PKD warrant posts for **Primer, NCDC, Vector, TB/Kusta, CDC, and KPAS**.
