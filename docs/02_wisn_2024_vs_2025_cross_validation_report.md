# Cross-Validation & 2025 Sensitivity Analysis: Perak PKD Medical Officer WISN (2024 Baseline vs. 2025 `COMPILED PKD` Consensus Framework)

**Prepared by:** Expert WHO WISN Task Force  
**Datasets Compared:**  
1. **Year 2024 Baseline (`MO WISN` — 9 Program Workbooks $\times$ 12 Perak PKDs = 108 Sheets):** Verified empirical 2024 workload baseline across `PRIMER`, `PKS`, `NCDC`, `VEKTOR`, `UPKA`, `TB & KUSTA`, `CDC`, `KPAS`, and `MCH` (`AWT = 1,600–1,656 hours/year`).  
2. **Year 2025 Framework (`COMPILED PKD` — 284 Consensus Activity Standards & 2D Necessity Schedule):** Revised consensus standard times (`Standard Service` + `Support Service`) and two-dimensional `Task Necessity` $\times$ `Cadre Necessity` scoring (`Scale 1–3`) across 8 PKD program tabs (`CDC & Survelan`, `NCDC`, `MCH`, `TBLeprosy`, `UPKA`, `Primer`, `HIVSTD`, and `Vector`).

> [!IMPORTANT]
> **Executive Headline — Spatial Invariance vs. Architectural Rebalancing:** Back-testing the 2025 `COMPILED PKD` consensus schedules against Perak's empirical 12-PKD district workloads confirms **near-perfect inter-district demand concordance (`Pearson r = 0.9933`, `Spearman ρ = 0.9860`)**, validating the district distribution of our 2024 baseline. However, **eliminating open-ended `IAS` blocks and compressing `CAS` (`23%–45.5%` $\rightarrow$ `~5%–15%`)** reduces the unadjusted full-PKD requirement (`@ 1,600h`, retaining `PKS` & `KPAS` and adding `HIV/STD`) from **`170.39 FTE` (`2024 Baseline`)** to **`136.53 FTE` (`2025 S1 Unadjusted`, `-17.93 FTE` net deficit)**. Applying the 2025 **Cadre/Task Necessity task-sharing weights (`S2`: `118.18 FTE` @ `1,600h`; `113.73 FTE` @ `1,656h`)** brings aggregate demand into virtual parity with Perak's **`118.60 FTE`** existing workforce—**strictly conditional** on (1) allied cadres (`PPKP`, `PPP`, Matrons) having real capacity to absorb `100%` of Scale-1 and `50%` of Scale-2 duties, and (2) major internal MO redeployment toward `CDC` (`+12.8` to `+17.9 FTE`) and `HIV/STD` (`+4.8` to `+5.8 FTE`).

---

## 1. Methodological Architecture & Sensitivity Design

The 2025 `COMPILED PKD` workbook introduces three structural changes relative to the 2024 PKD WISN templates, alongside a two-dimensional Necessity filter (`Neccessity Score` tab: Scale `1` = `0.0` [delegable to other cadres], Scale `2` = `0.5` [moderately necessary / co-shareable], Scale `3` = `1.0` [essential MO clinical/public-health judgment]):

```mermaid
flowchart LR
  A["2024 Empirical 12-PKD Workloads<br/>(9 Units, 108 District Sheets)"] --> B["Scope Alignment<br/>7 Matched Units + Carry-Over PKS/KPAS<br/>+ New Standalone HIV/STD Tab"]
  C["2025 COMPILED PKD Standards<br/>(284 Consensus Unit Times,<br/>IAS Removed, Slim CAS)"] --> B
  B --> S1["Model S1: Unadjusted Consensus (w = 1.0)<br/>131.27 – 136.53 FTE (10 Units)"]
  B --> S2["Model S2: Cadre/Min Necessity Gate<br/>w = min(w_task, w_cadre) in {1.0, 0.5, 0.0}<br/>113.73 – 118.18 FTE (10 Units)"]
  B --> S3["Model S3: Multiplicative Necessity<br/>w = w_task * w_cadre in {1.0, 0.5, 0.25, 0.0}<br/>113.17 – 117.60 FTE (10 Units)"]
  B --> ST["Pre-Collection Stress Test (S1-Literal)<br/>Exposes Weekly-vs-Alert Mismatches"]
```

Because `Neccessity Score!A14:A15` marks `Combined necessity` as `TBR` (*To Be Resolved*), we evaluate the full spectrum of WHO necessity aggregation rules across our approved Available Working Time window (`1,600 – 1,656 hours/year`):

| Model Tier | Scope | Weight Formula ($w_i$) | Req @ `1,600h` (FTE) | Req @ `1,656h` (FTE) | Existing MOs | Net Gap (`@1,600h`) | WISN Ratio (`@1,600h`) |
| :--- | :--- | :--- | :---: | :---: | :---: | :---: | :---: |
| **2024 Baseline (7 Matched Units)** | 7 Matched Units | No discount (`2024 CAS + IAS`) | **130.14** | **124.27** | 88.30 | `-41.84` | `0.68` |
| **2025 `S1-Literal` Stress Test** | 7 Matched Units | $w = 1.0$ (Raw per-alert `Vector`/`CDC`) | **143.86** | **138.21** | 88.30 | `-55.56` | `0.61` |
| **2025 `S1` Unadjusted Consensus** | 7 Matched Units | $w = 1.0$ (100% consensus tasks) | **90.49** | **87.04** | 88.30 | `-2.19` | `0.98` |
| **2025 `S2` Cadre/Min Necessity** | 7 Matched Units | $\min(w_{\text{task}}, w_{\text{cadre}}) \in \{1, 0.5, 0\}$ | **73.11** | **70.44** | 88.30 | `+15.19` | `1.21` |
| **2025 `S3` Combined Multiplicative** | 7 Matched Units | $w_{\text{task}} \times w_{\text{cadre}} \in \{1, 0.5, 0.25, 0\}$ | **72.53** | **69.88** | 88.30 | `+15.77` | `1.22` |
| **2025 `S4` Strict Core-MO Only** | 7 Matched Units | $1.0$ iff `(3,3)`, else $0.0$ | **57.98** | **55.92** | 88.30 | `+30.32` | `1.52` |
| **2024 Full PKD Baseline (9 Units)** | **9 Core Units** | **Approved 2024 Baseline** | **170.39** | **162.91** | **118.60** | **`-51.79`** | **`0.70`** |
| **2025 `S1` Unadjusted (9 Units)** | 7 `COMPILED` + `PKS`/`KPAS` | $w = 1.0$ (Carry-over `PKS` & `KPAS`) | **130.74** | **125.68** | 118.60 | `-12.14` | `0.91` |
| **2025 `S1` Unadjusted (10 Units)** | **9 Core + New `HIV/STD`** | **$w = 1.0$ (Full Unshifted 2025 Scope)** | **136.53** | **131.27** | **118.60** | **`-17.93`** | **`0.87`** |
| **2025 `S2` Necessity-Adjusted (10U)** | **9 Core + New `HIV/STD`** | **`S2` on 8 tabs + `2024 PKS/KPAS`** | **118.18** | **113.73** | **118.60** | **`+0.42`** | **`1.00`** |
| **2025 `S3` Multiplicative (10U)** | 9 Core + New `HIV/STD` | `S3` on 8 tabs + `2024 PKS/KPAS` | **117.60** | **113.17** | 118.60 | `+1.00` | `1.01` |
| **2025 `S2` + Prop. `PKS`/`KPAS` Nec.** | All 10 Units Adjusted | Applies `19.2%` `S2` discount to `PKS`/`KPAS` | **110.46** | **106.31** | 118.60 | `+8.14` | `1.07` |

---

## 2. Unit-by-Unit Cross-Validation & Structural Shift Diagnosis

![Unit-by-Unit Cross-Validation and Stress Test](../outputs/charts/fig5_crossval_2024_vs_2025_by_unit.png)

Cross-validating each program schedule reveals **three distinct unit behaviors** when moving from the 2024 baseline to the 2025 `COMPILED PKD` standards (`@ AWT = 1,600 hours/year`):

| Program Unit | 2025 `COMPILED` Status | Existing Dec 2024 | 2024 Base (`@1,600h`) | 2025 `S1` Unadj (`@1,600h`) | Shift (`S1 - 2024`) | 2025 `S2` Nec-Adj (`@1,600h`) | 2025 `S3` Mult (`@1,600h`) | 2025 `S1-Literal` Stress |
| :--- | :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: |
| **`CDC`** | Matched (`CDC & Survelan`) | 9.65 | 15.72 | **27.53** | **`+11.81`** | **22.45** | 22.45 | 30.63 |
| **`HIVSTD`** | **New Standalone 2025 Tab** | *(in CDC)* | — | **5.79** | **`+5.79`** | **4.82** | 4.82 | **25.16** |
| **`TB & KUSTA`** | Matched (`TBLeprosy`) | 10.16 | 17.11 | **16.03** | **`-1.08`** | **10.86** | 10.82 | 16.03 |
| **`VEKTOR`** | Matched (`Vector`) | 12.00 | 19.07 | **14.18** | **`-4.89`** | **13.11** | 13.11 | **49.05** |
| **`MCH`** | Matched (`MCH`) | 13.00 | 8.83 | **7.80** | **`-1.03`** | **6.74** | 6.74 | **17.49** |
| **`PRIMER`** | Matched (`Primer`) | 17.00 | 29.38 | **10.98** | **`-18.40`** | **9.91** | 9.68 | 13.96 |
| **`NCDC`** | Matched (`NCDC`) | 11.49 | 22.24 | **7.27** | **`-14.97`** | **4.92** | 4.84 | 7.82 |
| **`UPKA`** | Matched (`UPKA`) | 15.00 | 17.79 | **6.70** | **`-11.09`** | **5.13** | 4.89 | 8.88 |
| **`PKS`** | *Omitted (Carried Over)* | 21.00 | 25.14 | *(25.14)* | `0.00` | *(25.14)* | *(25.14)* | *(25.14)* |
| **`KPAS`** | *Omitted (Carried Over)* | 9.30 | 15.11 | *(15.11)* | `0.00` | *(15.11)* | *(15.11)* | *(15.11)* |
| **TOTAL (10U)** | **Full PKD System** | **118.60** | **170.39** | **136.53** | **`-33.86`** | **118.18** | **117.60** | **209.27** |

### Key Cross-Validation Findings by Unit Group
1. **High Direct Concordance (`TB & Kusta`, `MCH`, Harmonized `VEKTOR`):**
   - **`TB & Kusta` (`17.11` vs. `16.03 FTE`, `-6.3%` difference):** Strongest empirical validation across both years. Even though 2025 `TBLeprosy` cuts `CAS` from `42.8%` to `<8%`, it increases direct clinical/contact per-case standards (`8.83h/case` unadjusted vs. `4.92h/case` in 2024). Applying `S2` Necessity (`10.86 FTE`—delegating e-Notifikasi registration `Cadre=1 -> 0%` and sharing `50%` of routine DOTS/LTBI/outreach tracking with PPKP/PPP) aligns statewide demand closely with current staffing (`10.16 FTE`), while confirming severe localized deficits in **`Kinta` (`2.40` vs. `1.00` actual)** and **`Manjung` (`1.16` vs. `0.33` actual)**.
   - **`MCH` (`8.83` vs. `7.80 FTE` unadjusted / `6.74 FTE` `S2`):** Independently confirms across *both* instruments that PKD-level MCH administration requires `~0.50–0.75 FTE` in non-Kinta districts (`~1.38–1.56 FTE` in Kinta), even after adding explicit **High-Risk/Complex Maternal Case Reviews (`19h/case`)** and **Clinical Programme Audits (`15h/KK`)**.
   - **`VEKTOR` (`19.07` vs. `14.18 FTE` `S1` / `13.11 FTE` `S2`):** Removing `540h` of `CAS` and `~580h` of non-vector `IAS` lowers rural baseline floors (`0.45–0.79 FTE`), while urban **`Kinta` still requires `3.96–4.32 FTE` against `1.00` existing MO (`WISN Ratio 0.23–0.25`)** and **`Manjung` requires `1.76–1.85 FTE` vs. `1.00` existing**.

2. **Sharp Surge in Communicable Disease Surveillance (`CDC` + `HIV/STD`):**
   - **`CDC` (`15.72` $\rightarrow$ `27.53 FTE` `S1` / `22.45 FTE` `S2`) + `HIV/STD` (`5.79 FTE` `S1` / `4.82 FTE` `S2`):** Combined infectious-disease MO demand rises to **`27.27–33.32 FTE`** against **`9.65 FTE`** existing CDC MOs. Three consensus changes drive this surge: (a) quadrupling registered-case verification from `15 mins` (`0.25h`) to **`1.00 hour/case`** (`8,939` cases), (b) increasing e-Notifikasi alert review from `5 mins` to **`12 mins` (`0.20h`)** (`19,064` notifications), and (c) carving out a dedicated 53-activity **`HIV/STD`** schedule (NAR/STD case reviews, PMTCT, Harm Reduction PrEP/NSEP/Methadone, Prostar).

3. **Sharp Contraction in Allowance-Heavy Governance Units (`PRIMER`, `NCDC`, `UPKA`):**
   - **`PRIMER` (`29.38` $\rightarrow$ `10.98 FTE` `S1` / `9.91 FTE` `S2`):** Core clinical-audit & KK-supervision `HSA` actually cross-validates closely (**`12.57 FTE` in 2024 vs. `10.38 FTE` in 2025**). Fully **`88%` (`16.22` of `18.40 FTE`)** of the reduction comes from slashing `CAS` from `45.5%` (`728h/yr`, including `416h/yr` for reten analysis) down to `5.5%` (`88h/yr`) and removing all `18` non-Primer `IAS` duties.
   - **`UPKA` (`17.79` $\rightarrow$ `6.70 FTE` `S1` / `5.13 FTE` `S2`):** Driven by eliminating `9.87 FTE` of generic `IAS + CAS` (`180h` finance certification, `240h` general reports, `192h` general meetings) and restricting `5h` SISPAA investigations to *clinical/medicolegal* cases while handling public complaints via biweekly trend analyses (`26 × 3.1h`).
   - **`NCDC` (`22.24` $\rightarrow$ `7.27 FTE` `S1` / `4.92 FTE` `S2`):** Driven by `3×–5×` unit-time cuts (`40h -> 8h` per training, `40h -> 6h` per audit, `24h -> 8h` per single-counted combined community event) and replacing 15 program lines with a **flat `4h/week` planning + `4h/week` monitoring** allowance per district.

> [!WARNING]
> **Over-Compression Risk in 2025 `NCDC` (`0.36–0.52 FTE/PKD` under `S2`):** Assigning a flat `4 hours/week` for all NCD planning and `4 hours/week` for all NCD monitoring regardless of district size severely under-allocates large multi-clinic districts (`Kinta` with `19 KKs` receives the exact same `416 hrs/yr` as `Muallim` with `6 KKs`). Scaling NCD clinical governance by clinic network size (or retaining at least `1.0 FTE` per medium PKD and `2.0 FTE` in Kinta) is strongly recommended before adopting `S2` for `NCDC`.

---

## 3. District-Level (12 PKDs) Cross-Validation & Sensitivity Matrix

![District Concordance and Statewide Sensitivity Window](../outputs/charts/fig6_crossval_district_concordance_and_waterfall.png)

Across all 12 districts (`@ AWT = 1,600 hours/year`, full 10-unit scope including carried-over `PKS` & `KPAS` and harmonized `HIV/STD`), district ordering remains **98.6%–99.3% invariant**, while urban/epidemic hubs (`Kinta`, `LMS`, `Manjung`, `Kuala Kangsar`, `Batang Padang`, `Hilir Perak`, `Kerian`, `Kampar`) remain in deficit under `2025 S1 Unadjusted` and compact PKDs (`Muallim`, `Bagan Datuk`, `Hulu Perak`, `Perak Tengah`) benefit most from removing fixed per-district `CAS/IAS` overhead:

| District (PKD) | Existing MOs (`9U`) | 2024 Baseline (`9U @1,600h`) | 2025 `S1` Unadj (`10U @1,600h`) | 2025 `S2` Nec-Adj (`10U @1,600h`) | 2024 Net Gap | 2025 `S1` Gap | 2025 `S2` Gap | WISN Ratio (`2024` / `S1` / `S2`) | Pooled Posts (`2024` / `S1` / `S2`) |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: |
| **Kinta** | 24.00 | **34.32** | **26.85** | **23.96** | `-10.32` | `-2.85` | `+0.04` | `0.70 / 0.89 / 1.00` | `34 / 27 / 24` |
| **Larut, Matang & Selama** | 11.33 | **16.43** | **14.14** | **12.51** | `-5.10` | `-2.81` | `-1.18` | `0.69 / 0.80 / 0.91` | `16 / 14 / 13` |
| **Manjung** | 10.33 | **15.83** | **13.69** | **11.97** | `-5.50` | `-3.36` | `-1.64` | `0.65 / 0.75 / 0.86` | `16 / 14 / 12` |
| **Kuala Kangsar** | 11.00 | **15.39** | **12.19** | **10.54** | `-4.39` | `-1.19` | `+0.46` | `0.71 / 0.90 / 1.04` | `15 / 12 / 11` |
| **Batang Padang** | 9.17 | **12.79** | **10.93** | **9.19** | `-3.62` | `-1.76` | `-0.02` | `0.72 / 0.84 / 1.00` | `13 / 11 / 9` |
| **Hilir Perak** | 7.96 | **11.71** | **9.86** | **8.37** | `-3.75` | `-1.90` | `-0.41` | `0.68 / 0.81 / 0.95` | `12 / 10 / 8` |
| **Kerian** | 7.23 | **11.75** | **9.24** | **8.03** | `-4.52` | `-2.01` | `-0.80` | `0.62 / 0.78 / 0.90` | `12 / 9 / 8` |
| **Kampar** | 7.83 | **11.62** | **9.08** | **7.75** | `-3.79` | `-1.25` | `+0.08` | `0.67 / 0.86 / 1.01` | `12 / 9 / 8` |
| **Hulu Perak** | 7.80 | **10.82** | **8.02** | **6.79** | `-3.02` | `-0.22` | `+1.01` | `0.72 / 0.97 / 1.15` | `11 / 8 / 7` |
| **Perak Tengah** | 7.66 | **10.38** | **8.26** | **7.09** | `-2.72` | `-0.60` | `+0.57` | `0.74 / 0.93 / 1.08` | `10 / 8 / 7` |
| **Muallim** | 8.00 | **9.81** | **7.33** | **6.21** | `-1.81` | `+0.67` | `+1.79` | `0.82 / 1.09 / 1.29` | `10 / 7 / 6` |
| **Bagan Datuk** | 6.29 | **9.53** | **6.95** | **5.79** | `-3.24` | `-0.66` | `+0.50` | `0.66 / 0.91 / 1.09` | `10 / 7 / 6` |
| **PERAK STATE TOTAL** | **118.60** | **170.39** | **136.53** | **118.18** | **`-51.79`** | **`-17.93`** | **`+0.42`** | **`0.70 / 0.87 / 1.00`** | **`171 / 136 / 119`** |

*(At the upper-AWT bound of `1,656 hrs/yr` [`25d` AL], statewide totals are **`162.91 FTE`** [`2024 Baseline`], **`131.27 FTE`** [`2025 S1 Unadjusted 10U`], and **`113.73 FTE`** [`2025 S2 Necessity-Adjusted 10U`]. Notice **Manjung (`-1.64` to `-3.36` FTE)**, **LMS (`-1.18` to `-2.81` FTE)**, **Kerian (`-0.80` to `-2.01` FTE)**, and **Hilir Perak (`-0.41` to `-1.90` FTE)** remain in net deficit across every 2025 scenario!)*

---

## 4. Pre-Collection Quality Assurance Audit of the 2025 `COMPILED PKD` Workbook

Before circulating `COMPILED PKD` to the 12 PKDs to collect actual 2025 workload counts, the Task Force recommends resolving **7 technical defects** identified during cross-validation (documented in Tab 5 of [WISN_2024_vs_2025_COMPILED_CROSSVAL_SENSITIVITY.xlsx](../repaired_workbooks/WISN_2024_vs_2025_COMPILED_CROSSVAL_SENSITIVITY.xlsx)):

> [!CAUTION]
> **Unchecked Frequency-vs-Indicator Mismatches Inflate 2025 Totals by `+72.7 FTE` (`136.5` $\rightarrow$ `209.3 FTE`):** As shown in Figure 5B, if districts enter raw annual e-Notifikasi alert counts into `Vector` Rows 4, 8, 9, 11 (`1.58h/alert` + `2.28h/registered case`) and leave `HIVSTD` Rows 15–35 set to `'Weekly'` outbreaks (`L = 1` $\times$ `52` weeks), `VEKTOR` artificially balloons from **`14.18` to `49.05 FTE`** and `HIVSTD` balloons from **`5.79` to `25.16 FTE`**.

1. **Add Missing `PKS` & `KPAS` Schedules (`Workbook-wide`):** Include 2025 consensus & necessity tabs for School Health (`24.3–25.1 FTE`) and Occupational/Environmental Health (`14.4–15.1 FTE`) so `23.6%` of PKD Medical Officer demand is not omitted from state ABM submissions.
2. **Harmonize `Vector` Indicator vs. Frequency (`Vector!F4:K11`):** Column J specifies `'Weekly'` while Column F asks for `'Number of notifications reviewed'` / `'Number of cases registered'` with unit times of `0.32h`, `1.26h`, `1.28h`, and `1.00h`. Either collect weekly surveillance batch counts or calibrate per-notification verification to `0.15–0.20 hours/alert` (`Yearly` count).
3. **Fix `HIVSTD` Weekly Outbreak Typo & Quarterly Multipliers (`HIVSTD!F15:L35, J7, J39, J50`):** Change Column J on outbreak rows `15–35` from `'Weekly'` to `'Yearly'` (default `0` outbreaks unless an actual outbreak occurred), and change pre-filled `L = 4` on `Quarterly` rows to `1` per quarter (or `Yearly` = `4`) to prevent `4 × 4 = 16` multiplication.
4. **Fix Wrong-Row Formula Reference (`CDC & Survelan!N30` & `Compiled!N31`):** `N30` (`80h` Outbreak/Disaster Preparedness, `M30 = 1`) currently reads `=M29*1` (referencing weekly technical consultations `M29 = 8`), inflating preparedness 8-fold (`640h/yr = +0.33 FTE/PKD`). Update to `=M30*1`.
5. **Tier `NCDC` Planning/Monitoring & Reclassify Clinic Audits (`NCDC!K21:K22, B19, G21:H23`):** Scale `4h/wk` NCD planning/monitoring by PKD clinic tier (`<8 KKs`, `8–12 KKs`, `>12 KKs`), move volume-driven clinic audits (`Row 19`, `6h/audit`) from `Support Service (CAS)` to `Standard Service (HSA)`, and fill missing Necessity scores on `Rows 21–23`.
6. **Eliminate `MCH` CPD Double-Deduction (`MCH!B21:J21` & `E6`):** Remove or cap `Row 21` (`Continuing Professional Development: 40h quarterly = 160h/yr`) net of the `7 days (56h)` course allowance already deducted in AWT, and specify strict perinatal/under-5 *death* counts (excluding non-fatal morbidity notifications) on `Row 6`.
7. **Finalize `Neccessity Score` Combined Rule & Link `Compiled` Tab (`Neccessity Score!A14:A15`, `Compiled`):** Replace `TBR` (and `HIVSTD`'s raw `=G*H` `1–9` integer product) with an explicit weight formula—recommending **Model `S2` (`=MIN(w_task, w_cadre)`)** as the primary task-sharing benchmark alongside **Model `S1` (`w = 1.0`)** as the unshifted capacity ceiling (`118.2 – 136.5 FTE` policy corridor `@ 1,600h`).
