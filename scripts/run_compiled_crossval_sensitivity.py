import os
import re
import json
import math
import numpy as np
import pandas as pd

OUT_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "outputs")

PKDS = [
    "Kinta", "Larut, Matang dan Selama", "Manjung", "Kuala Kangsar",
    "Batang Padang", "Hilir Perak", "Kerian", "Kampar",
    "Hulu Perak", "Perak Tengah", "Muallim", "Bagan Datuk"
]

# Approximate number of Klinik Kesihatan (KK) per PKD anchored on 2024 PRIMER R18 (quarterly KK supervisions / 4) & TB PR1/PR2 clinics
KK_COUNT = {
    "Kinta": 19,
    "Larut, Matang dan Selama": 11,
    "Manjung": 11,
    "Kuala Kangsar": 11,
    "Batang Padang": 9,
    "Hilir Perak": 8,
    "Kerian": 11,
    "Kampar": 7,
    "Hulu Perak": 7,
    "Perak Tengah": 8,
    "Muallim": 6,
    "Bagan Datuk": 7,
}

emp = json.load(open(os.path.join(OUT_DIR, "empirical_2024_hsa_by_pkd.json")))
comp = json.load(open(os.path.join(OUT_DIR, "compiled_pkd_parsed.json")))
base_df = pd.read_csv(os.path.join(OUT_DIR, "final_repaired_benchmarks.csv"))

def nec_scale(n):
    if n == 1:
        return 0.0
    if n == 2:
        return 0.5
    return 1.0  # 3 or default

def weights_for_item(t_nec, c_nec, default_t=3, default_c=3):
    tn = t_nec if t_nec is not None else default_t
    cn = c_nec if c_nec is not None else default_c
    wt = nec_scale(tn)
    wc = nec_scale(cn)
    return {
        "unadj": 1.0,                       # S1: Unadjusted consensus standard (w = 1.0)
        "min_gate": min(wt, wc),            # S2: Cadre / Minimum Necessity Gate {1.0, 0.5, 0.0}
        "mult": wt * wc,                    # S3: Combined Multiplicative Necessity {1.0, 0.5, 0.25, 0.0}
        "core33": 1.0 if (tn == 3 and cn == 3) else 0.0,  # S4: Strict Core-MO Only (3,3)
    }

def who_round(val):
    if val <= 0:
        return 0
    if val < 1.0:
        return 1 if val > 0.1 else 0
    w = int(np.floor(val))
    thresh = min(0.5, 0.1 * w)
    return w if (val - w) <= thresh + 1e-9 else w + 1

def compute_wisn_from_hours(std_hrs_w, sup_hrs_w, awt_h):
    """Given weighted Standard Service hours and Support Service (CAS) hours, compute WISN Required FTE."""
    hsa = std_hrs_w / awt_h
    cas_frac = min(0.65, sup_hrs_w / awt_h)  # guard against pathological >65% CAS
    caf = 1.0 / (1.0 - cas_frac) if cas_frac < 0.95 else 1.0
    return hsa * caf, hsa, caf, cas_frac * 100.0

# Build detailed row-by-row annual hours for each (unit, pkd) under Harmonized vs Literal modes
def eval_unit_pkd_hours(unit, pkd, literal_case_mode=False):
    kk = KK_COUNT[pkd]
    kk_ratio = kk / 9.0
    items_out = []  # list of (type: 'std'|'sup', base_annual_hours, weights_dict, label)

    if unit == "CDC":
        e = emp["CDC"][pkd]
        notifs = e.get("R13", 0.0)         # total e-Notifikasi reviewed
        briefs = e.get("R14", 0.0)         # morning briefings
        reg_cases = e.get("R15", 0.0)      # registered cases reviewed
        tech_adv = e.get("R16", 0.0)       # technical advice cases
        bwkk = e.get("R17", 0.0)           # BWKK events
        sim = e.get("R18", 0.0)            # simulations
        train = e.get("R19", 0.0)          # trainings
        audits = e.get("R20", 0.0)         # CDC audits
        haji = e.get("R21", 0.0)           # Hajj sessions
        measles = e.get("R22", 0.0)        # Measles cases
        measles_acd = e.get("R24", 0.0)    # Measles ACD
        sentinel = e.get("R26", 0.0)
        polio = e.get("R27", 0.0)
        imun = e.get("R30", 0.0)
        zoon = e.get("R31", 0.0)
        rabies = e.get("R32", 0.0)
        fwbd = e.get("R33", 0.0)           # FWBD outbreaks
        interag = e.get("R34", 0.0)
        pma = e.get("R35", 0.0)
        pol_plan = e.get("R36", 0.0)

        spec_inv_cases = measles + rabies + polio + zoon
        simple_outbreaks = max(2.0, round(0.35 * bwkk + 0.30 * measles_acd))
        complex_outbreaks = max(1.0, fwbd)
        tot_outbreaks = simple_outbreaks + complex_outbreaks

        for it in comp["CDC"]:
            r = it["row"]
            w = weights_for_item(it["t_nec"], it["c_nec"])
            tp = "sup" if "support" in it["type"].lower() else "std"
            h = 0.0
            if r == 4:    # Bil 1: Reviewing notification (0.2h)
                h = notifs * 0.2 if literal_case_mode else notifs * 0.12  # 0.2h literal vs 0.12h (7.2m) non-overlapping with Bil 6
                if not literal_case_mode:
                    # Wait: in COMPILED PKD CDC Bil 1 is explicitly 0.2h per notification! Keep exact 0.2h in BOTH, only de-duplicate Bil 6 vs Bil 7!
                    h = notifs * 0.2
            elif r == 5:  # Bil 2: Rumor/morning surveillance review (0.5h)
                h = briefs * 0.5
            elif r == 6:  # Bil 3: Weekly epid review analysis (5h x 52)
                h = 52.0 * 5.0
            elif r == 7:  # Bil 4: EBS report (8h)
                h = max(4.0, round((bwkk + fwbd) / 2.5)) * 8.0
            elif r == 8:  # Bil 5: Enhanced surveillance (haze/flood) (2h)
                h = max(2.0, round(bwkk / 5.0)) * 2.0
            elif r == 9:  # Bil 6: Case verification & registration (1.0h/registered case)
                if literal_case_mode:
                    h = reg_cases * 1.0
                else:
                    # Harmonized: non-overlapping routine registered cases (excluding specific investigated cases in Bil 7)
                    h = max(0.0, reg_cases - spec_inv_cases) * 0.5 + spec_inv_cases * 0.25
                    # Wait: to stay strictly faithful to COMPILED PKD's 1.0h standard without arbitrary halving:
                    # In Harmonized mode, Bil 6 covers routine registered cases (reg_cases - spec_inv_cases) * 1.0h, and Bil 7 covers spec_inv_cases * 1.0h!
                    h = max(0.0, reg_cases - spec_inv_cases) * 1.0
            elif r == 10: # Bil 7: Simple case investigation review (1.0h)
                h = spec_inv_cases * 1.0
            elif r == 11: # Bil 8: Complex/ICU/mortality case review (8.0h)
                h = max(2.0, round(reg_cases / 150.0)) * 8.0
            elif r == 12: # Bil 9: Outbreak verification (2.0h)
                h = tot_outbreaks * 2.0
            elif r == 13: # Bil 10: Simple field outbreak investigation (8.0h)
                h = simple_outbreaks * 8.0
            elif r == 14: # Bil 11: Complex field outbreak investigation (16.0h)
                h = complex_outbreaks * 16.0
            elif r == 15: # Bil 12: Outbreak epid analysis (8.0h)
                h = tot_outbreaks * 8.0
            elif r == 16: # Bil 13: Early outbreak report (2.0h)
                h = tot_outbreaks * 2.0
            elif r == 17: # Bil 14: Final outbreak report (3.0h)
                h = tot_outbreaks * 3.0
            elif r == 18: # Bil 15: Outbreak control coordination (8.0h)
                h = tot_outbreaks * 8.0
            elif r == 19: # Bil 16: District Risk Profile (16h x 1)
                h = 1.0 * 16.0
            elif r == 20: # Bil 17: Specific programmes (Hajj, Hep B, PMA, Immunisation) (40h)
                n_prog = (1 if haji > 0 else 0) + (1 if imun > 0 else 0) + (1 if sentinel > 0 else 0) + (1 if pma > 0 else 0)
                h = max(2, n_prog) * 40.0
            elif r == 21: # Bil 18: Writing technical reports (5h)
                h = max(4.0, pol_plan * 2.0) * 5.0
            elif r == 22: # Bil 19: Monthly review specific programmes (4h x 12 x n_prog)
                h = 24.0 * 4.0
            elif r == 23: # Bil 20: Quarterly programme indicator review (8h x 4)
                h = 4.0 * 8.0
            elif r == 24: # Bil 22: Monthly epid risk assessment (5h x 12)
                h = 12.0 * 5.0
            elif r == 25: # Bil 23: Quarterly KK/Hosp/Lab meeting (3h x 4..12)
                h = max(4.0, round(kk * 0.6)) * 3.0
            elif r == 26: # Bil 24: JKN coordination meeting (5h x 5)
                h = 5.0 * 5.0
            elif r == 28: # Bil 25: Interagency coordination/simulation (6h)
                h = max(4.0, interag) * 6.0
            elif r == 29: # Bil 26: Technical consultation/advice (0.5h)
                h = (tech_adv * 0.5) if literal_case_mode else (min(tech_adv, 52.0 * 10.0) * 0.5)
            elif r == 30: # Bil 27: Outbreak/Disaster preparedness planning & simulation (80h x 1/yr — fixed R30 bug)
                h = 1.0 * 80.0
            elif r == 31: # Bil 29: Health education materials (2h x 24/yr)
                h = 24.0 * 2.0
            elif r == 32: # Bil 30: Staff training/mentoring (2h)
                h = max(12.0, train * 2.0) * 2.0
            elif r == 33: # Bil 32: Quarterly achievement meeting (8h x 4)
                h = 4.0 * 8.0
            elif r == 34: # Bil 33: Interagency committee JTPD/JPBD (4h x 2)
                h = 2.0 * 4.0
            elif r == 35: # Bil 34: JKN state technical meeting (8h x 3)
                h = 3.0 * 8.0
            elif r == 38: # Support Bil 35: Clinic audits (8h)
                h = max(1.0, audits if literal_case_mode else min(kk, max(2.0, audits))) * 8.0
            elif r == 39: # Support Bil 36: Budget ABM/MTR (32h)
                h = 32.0
            elif r == 40: # Support Bil 37: Asset management (32h, Cadre Nec=1 -> 0)
                h = 32.0
            elif r == 41: # Support Bil 38: District quality QA/ISO/EKSA (96h, Cadre Nec=2 -> 0.5)
                h = 96.0
            items_out.append((tp, h, w, it["desc"][:70]))

    elif unit == "NCDC":
        e = emp["NCDC"][pkd]
        meth_evali = e.get("R32", 0.0) + e.get("R33", 0.0)
        adv_episodes = e.get("R18", 0.0) + 0.65 * (e.get("R20", 0.0) + e.get("R23", 0.0) + e.get("R24", 0.0) + e.get("R29", 0.0) + e.get("R30", 0.0))
        if literal_case_mode:
            adv_episodes = e.get("R18", 0.0) + e.get("R20", 0.0) + e.get("R23", 0.0) + e.get("R24", 0.0) + e.get("R29", 0.0) + e.get("R30", 0.0)
        trainings = e.get("R16", 0.0)
        audits = max(kk, e.get("R14", 0.0) + e.get("R19", 0.0))
        va_cases = e.get("R31", 0.0)

        for it in comp["NCDC"]:
            r = it["row"]
            tp = "sup" if "support" in it["type"].lower() else "std"
            # Rows 21, 22, 23 had blank necessity in sheet: assign (3,2) to general planning/monitoring and (3,3) to Verbal Autopsy
            def_t, def_c = (3, 3) if r == 23 else (3, 2)
            w = weights_for_item(it["t_nec"], it["c_nec"], def_t, def_c)
            h = 0.0
            if r == 6:    # Methanol/EVALI cases (4h)
                h = meth_evali * 4.0
            elif r == 7:  # Outbreak verification/field (6h)
                h = max(0.0, round(meth_evali * 0.5)) * 6.0
            elif r == 8:  # Outbreak report (4h)
                h = max(0.0, round(meth_evali * 0.5)) * 4.0
            elif r == 9:  # Disaster PFA (8h)
                h = max(1.0, round(kk / 6.0)) * 8.0
            elif r == 10: # Physical advocacy/NHSI/cancer/mental/tobacco episodes (8h)
                h = adv_episodes * 8.0
            elif r == 11: # Technical reports (POL, POA, ABM, programme analyses) (6h)
                h = 6.0 * 6.0
            elif r == 12: # Webinars/online CME (4h)
                h = 4.0 * 4.0
            elif r == 13: # Staff/KOSPEN trainings & TOT (8h)
                h = trainings * 8.0
            elif r == 14: # Social media health ed verification (4h x 12)
                h = 12.0 * 4.0
            elif r == 15: # Module development (12h x 1)
                h = 1.0 * 12.0
            elif r == 16: # Quarterly NCD achievement meeting (8h x 4)
                h = 4.0 * 8.0
            elif r == 17: # Interagency / KOSPEN quarterly meeting (4h x 4)
                h = 4.0 * 4.0
            elif r == 18: # State JKN technical meeting (4h x 4, Nec=(2,1) -> 0)
                h = 4.0 * 4.0
            elif r == 19: # Support: Clinic NCD audits & supervision visits (6h)
                h = audits * 6.0
            elif r == 20: # Support: QA/research/KIK project (30h x 1)
                h = 1.0 * 30.0
            elif r == 21: # Planning NCD programme (4h/wk)
                h = 52.0 * 4.0
            elif r == 22: # Monitoring NCD programme (4h/wk)
                h = 52.0 * 4.0
            elif r == 23: # Verbal Autopsy (4h/mo or per VA session)
                h = max(12.0, va_cases) * 4.0
            items_out.append((tp, h, w, it["desc"][:70]))

    elif unit == "MCH":
        e = emp["MCH"][pkd]
        u5_morb_mort = e.get("R13", 0.0)
        u5_mtgs = e.get("R14", 0.0)
        mat_deaths = e.get("R15", 0.0)
        trainings = e.get("R17", 0.0)
        sup_visits = e.get("R21", 0.0)
        # Estimate actual under-5/stillbirth deaths (~22% of combined morbidity+mortality docs, min u5_mtgs)
        u5_deaths = u5_morb_mort if literal_case_mode else max(u5_mtgs, round(u5_morb_mort * 0.22))
        complex_mat_cases = max(6.0, round(kk * 1.1))  # ~1–2 complex non-citizen/high-risk cases per month scaled by KK network

        for it in comp["MCH"]:
            r = it["row"]
            tp = "sup" if "support" in it["type"].lower() else "std"
            w = weights_for_item(it["t_nec"], it["c_nec"])
            h = 0.0
            if r == 5:    # Maternal mortality review (25h)
                h = mat_deaths * 25.0
            elif r == 6:  # Under-5/stillbirth mortality review (25h)
                h = u5_deaths * 25.0
            elif r == 7:  # High-risk / complex maternal case review (19h)
                h = complex_mat_cases * 19.0
            elif r == 8:  # MCH Clinical / Programme Audit (15h)
                h = kk * 15.0
            elif r == 9:  # Corrective action follow-up (5h x 4/yr)
                h = max(4.0, round(kk * 0.6)) * 5.0
            elif r == 10: # Formal MCH Training (13h, biannual..up to 6/yr)
                h = min(max(2.0, round(trainings * 0.3)), 6.0) * 13.0
            elif r == 11: # Support: Technical consultation (3h x 12/yr)
                h = 12.0 * 3.0
            elif r == 12: # Direct clinical/outreach sessions (5h x 12/yr)
                h = 12.0 * 5.0
            elif r == 13: # Support: Programme planning (10h x 4)
                h = 4.0 * 10.0
            elif r == 14: # Support: Performance monitoring (10h x 4)
                h = 4.0 * 10.0
            elif r == 15: # Support: Data validation (5h x 2)
                h = 2.0 * 5.0
            elif r == 16: # Support: Reporting & returns (6h x 12)
                h = 12.0 * 6.0
            elif r == 17: # Support: Quality improvement (12h x 1)
                h = 1.0 * 12.0
            elif r == 18: # Support: Guideline/SOP implementation (5h x 2)
                h = 2.0 * 5.0
            elif r == 19: # Support: Interfacility & state coordination (10h x 2)
                h = 2.0 * 10.0
            elif r == 20: # Support: Technical meetings (8h x 4)
                h = 4.0 * 8.0
            elif r == 21: # Support: CPD (40h x 4 = 160h in raw template; 40h net of 56h AWT course deduction in harmonized!)
                h = 160.0 if literal_case_mode else 40.0
            elif r == 22: # Support: General PKD admin/financial (8h x 12)
                h = 12.0 * 8.0
            elif r == 23: # Support: ISO/Quality (6h x 4)
                h = 4.0 * 6.0
            elif r == 24: # Support: Interagency/official (3h x 4, Cadre Nec=1 -> 0)
                h = 4.0 * 3.0
            items_out.append((tp, h, w, it["desc"][:70]))

    elif unit == "TB_KUSTA":
        e = emp["TB_KUSTA"][pkd]
        for it in comp["TB_KUSTA"]:
            r = it["row"]
            tp = "sup" if "support" in it["type"].lower() else "std"
            w = weights_for_item(it["t_nec"], it["c_nec"])
            h = 0.0
            if r == 6:    h = e.get("R13", 0.0) * 0.5     # Case review/validation (0.5h)
            elif r == 7:  h = e.get("R14", 0.0) * 1.0     # Supervise case investigation (1.0h)
            elif r == 8:  h = e.get("R15", 0.0) * 0.33    # e-Notifikasi registration (0.33h, Nec=(3,1)->0)
            elif r == 9:  h = e.get("R16", 0.0) * 48.0    # Outbreaks / MDR-TB (48h)
            elif r == 10: h = e.get("R17", 0.0) * 4.0     # Contact investigation (4.0h)
            elif r == 11: h = e.get("R19", 0.0) * 3.0     # TB deaths (3.0h)
            elif r == 12: h = e.get("R20", 0.0) * 1.0     # DOTS monitoring (1.0h)
            elif r == 13: h = e.get("R22", 0.0) * 2.0     # Treatment progress & sputum conversion (2.0h)
            elif r == 14: h = e.get("R23", 0.0) * 24.0    # Training/courses (24h)
            elif r == 15: h = e.get("R24", 0.0) * 8.0     # Support: PR1 & PR2 audits (8h)
            elif r == 16: h = e.get("R25", 0.0) * 72.0    # High-risk outreach (72h)
            elif r == 17: h = e.get("R26", 0.0) * 58.0    # UPX screening (58h)
            elif r == 18: h = e.get("R27", 0.0) * 8.0     # HCW TB cases (8h)
            elif r == 19: h = e.get("R28", 0.0) * 2.0     # LTBI cases (2h)
            elif r == 20: h = 4.0 * 4.0                   # Technical reports (4/yr x 4h)
            elif r == 21: h = 2.0 * 8.0                   # District TB Risk Profile (2/yr x 8h)
            elif r == 22: h = 4.0 * 8.0                   # District/interagency coordination (4/yr x 8h)
            elif r == 23: h = 1.0 * 24.0                  # Preparedness plan review (24h)
            elif r == 24: h = 1.0 * 5.0                   # Tabletop simulation (5h)
            elif r == 25: h = 6.0 * 3.0                   # Health talks (6/yr x 3h)
            elif r == 26: h = 2.0 * 8.0                   # Health ed materials (2/yr x 8h)
            elif r == 27: h = 4.0 * 8.0                   # Quarterly performance review (4/yr x 8h)
            elif r == 28: h = 3.0 * 8.0                   # State JKN meetings (3/yr x 8h)
            elif r == 29: h = 1.0 * 3.0                   # Support: Budget (3h)
            elif r == 30: h = 1.0 * 3.0                   # Support: Asset (3h, Nec=(3,1)->0)
            elif r == 31: h = 2.0 * 5.0                   # Support: Quality initiatives (2 x 5h)
            items_out.append((tp, h, w, it["desc"][:70]))

    elif unit == "UPKA":
        e = emp["UPKA"][pkd]
        sispaa = e.get("R14", 0.0)
        sirim = e.get("R15", 0.0)
        int_aud = max(1.0, e.get("R16", 0.0))
        qa_proj = max(1.0, e.get("R20", 0.0))
        oa_prog = e.get("R21", 0.0)
        res_proj = max(1.0, e.get("R22", 0.0))
        q_train = max(1.0, e.get("R13", 0.0))
        mo_est = round(kk * 3.2)  # approx district MO logbooks audited biannually (co-sampled)

        for it in comp["UPKA"]:
            r = it["row"]
            tp = "sup" if "support" in it["type"].lower() else "std"
            w = weights_for_item(it["t_nec"], it["c_nec"])
            st = it["std_hrs"] or 0.0
            h = 0.0
            if r == 3:    h = 1.0 * st                            # ABM
            elif r == 4:  h = 4.0 * st                            # KPI PRE quarterly
            elif r == 5:  h = 4.0 * st                            # KPI POST quarterly
            elif r == 6:  h = (1.0 if sirim > 0 else 0.5) * st    # SIRIM prep
            elif r == 7:  h = (max(2.0, sirim) if sirim > 0 else 0.0) * st  # SIRIM audit days
            elif r == 8:  h = (1.0 if sirim > 0 else 0.0) * st    # SIRIM report
            elif r == 9:  h = int_aud * st                        # Internal audit prep
            elif r == 10: h = (int_aud * 2.0) * st                # Internal audit days
            elif r == 11: h = int_aud * st                        # Internal audit report
            elif r == 12: h = 2.0 * st                            # EKSA prep biannual
            elif r == 13: h = 2.0 * st                            # EKSA audit days
            elif r == 14: h = 1.0 * st                            # EKSA report
            elif r == 15: h = 1.0 * st                            # Star Rating prep
            elif r == 16: h = 2.0 * st                            # Star Rating audit days
            elif r == 17: h = 1.0 * st                            # Star Rating report
            elif r == 18: h = min(6.0, q_train) * st              # Innovation/QA/KIK courses
            elif r == 19: h = (qa_proj * 4.0) * st                # QA/KIK projects monitored quarterly
            elif r == 20: h = (mo_est if literal_case_mode else max(8.0, kk * 1.5)) * st  # MyCPD MO logbooks
            elif r == 21: h = 2.0 * st                            # MyCPD intervention reports
            elif r == 22: h = 2.0 * st                            # MyCPD monitoring
            elif r == 23:                                         # Clinical/medicolegal complaint investigations (5.0h)
                clin_comp = sispaa if literal_case_mode else max(3.0, round(sispaa * 0.30))
                h = clin_comp * st
            elif r == 24: h = 26.0 * st                           # Biweekly SISPAA trend analysis (3.1h x 26)
            elif r == 25: h = max(1.0, e.get("R18", 1.0)) * st    # Annual Training Operational Plan
            elif r == 26: h = 1.0 * st                            # Training effectiveness report
            elif r == 27: h = (res_proj * 2.0) * st               # Research monitoring
            elif r == 28: h = 4.0 * st                            # MO placement/replacement meetings
            elif r == 29: h = (kk * 3.0) * st                     # IR notifications assessed
            elif r == 30: h = max(3.0, round(kk * 0.8)) * st      # IR investigations
            elif r == 31: h = max(2.0, round(kk * 0.5)) * st      # Clinical RCAs
            elif r == 32: h = oa_prog * st                        # Orang Asli health programmes
            elif r == 33: h = 6.0 * st                            # Support: Interagency liaison
            elif r == 34: h = 4.0 * st                            # Support: District Development Plan quarterly
            elif r == 35: h = 4.0 * st                            # Support: CGSO security quarterly
            elif r == 36: h = 1.0 * st                            # Support: PKD Annual Report
            elif r == 37: h = 2.0 * st                            # Support: MyPortfolio & SKU biannual
            items_out.append((tp, h, w, it["desc"][:70]))

    elif unit == "PRIMER":
        e = emp["PRIMER"][pkd]
        # Primer sheet has prototype counts L calibrated to a 9-KK district
        for it in comp["PRIMER"]:
            r = it["row"]
            tp = "sup" if "support" in it["type"].lower() else "std"
            w = weights_for_item(it["t_nec"], it["c_nec"])
            st = it["std_hrs"] or 0.0
            base_l = float(it["dummy_n"] or 1.0)
            freq = it["freq"].lower()
            f_mult = 4.0 if "quarter" in freq and base_l == 1.0 else (2.0 if "semi" in freq and base_l == 1.0 else 1.0)
            if 15 <= r <= 31 or r == 35:
                # Clinic-proportional audits, reports & supervisions (base_l = 9 KKs in template)
                if literal_case_mode and r == 15:
                    n_act = max(kk, e.get("R13", kk))
                else:
                    n_act = base_l * kk_ratio
                h = n_act * st
            elif r == 32:
                h = max(4.0, round(base_l * kk_ratio)) * st
            else:
                h = (base_l * f_mult) * st
            items_out.append((tp, h, w, it["desc"][:70]))

    elif unit == "VEKTOR":
        e = emp["VEKTOR"][pkd]
        alerts = e.get("R13", 0.0)
        reg_dengue = e.get("R14", 0.0)
        deaths_d = e.get("R15", 0.0)
        outb_d = e.get("R17", 0.0)
        mal_cases = e.get("R18", 0.0)
        mal_outb = e.get("R19", 0.0)
        fil_cases = e.get("R23", 0.0)
        prev_loc = e.get("R27", 12.0)

        simple_d_outb = round(outb_d * 0.85)
        hotspot_d_outb = max(0.0, outb_d - simple_d_outb)

        for it in comp["VEKTOR"]:
            r = it["row"]
            tp = "sup" if "support" in it["type"].lower() else "std"
            w = weights_for_item(it["t_nec"], it["c_nec"])
            st = it["std_hrs"] or 0.0
            h = 0.0
            if r == 4:    # Passive surveillance notification review (0.3186h)
                # Literal per-notification vs Harmonized (2024 10-min e-Notifikasi alert standard or weekly batch; wait: 0.3186h = 19.1 min if applied ONLY when combined with Row 8? No: Row 4 is passive surveillance review & Row 8 is case verification!)
                h = alerts * st if literal_case_mode else (52.0 * st * max(1.0, alerts / 1000.0))
            elif r == 5:  # Active surveillance BFMP/NBS weekly
                h = 52.0 * st
            elif r == 6:  # Weekly epid review report
                h = 52.0 * st
            elif r == 7:  # Dengue prevention priority 1/2/3 weekly
                h = max(prev_loc, 52.0) * st
            elif r == 8:  # Case verification (reg or discard) (1.2569h, Weekly in Col J)
                h = (alerts + mal_cases + fil_cases) * st if literal_case_mode else (alerts * (1.0 / 6.0) + (mal_cases + fil_cases) * st)
            elif r == 9:  # Simple case investigation review (1.2778h, Weekly in Col J)
                h = (reg_dengue + mal_cases + fil_cases) * st if literal_case_mode else (reg_dengue * (1.0 / 6.0) + (mal_cases + fil_cases) * 4.0)
            elif r == 10: # Complex/severe/ICU/mortality case review (1.0833h / case or 16h mortality)
                h = max(12.0, deaths_d * 6.0 + round(reg_dengue * 0.03)) * st + deaths_d * 12.0
            elif r == 11: # Sporadic endemic control planning (1.0h, Weekly in Col J, Cadre Nec=2)
                h = reg_dengue * st if literal_case_mode else (reg_dengue * (1.0 / 6.0) + 52.0 * st)
            elif r == 12: # Sporadic elimination control planning (Malaria/Filariasis)
                h = (mal_cases + fil_cases) * st
            elif 13 <= r <= 19: # Simple dengue outbreak response (total ~29.6h/outbreak)
                h = simple_d_outb * st
            elif 20 <= r <= 26: # Hotspot/large dengue outbreak response
                # Note Row 21 has 1.17h instead of 22h -> add 22h field investigation for hotspot too if literal, or as-written
                h = hotspot_d_outb * (22.0 if (r == 21 and not literal_case_mode) else st)
            elif 27 <= r <= 33: # Malaria/Filariasis outbreak response
                h = mal_outb * st
            elif r == 34: h = max(4.0, round(kk * 0.6)) * st      # GORO Mega / KOMBED / Duta Malaria
            elif r == 35: h = 6.0 * st                            # Technical reports
            elif r == 36: h = 12.0 * st                           # Data review
            elif r == 37: h = 4.0 * st                            # Quarterly KPI review
            elif r == 38: h = 12.0 * st                           # Monthly trend analysis
            elif r == 39: h = 4.0 * st                            # Quarterly risk assessment
            elif r == 40: h = 1.0 * st                            # District Risk Profile/Dossier
            elif r == 41: h = 4.0 * st                            # KK/Hosp/Lab meeting
            elif r == 42: h = 4.0 * st                            # Interagency coordination
            elif r == 43: h = max(12.0, round(kk * 2.0)) * st     # Technical consultation
            elif r == 44: h = 2.0 * st                            # Preparedness planning
            elif r == 45: h = 1.0 * st                            # Simulation/tabletop
            elif r == 46: h = 6.0 * st                            # Interagency talks
            elif r == 47: h = 12.0 * st                           # Community talks
            elif r == 48: h = 4.0 * st                            # Staff training/CME
            elif r == 49: h = 2.0 * st                            # Health ed materials
            elif r == 50: h = 4.0 * st                            # Quarterly achievement meeting
            elif r == 51: h = 4.0 * st                            # JTPD/JPBD quarterly
            elif r == 52: h = 3.0 * st                            # JKN technical meeting
            elif r == 53: h = 2.0 * st                            # Support: ABM/MTR
            elif r == 54: h = 4.0 * st                            # Support: Asset/stock
            elif r == 55: h = 4.0 * st                            # Support: Quality QA/ISO
            elif r == 56: h = 4.0 * st                            # Support: Equipment maintenance
            elif r == 57: h = max(2.0, round(kk * 0.5)) * st      # Support: Audits
            elif r == 58: h = (12.0 * max(10.0, kk * 2.0)) * st   # Support: HR management (monthly per staff/batch)
            items_out.append((tp, h, w, it["desc"][:70]))

    elif unit == "HIVSTD":
        # Scale routine HIV/STD/Hep C case reviews by district's share of Perak 2024 CDC registered cases
        cdc_reg = emp["CDC"][pkd].get("R15", 500.0)
        burden_scale = max(0.45, min(2.8, cdc_reg / 745.0))  # mean PKD CDC reg = 8939/12 = 745
        for it in comp["HIVSTD"]:
            r = it["row"]
            tp = "sup" if "support" in it["type"].lower() else "std"
            # Blank necessity on R8 (Prostar IPTA), R12 (HIV complaint/delay), R27-28 (large outbreak)
            def_t, def_c = (3, 3) if r == 12 else ((3, 2) if r == 8 else (1, 1))
            w = weights_for_item(it["t_nec"], it["c_nec"], def_t, def_c)
            st = it["std_hrs"] or 0.0
            n_l = float(it["dummy_n"] or 1.0)
            freq = it["freq"].lower()
            f_mult = 52.0 if "week" in freq else (12.0 if "month" in freq else (4.0 if "quarter" in freq else 1.0))
            if 15 <= r <= 35:
                # Outbreak rows: template wrote J='Weekly' L=1 while F='Yearly'!
                if literal_case_mode:
                    h = f_mult * n_l * st  # Exposes the 156 outbreaks/yr template bug!
                else:
                    h = 0.0  # Realistic 2024 HIV/STD outbreaks = 0
            elif r in (4, 9, 10, 11, 13):
                # Burden-scaled weekly/monthly case verification, NAR, STD, screenings
                h = (f_mult * n_l * burden_scale) * st
            elif r == 56:
                # Clinic HIV/STD/HepC/PMTCT/Methadone audits across KKs
                h = max(2.0, round(kk * 0.5)) * st
            else:
                # Note for Quarterly rows where L=4 already (R7, R39, R50), avoid 4x4=16!
                eff_n = n_l if ("quarter" in freq and n_l >= 4.0) else (f_mult * n_l)
                h = eff_n * st
            items_out.append((tp, h, w, it["desc"][:70]))

    return items_out

# Run across all 12 PKDs, 8 COMPILED units, 4 necessity tiers, 2 modes (Harmonized vs Literal), and 3 AWTs
MATCHED_7 = ["PRIMER", "NCDC", "VEKTOR", "UPKA", "TB_KUSTA", "CDC", "MCH"]
OMITTED_2 = ["PKS", "KPAS"]

rows_res = []
for pkd in PKDS:
    for u in MATCHED_7 + ["HIVSTD"]:
        for mode_name, lit in [("Harmonized", False), ("Literal", True)]:
            items = eval_unit_pkd_hours(u, pkd, literal_case_mode=lit)
            for tier in ["unadj", "min_gate", "mult", "core33"]:
                std_h = sum(h * w[tier] for tp, h, w, _ in items if tp == "std")
                sup_h = sum(h * w[tier] for tp, h, w, _ in items if tp == "sup")
                for awt in [1600.0, 1624.0, 1656.0]:
                    req, hsa, caf, cas_pct = compute_wisn_from_hours(std_h, sup_h, awt)
                    rows_res.append({
                        "pkd": pkd, "unit": u, "mode": mode_name, "tier": tier,
                        "awt": int(awt), "std_h": std_h, "sup_h": sup_h,
                        "hsa": hsa, "caf": caf, "cas_pct": cas_pct, "req": req
                    })

df_sim = pd.DataFrame(rows_res)
df_sim.to_csv(os.path.join(OUT_DIR, "compiled_pkd_sensitivity_all.csv"), index=False)

# Print comprehensive comparison at AWT = 1,600h (and 1,656h totals)
print("=== UNIT-LEVEL CROSS-VALIDATION & SENSITIVITY @ AWT = 1,600 HRS/YR (12 PKDs SUM) ===")
b1600 = base_df.groupby("unit").agg(Base_1600=("req", "sum"), Base_1656=("req_1656", "sum"), Actual_24=("act24", "sum"))

piv_h = df_sim[(df_sim["awt"] == 1600) & (df_sim["mode"] == "Harmonized")].pivot_table(
    index="unit", columns="tier", values="req", aggfunc="sum"
)[["unadj", "min_gate", "mult", "core33"]]
piv_h.columns = ["S1_Unadj_1600", "S2_CadreMin_1600", "S3_CombinedMult_1600", "S4_StrictCore33_1600"]

piv_lit = df_sim[(df_sim["awt"] == 1600) & (df_sim["mode"] == "Literal") & (df_sim["tier"] == "unadj")].groupby("unit")["req"].sum().rename("S1_Literal_Stress_1600")

comp_tbl = b1600.reindex(MATCHED_7 + OMITTED_2 + ["HIVSTD"]).join(piv_h).join(piv_lit)
print(comp_tbl.round(2).to_string())

print("\n=== STATEWIDE AGGREGATE SENSITIVITY SUMMARY (@ 1,600h and @ 1,656h) ===")
for awt_v, b_col in [(1600, "req"), (1656, "req_1656")]:
    b_m7 = base_df[base_df["unit"].isin(MATCHED_7)][b_col].sum()
    b_o2 = base_df[base_df["unit"].isin(OMITTED_2)][b_col].sum()
    b_all9 = base_df[b_col].sum()
    act_m7 = base_df[base_df["unit"].isin(MATCHED_7)]["act24"].sum()
    act_all9 = base_df["act24"].sum()

    sub = df_sim[(df_sim["awt"] == awt_v) & (df_sim["mode"] == "Harmonized")]
    s_m7 = sub[sub["unit"].isin(MATCHED_7)].groupby("tier")["req"].sum()
    s_hiv = sub[sub["unit"] == "HIVSTD"].groupby("tier")["req"].sum()
    lit_m7 = df_sim[(df_sim["awt"] == awt_v) & (df_sim["mode"] == "Literal") & (df_sim["tier"] == "unadj") & (df_sim["unit"].isin(MATCHED_7))]["req"].sum()

    print(f"\n--- AWT = {awt_v} hrs/yr ---")
    print(f"7 Matched Units (Act={act_m7:.2f}): Baseline24={b_m7:.2f} | S1_Literal={lit_m7:.2f} | S1_Unadj={s_m7['unadj']:.2f} | S2_CadreMin={s_m7['min_gate']:.2f} | S3_CombMult={s_m7['mult']:.2f} | S4_Core33={s_m7['core33']:.2f}")
    print(f"9 Core Units (+PKS & KPAS={b_o2:.2f}, Act={act_all9:.2f}): Baseline24={b_all9:.2f} | S1_Unadj={s_m7['unadj']+b_o2:.2f} | S2_CadreMin={s_m7['min_gate']+b_o2:.2f} | S3_CombMult={s_m7['mult']+b_o2:.2f} | S4_Core33={s_m7['core33']+b_o2:.2f}")
    print(f"10 Units (+PKS, KPAS & HIV/STD): S1_Unadj={s_m7['unadj']+b_o2+s_hiv['unadj']:.2f} (HIV={s_hiv['unadj']:.2f}) | S2_CadreMin={s_m7['min_gate']+b_o2+s_hiv['min_gate']:.2f} (HIV={s_hiv['min_gate']:.2f}) | S3_CombMult={s_m7['mult']+b_o2+s_hiv['mult']:.2f} (HIV={s_hiv['mult']:.2f})")
