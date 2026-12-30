# Dialysis-CDSS
The  Clinical Decision Support System (CDSS) for Hemodialysis Management provides rigorous clinical pharmacology and nephrology principles (congruent with KDIGO guidelines and UpTOdate). An algorithmic, rule-based **Clinical Decision Support System (CDSS)** developed in Python to streamline the longitudinal therapeutic management of patients undergoing maintenance hemodialysis (HD). 

A rule-based **Clinical Decision Support System** for maintenance hemodialysis. It reads a monthly laboratory and medication workbook, applies transparent titration rules, and writes:

- `Dialysis_CDSS_Output.xlsx` — full audit (`CDSS_Output`), narrative notes (`Patient_Clinical_Reports`), and a short table (`Treatment_Summary`)
- `Dialysis_CDSS_Reports.docx` — one physician-style note per patient
- `Dialysis_Treatment_Summary.xlsx` — the same short table plus a `Note` sheet


## What it covers

1. **Anemia and iron** — hemoglobin change, Eprex (epoetin alfa) weekly titration, and an IV iron ampoule plan. ESA is started only when the current weekly dose is missing and Hb is ≤10 g/dL. Weekly Eprex totals can include 10000 IU vials. Hypophosphatemia is flagged only for ferric carboxymaltose and ferric derisomaltose, not for iron sucrose or ferric gluconate.
2. **CKD-MBD** — phosphate binders, active vitamin D, and cinacalcet.
   - iPTH target is **2–9×** the laboratory upper limit (`iPTH_ULN`), not a fixed pg/mL range.
   - Sevelamer ceiling is **9 tabs/day** (800 mg). Calcium carbonate ceiling for hypocalcemia is **6 tabs/day**. Calcium carbonate is not increased once corrected calcium is above 9.5 mg/dL.
   - “Maximal phosphate lowering” means sevelamer is already ≥9 tabs/day **and** calcium carbonate is at its calcium-specific ceiling. Cinacalcet is not added for phosphate control before that ceiling is reached.
   - **Calcitriol** is recorded as **mcg per hemodialysis session** (steps 0.25, 0.5, 0.75, 1, 1.5, 2; ceiling 2). A blank cell is unknown, not zero. Zero means not prescribed. The dose is increased only when corrected calcium and phosphate are both known, phosphate is ≤5.5 mg/dL, corrected calcium is ≤9.5 mg/dL, and corrected Ca × P is ≤55.
   - **Cinacalcet** is a daily dose only (30, 60, 90, or 180 mg). A blank cell is unknown, not zero. Zero means not prescribed. It is not started while calcium is low, and 180 mg/day is not increased further.
3. **Volume and dialysis prescription** — interdialytic weight gain, ultrafiltration rate, dialysate sodium suggestion, and potassium bath (including digoxin and RAAS-blocker cautions). There is **no dialysate-calcium column**.
4. **Time on dialysis and phosphate** — `Dialysis_Duration_Hours` is the length of **one** session. Weekly hours = duration × `Dialysis_Sessions_per_week` (default 3 if the session count is blank). If phosphate is >5.5 mg/dL **and** weekly time is under 12 hours, the note prefers more sessions toward at least 12 h/week before relying on binders alone. Three 4-hour sessions remove about 900 mg of phosphorus.

5. **Dialysis adequacy** — spKt/V is recalculated with the Daugirdas second-generation formula from pre/post BUN, session hours, and pre/post weights. A post-dialysis BUN at or above the pre-dialysis BUN is rejected (blank Kt/V with a flag) instead of producing a negative Kt/V. The per-session target depends on frequency: **≥1.2 for 3 or more sessions/week**, **≥1.8 for 2 sessions/week** (blank frequency is treated as 3). `Pre_HD_Weight` has no silent 60 kg default: if it is blank the adequacy inputs are flagged, Kt/V falls back to an entered value (source marked `entered`), and weight-based outputs stay blank.

   Two derived adequacy indices are also reported:
   - **eKt/V** (equilibrated) = spKt/V − 0.6 × spKt/V / t + 0.03 (Daugirdas 2010), correcting for post-dialysis urea rebound.
   - **stdKt/V** (weekly standard Kt/V) = (10080·a/t) / (a/eKt/V + 10080/(N·t) − 1), where a = 1 − exp(−eKt/V), t = session minutes, N = sessions/week (Leypoldt/Daugirdas; no residual kidney urea clearance), with the KDOQI 2015 target of **≥2.3**. This simplified form does not include residual kidney urea clearance, so patients with residual urine output have a slightly higher true stdKt/V than the reported value.

Missing critical values are flagged. The engine does not silently treat a missing calcitriol or cinacalcet dose as zero.

## Usage

Place `Dialysis_CDSS_Input.xlsx` next to the script (or on the Desktop or in Downloads), then run:

```bash
python dialysis_cdss.py
```

The workbook must contain a sheet named `Input_Data` or `Patient_Data`. A two-row header is accepted: a group-label row (Identification, Lab Test, …) followed by the real column names.

## Input columns

Headers may use the short name or the unit-suffixed alias. Units below are the ones the rules expect.

| Column | Meaning | Unit |
| :--- | :--- | :--- |
| `Patient_ID` | Medical record number (kept in the full audit and Word note; omitted from the short summary) | text |
| `Patient_Name` | Patient name | text |
| `Dry_Weight` / `Dry_Weight_kg` | Target dry weight | kg |
| `Pre_HD_Weight` / `Pre_HD_Weight_kg` | Pre-dialysis weight | kg |
| `Hb` / `Hb_g_dL` | Current hemoglobin | g/dL |
| `Prev_Hb` / `Prev_Hb_g_dL` | Previous hemoglobin | g/dL |
| `Ferritin` / `Ferritin_ng_mL` | Ferritin | ng/mL |
| `TSAT` / `TSAT_percent` | Transferrin saturation | % |
| `Total_Ca` / `Total_Ca_mg_dL` | Total calcium | mg/dL |
| `Albumin` / `Albumin_g_dL` | Albumin (used for corrected calcium) | g/dL |
| `Phosphate` / `Phosphate_mg_dL` | Phosphate | mg/dL |
| `Prev_Phosphate` | Previous phosphate | mg/dL |
| `iPTH` / `iPTH_pg_mL` | Intact PTH | pg/mL |
| `iPTH_ULN` | Assay upper limit of normal | pg/mL |
| `Prev_iPTH` | Previous iPTH | pg/mL |
| `Potassium` / `Potassium_mEq_L` | Serum potassium | mEq/L |
| `Serum_Na` | Serum sodium | mEq/L |
| `Dialysate_K` / `Dialysate_K_mEq_L` | Current potassium bath | mEq/L |
| `Dialysate_Na` / `Dialysate_Na_mEq_L` | Current dialysate sodium | mEq/L |
| `Dialysis_Duration_Hours` | Length of one session, not the weekly total | h |
| `Dialysis_Sessions_per_week` | Sessions per week (blank defaults to 3) | count |
| `Kt_V` | Single-pool Kt/V | — |
| `Current_Eprex_Dose_IU_week` | Current Eprex dose | IU/week |
| `Iron_Product` | sucrose, ferric gluconate, ferric carboxymaltose, or ferric derisomaltose | text |
| `Current_Iron_Dose_mg_week` | Current IV iron | mg/week |
| `Iron_Ampoule_Dose_mg` | Ampoule size used to count vials | mg |
| `Current_Ca_Carbonate_Tabs_day` | Calcium carbonate | tabs/day |
| `Current_Sevelamer_Tabs_day` | Sevelamer 800 mg | tabs/day |
| `Current_Calcitriol_mcg` | Calcitriol per HD session. Blank = unknown. 0 = not prescribed | mcg/session |
| `Current_Cinacalcet_mg_day` | Cinacalcet once daily. Blank = unknown. 0 = not prescribed | mg/day |
| `Takes_Digoxin` | Digoxin yes/no | — |
| `Takes_RAAS` | ACE inhibitor, ARB, or ARNI yes/no | — |
| `Residual_Urine_Volume_mL_24h` | Residual urine | mL/24 h |
| `IntraHD_Fluid_Intake_mL` | Fluid taken during the session | mL |
| `Days_On_Aluminum` | Days on an aluminum binder | days |

## Disclaimer
Dialysis-CDSS is an assistive audit for licensed clinicians. It does not replace judgment about acute illness (bleeding, hemolysis, sepsis, access failure) and it does not itself prescribe.
Dialysis-CDSS is an assistive audit for licensed clinicians. It does not replace judgment about acute illness (bleeding, hemolysis, sepsis, access failure) and it does not itself prescribe.
