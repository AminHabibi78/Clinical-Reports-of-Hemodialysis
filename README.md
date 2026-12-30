# Dialysis-CDSS
The  Clinical Decision Support System (CDSS) for Hemodialysis Management provides rigorous clinical pharmacology and nephrology principles (congruent with KDIGO guidelines and UpTodate). An algorithmic, rule-based **Clinical Decision Support System (CDSS)** developed in Python to streamline the longitudinal therapeutic management of patients undergoing maintenance hemodialysis (HD). 

A rule-based **Clinical Decision Support System** for maintenance hemodialysis. It reads a monthly laboratory and medication workbook, applies transparent titration rules, and writes:

- `Dialysis_CDSS_Output.xlsx` — full audit (`CDSS_Output`), narrative notes (`Patient_Clinical_Reports`), and a short table (`Treatment_Summary`)
- `Dialysis_CDSS_Reports.docx` — one physician-style note per patient
- `Dialysis_Treatment_Summary.xlsx` — the same short table plus a `Note` sheet


## What it covers

1. **Anemia and iron** — hemoglobin change, Eprex (epoetin alfa) weekly titration, and an IV iron ampoule plan. ESA is started only when the current weekly dose is missing and Hb is ≤10 g/dL. Weekly Eprex totals can include 10000 IU vials. Hypophosphatemia is flagged only for ferric carboxymaltose and ferric derisomaltose, not for iron sucrose or ferric gluconate.
2. **CKD-MBD** — phosphate binders, active vitamin D, and cinacalcet.
   - iPTH target is **2–9×** the laboratory upper limit (`iPTH_ULN`), not a fixed pg/mL range.
   - Sevelamer ceiling is **9 tabs/day** (800 mg). Calcium carbonate ceiling as a phosphate binder is **6 tabs/day**; supplementation for hypocalcemia follows the OTC range (up to 4 g/day carbonate, away from meals). Calcium carbonate is not increased once corrected calcium is above 9.5 mg/dL.
   - **Calcium carbonate as a phosphate binder in hyperphosphatemia (500 mg tablets ≈ 200 mg elemental Ca each):** give **with meals**, start low (500 mg three times daily = 3 tabs/day), titrate every **2–3 weeks** to the target phosphate, usual range 1250–3750 mg/day carbonate, **do not exceed 3750 mg/day carbonate (1500 mg/day elemental Ca)**, and keep **total elemental calcium from diet + binders ≤2000 mg/day**. If hypercalcemia develops, stop/reduce calcium and consider a non-calcium binder; do not give additional calcium supplements.
- **Calcium carbonate for hypocalcemia (calcium supplementation, OTC labeling, 500 mg tablets ≈ 200 mg elemental Ca each):** give **away from meals** (food reduces absorption), **500 mg to 4 g/day carbonate (200 mg to 1.6 g/day elemental Ca) in 1–3 divided doses**. The 3750 mg/day binder ceiling does **not** apply to supplementation. Recommended elemental calcium intake from diet + supplement if needed is about **1.2 g/day** (1–1.2 g/day in other adults), preferably from dietary sources. If both hypocalcemia and hyperphosphatemia are present, binder doses are taken with meals and any additional supplement doses are taken away from meals.
   - “Maximal phosphate lowering” means sevelamer is already ≥9 tabs/day **and** calcium carbonate is at its calcium-specific ceiling. Cinacalcet is not added for phosphate control before that ceiling is reached.
   - **Calcitriol** is recorded as **mcg per hemodialysis session** (steps 0.25, 0.5, 0.75, 1, 1.5, 2; ceiling 2). A blank cell is unknown, not zero. Zero means not prescribed. The dose is increased only when corrected calcium and phosphate are both known, phosphate is ≤5.5 mg/dL, corrected calcium is ≤9.5 mg/dL, and corrected Ca × P is ≤55.
   - **Cinacalcet** is a daily dose only (30, 60, 90, or 180 mg). A blank cell is unknown, not zero. Zero means not prescribed. It is not started while calcium is low, and 180 mg/day is not increased further.
3. **Volume and dialysis prescription** — interdialytic weight gain, ultrafiltration rate, dialysate sodium suggestion, and potassium bath (including digoxin and RAAS-blocker cautions). There is **no dialysate-calcium column**.
4. **Time on dialysis and phosphate** — `Dialysis_Duration_Hours` is the length of **one** session. Weekly hours = duration × `Dialysis_Sessions_per_week` (default 3 if the session count is blank). If phosphate is >5.5 mg/dL **and** weekly time is under 12 hours, the note prefers more sessions toward at least 12 h/week before relying on binders alone. Three 4-hour sessions remove about 900 mg of phosphorus.

5. **Dialysis adequacy** — spKt/V is recalculated with the Daugirdas second-generation formula from pre/post BUN, session hours, and pre/post weights. A post-dialysis BUN at or above the pre-dialysis BUN is rejected (blank Kt/V with a flag) instead of producing a negative Kt/V. The per-session target depends on frequency: **≥1.2 for 3 or more sessions/week**, **≥1.8 for 2 sessions/week** (blank frequency is treated as 3). If the recalculated spKt/V falls **below 0.8**, the adequacy text is marked critical and explicitly recommends escalating to **4 dialysis sessions per week** (plus review of access, blood flow and dialyzer). `Pre_HD_Weight` has no silent 60 kg default: if it is blank the adequacy inputs are flagged, Kt/V falls back to an entered value (source marked `entered`), and weight-based outputs stay blank.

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
| `Dry_Weight`| Target dry weight | kg |
| `Pre_HD_Weight`| Pre-dialysis weight | kg |
| `Hb`| Current hemoglobin | g/dL |
| `Prev_Hb`| Previous hemoglobin | g/dL |
| `Ferritin`| Ferritin | ng/mL |
| `TSAT`| Transferrin saturation | % |
| `Total_Ca`| Total calcium | mg/dL |
| `Albumin`| Albumin (used for corrected calcium) | g/dL |
| `Phosphate`| Phosphate | mg/dL |
| `Prev_Phosphate` | Previous phosphate | mg/dL |
| `iPTH`| Intact PTH | pg/mL |
| `iPTH_ULN`| Assay upper limit of normal | pg/mL |
| `Prev_iPTH`| Previous iPTH | pg/mL |
| `Potassium`| Serum potassium | mEq/L |
| `Serum_Na`| Serum sodium | mEq/L |
| `Dialysate_K`| Current potassium bath | mEq/L |
| `Dialysate_Na`| Current dialysate sodium | mEq/L |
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

### Sodium gradient rule (dialysate Na vs serum Na)
- **Continue current setting** is only suggested when the gradient (dialysate Na − serum Na) is within the **normal 0 to +3 mEq/L**.
- **Gradient > +5 mEq/L:** do not continue; lower dialysate Na toward 136–138 mEq/L (post-HD thirst, high IDWG).
- **Gradient < −3 mEq/L:** do not continue; raise dialysate Na toward 138–140 mEq/L (or serum Na − 2) to avoid cramps and intradialytic hypotension.
- New numeric column **Recommended_Dialysate_Na**: keeps current dialysate Na when gradient is within −3 to +3 mEq/L; otherwise proposes serum Na + 1.5 mEq/L (target middle of normal 0 to +3), rounded to 0.5 and capped 136–145 mEq/L.
