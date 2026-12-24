The  Clinical Decision Support System (CDSS) for Hemodialysis Management provides rigorous clinical pharmacology and nephrology principles (congruent with KDIGO guidelines). An algorithmic, rule-based **Clinical Decision Support System (CDSS)** developed in Python to streamline the longitudinal therapeutic management of patients undergoing maintenance hemodialysis (HD). 

Dialysis-CDSS ingests monthly multi-analyte laboratory profiles and biometric metrics, executes evidence-based clinical titration logic (KDIGO 2017/2021 Clinical Practice Guidelines), and autonomously compiles **structured analytical Excel audits** alongside **comprehensive, physician-ready Word reports (`.docx`)** with individual patient narratives.


# Clinical Overview & Key Challenges in ESRD Management

Patients with End-Stage Renal Disease (ESRD) on maintenance hemodialysis present complex, interconnected pathophysiological derangements. Monthly nephrology rounds require simultaneously synthesizing dozens of biomarkers across multiple homeostatic axes:
1. **Renal Anemia & Iron Homeostasis** (Hb fluctuations, functional iron deficiency, ESA hyporesponsiveness).
2. **Chronic Kidney Disease–Mineral and Bone Disorder (CKD-MBD)** (Calcium, Phosphate, Calcium-Phosphate product, Secondary Hyperparathyroidism).
3. **Cardiovascular & Volume Homeostasis** (Dry weight discrepancies, ultrafiltration rates, interdialytic weight gain, hemodynamic stability).
4. **Dyselectrolytemia & Acid-Base Balance** (Hyperkalemia/hypokalemia, dialysate potassium/sodium prescription).

Manual calculation and dosage titration are labor-intensive and susceptible to cognitive overload and omission errors. **Dialysis-CDSS** bridges the gap between raw laboratory informatics and bedside actionability through transparent, deterministic algorithmic workflows.


Dialysis_CDSS_Input_v3.xlsx
         │
         ▼
 ┌──────────────────────────────────────┐
 │  Ingestion & Normalization Engine    │
 │  - Unit-suffix aliasing              │
 │  - Typo / extreme value guardrails   │
 └──────────────────┬───────────────────┘
                    │
         ▼
 ┌──────────────────────────────────────┐
 │      Clinical Calculation Core       │
 │  - Anemia & Iron Kinetics            │
 │  - Corrected Ca & Binder Balance     │
 │  - Ultrafiltration & Bath Adjustments│
 └──────────────────┬───────────────────┘
                    │
         ├──────────────────────────────┐
         ▼                              ▼
 ┌────────────────────────┐   ┌──────────────────────────────┐
 │ Analytical Excel Audit │   │ Narrative Medical Reports    │
 │ (.xlsx with KPIs)      │   │ (.docx with Tables & Alerts) │
 └────────────────────────┘   └──────────────────────────────┘


**Resilient Column Mapping Engine:** Standardizes variations between exported laboratory spreadsheets with unit-labeled headers (e.g., `Dry_Weight_kg`, `Hb_g_dL`, `Potassium_mEq_L`) and internal computational engines, preventing silent fallback to default values.
  **Dual Output Pipelines:**
  **Structured Quantitative Ledger (`.xlsx`):** Color-coded clinical risk alerts, derived metrics ($Ca_{\text{corr}}$, IDWG, % changes), and dosage differentials.
  **Comprehensive Narrative Clinical Documents (`.docx`):** Built-in styled clinical tables, patient problem lists, automated narrative summaries, and explicit step-by-step titration directives.



## Usage
1. Place your laboratory input file (`Dialysis_CDSS_Input_v3.xlsx`) in the project directory, Desktop, or Downloads folder.
2. Run the main processing pipeline:
   ```bash
   python run_cdss_final_v3.py
   ```
3. The pipeline will automatically generate:
   * `Dialysis_CDSS_Output_v3.xlsx` — Tabular clinical calculations and risk audits.
   * `Dialysis_CDSS_Reports_v3.docx` — Ready-to-print nephrology consultation notes with structured tables.

---

# Input Data Specification

The input Excel sheet accepts standard dialysis lab panels:

| Parameter Header (with unit) | Internal Identifier | Clinical Description | Reference Unit |
| :--- | :--- | :--- | :--- |
| `Patient_ID` | `Patient_ID` | Unique Medical Record Number | String |
| `Patient_Name` | `Patient_Name` | Full Patient Name | String |
| `Dry_Weight_kg` | `Dry_Weight` | Target Estimated Dry Weight | kg |
| `Pre_HD_Weight_kg` | `Pre_HD_Weight` | Current Pre-Dialysis Weight | kg |
| `Hb_g_dL` | `Hb` | Current Hemoglobin | g/dL |
| `Prev_Hb_g_dL` | `Prev_Hb` | Preceding Month Hemoglobin | g/dL |
| `Ferritin_ng_mL` | `Ferritin` | Serum Ferritin | ng/mL |
| `TSAT_percent` | `TSAT` | Transferrin Saturation | % |
| `Total_Ca_mg_dL` | `Total_Ca` | Total Serum Calcium | mg/dL |
| `Albumin_g_dL` | `Albumin` | Serum Albumin | g/dL |
| `Phosphate_mg_dL` | `Phosphate` | Serum Inorganic Phosphorus | mg/dL |
| `Prev_Phosphate_mg_dL` | `Prev_Phosphate`| Preceding Month Phosphate | mg/dL |
| `iPTH_pg_mL` | `iPTH` | Intact Parathyroid Hormone | pg/mL |
| `Potassium_mEq_L` | `Potassium` | Serum Potassium | mEq/L |
| `Dialysate_K_mEq_L` | `Dialysate_K` | Prescribed Dialysate Bath Potassium | mEq/L |
| `Current_Eprex_Dose_IU_week`| `Current_Eprex_Dose`| Current Weekly Epoetin Alfa Dose | IU/week |
| `Current_Ca_Carbonate_Tabs_day`| `Current_Ca_Carbonate_Tabs`| Daily Calcium Carbonate Count | Tabs/day |
| `Current_Sevelamer_Tabs_day` | `Current_Sevelamer_Tabs` | Daily Sevelamer Count (800 mg) | Tabs/day |


Clinical Disclaimer
This CDSS is designed as an **assistive diagnostic and therapeutic audit tool** for licensed medical professionals, nephrologists, and dialysis clinical coordinators. It does not replace individualized clinical judgment, consideration of acute intercurrent illnesses (e.g., active sepsis, gastrointestinal bleeding, acute hemolysis), or formal physician-of-record prescriptions.
