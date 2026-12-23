import sys
from pathlib import Path

import numpy as np
import pandas as pd
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ----------------------------------------------------------
# Windows console encoding compatibility
# ----------------------------------------------------------
if sys.platform.startswith("win"):
    try:
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")
    except Exception:
        pass


PERSIAN_DIGITS_TRANS = str.maketrans(
    "۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩٫", "01234567890123456789."
)


def _normalize_numeric_text(value):
    """Convert Persian/Arabic digits in strings to ASCII digits."""
    if isinstance(value, str):
        return value.strip().translate(PERSIAN_DIGITS_TRANS)
    return value


def parse_boolean(value):
    """Parse common English and Persian boolean values."""
    if pd.isna(value):
        return False
    value_str = str(value).strip().lower().replace("\u200c", " ")
    true_values = {
        "true", "1", "1.0", "yes", "y", "بله", "آری", "بلی", "دارد",
        "مصرف می‌کند", "مصرف میکند", "صحیح", "درست"
    }
    return value_str in true_values


def clean_and_prepare_data(file_path):
    """Read the input workbook, clean column names, and apply defaults."""
    file_path = Path(file_path).resolve()
    if not file_path.exists():
        raise FileNotFoundError(f"Input file not found at: {file_path}")

    with pd.ExcelFile(file_path) as excel_file:
        sheet_name = "Patient_Data" if "Patient_Data" in excel_file.sheet_names else 0
        df = pd.read_excel(file_path, sheet_name=sheet_name)
    COLUMN_ALIASES = {
        "Dry_Weight_kg": "Dry_Weight",
        "Pre_HD_Weight_kg": "Pre_HD_Weight",
        "Hb_g_dL": "Hb",
        "Prev_Hb_g_dL": "Previous_Hb",
        "Prev_Hb": "Previous_Hb",
        "Ferritin_ng_mL": "Ferritin",
        "TSAT_percent": "TSAT",
        "Total_Ca_mg_dL": "Total_Ca",
        "Albumin_g_dL": "Albumin",
        "Phosphate_mg_dL": "Phosphate",
        "Prev_Phosphate_mg_dL": "Previous_Phosphate",
        "Prev_Phosphate": "Previous_Phosphate",
        "iPTH_pg_mL": "iPTH",
        "Prev_iPTH_pg_mL": "Previous_iPTH",
        "Prev_iPTH": "Previous_iPTH",
        "Previous_iPTH_pg_mL": "Previous_iPTH",
        "Potassium_mEq_L": "Potassium",
        "Dialysate_K_mEq_L": "Dialysate_K",
        "Dialysate_Na_mEq_L": "Dialysate_Na",
        "Current_Eprex_Dose_IU_week": "Current_Eprex_Dose",
        "Current_Ca_Carbonate_Tabs_day": "Current_Ca_Carbonate_Tabs",
        "Current_Sevelamer_Tabs_day": "Current_Sevelamer_Tabs",
        "Serum_Na_mEq_L": "Sodium",
        "Serum_Na": "Sodium",
    }

    # Normalize headers BEFORE alias matching, otherwise headers with stray
    # whitespace silently miss the alias table and fall back to defaults.
    df.columns = [str(column).strip() for column in df.columns]
    df = df.loc[:, ~df.columns.duplicated()].copy()

    for suffixed, plain in COLUMN_ALIASES.items():
        if suffixed in df.columns:
            if plain not in df.columns:
                df[plain] = df[suffixed]
            else:
                df[plain] = df[plain].fillna(df[suffixed])

    numeric_defaults = {
        "Dry_Weight": 60.0,
        "Pre_HD_Weight": 60.0,
        "Hb": 11.0,
        "Previous_Hb": np.nan,
        "Current_Eprex_Dose": 4000.0,
        "Ferritin": 200.0,
        "TSAT": 25.0,
        "Total_Ca": 9.0,
        "Albumin": 4.0,
        "Phosphate": 4.5,
        "Previous_Phosphate": np.nan,
        "iPTH": 300.0,
        "Previous_iPTH": np.nan,
        "Potassium": 4.5,
        "Sodium": 138.0,
        "Kt_V": 1.4,
        "Current_Sevelamer_Tabs": 0,
        "Current_Ca_Carbonate_Tabs": 0,
        "Days_On_Aluminum": 0,
        "Dialysis_Duration_Hours": 4.0,
        "Dialysate_Na": 138.0,
        "Residual_Urine_Volume_mL_24h": 0.0,
        "IntraHD_Fluid_Intake_mL": 0.0,
        "PreHD_BP_Systolic": 130.0,
    }

    critical_columns = {
        "Dry_Weight", "Pre_HD_Weight", "Hb", "Ferritin", "TSAT",
        "Total_Ca", "Albumin", "Phosphate", "iPTH", "Potassium", "Kt_V",
    }
    flags = pd.Series([[] for _ in range(len(df))], index=df.index)

    for column, default_value in numeric_defaults.items():
        if column not in df.columns:
            df[column] = default_value
            if column in critical_columns:
                flags = flags.apply(lambda f: f + [f"Missing column: {column}"])
            continue
        raw = df[column].map(_normalize_numeric_text)
        numeric = pd.to_numeric(raw, errors="coerce")
        if column in critical_columns:
            for idx in df.index:
                if pd.isna(df.at[idx, column]):
                    flags.at[idx].append(f"Missing value: {column}")
                elif pd.isna(numeric.at[idx]):
                    flags.at[idx].append(f"Invalid value: {column}={df.at[idx, column]!r}")
        if column in {"Previous_Phosphate", "Previous_iPTH"}:
            for idx in df.index:
                if pd.notna(df.at[idx, column]) and pd.isna(numeric.at[idx]):
                    flags.at[idx].append(
                        f"Invalid value: {column}={df.at[idx, column]!r}"
                    )
        df[column] = numeric.fillna(default_value)

    # Plausibility checks for values that would corrupt downstream dosing math.
    range_rules = {
        "Dry_Weight": (20.0, 250.0),
        "Hb": (2.0, 25.0),
        "TSAT": (0.0, 100.0),
        "Potassium": (1.0, 10.0),
        "Ferritin": (0.0, 10000.0),
        "Dialysis_Duration_Hours": (1.0, 12.0),
        "Previous_Phosphate": (0.5, 20.0),
        "Previous_iPTH": (1.0, 3000.0),
    }
    for column, (low, high) in range_rules.items():
        if column in df.columns:
            bad = (df[column] < low) | (df[column] > high)
            for idx in df.index[bad]:
                flags.at[idx].append(f"Out of range: {column}={df.at[idx, column]}")

    df["Input_Data_Flags"] = flags.apply(lambda f: "; ".join(f) if f else "OK")

    # Patient identifiers are optional in the input but required downstream.
    if "Patient_ID" not in df.columns:
        df["Patient_ID"] = [f"P{i + 1:03d}" for i in range(len(df))]
    if "Patient_Name" not in df.columns:
        df["Patient_Name"] = "N/A"
    df["Patient_ID"] = df["Patient_ID"].astype(object).where(df["Patient_ID"].notna(), "N/A")
    df["Patient_Name"] = df["Patient_Name"].astype(object).where(df["Patient_Name"].notna(), "N/A")

    boolean_columns = [
        "Takes_Digoxin",
        "Takes_RAAS",
        "Recurrent_Intradialytic_Hypotension",
    ]

    for column in boolean_columns:
        if column not in df.columns:
            df[column] = False
        else:
            df[column] = df[column].apply(parse_boolean)

    return df


def generate_narrative_report(row):
    """Generates an organized, clinical consultation-grade summary note for each patient."""
    p_id = row.get("Patient_ID", "N/A")
    name = row.get("Patient_Name", "N/A")

    delta_hb_str = (
        f" (Delta Hb: {row['Delta_Hb']:+.1f} g/dL)"
        if pd.notna(row.get("Delta_Hb"))
        else ""
    )
    delta_p_str = (
        f" (Delta: {row['Delta_Phosphate']:+.2f} mg/dL)"
        if pd.notna(row.get("Delta_Phosphate"))
        else ""
    )

    delta_pth_str = (
        f" (Delta: {row['Delta_iPTH']:+.0f} pg/mL)"
        if pd.notna(row.get("Delta_iPTH"))
        else ""
    )

    note = (
        f"======================================================================\n"
        f"CLINICAL DECISION SUPPORT REPORT | HEMODIALYSIS PRESCRIPTION REVIEW\n"
        f"Patient ID: {p_id} | Name: {name}\n"
        f"======================================================================\n\n"
        f"1. FLUID & HEMODYNAMIC STATUS:\n"
        f"   - Dry Weight: {row['Dry_Weight']} kg | Pre-HD Weight: {row['Pre_HD_Weight']} kg\n"
        f"   - IDWG: {row['IDWG_%']}% ({row['IDWG_Alert']})\n"
        f"   - Target Ultrafiltration Volume: {row['Target_UF_Volume_L']} L "
        f"(Session: {row['Dialysis_Duration_Hours']} hrs)\n"
        f"   - Calculated UFR: {row['UFR_mL_kg_h']} mL/kg/h [{row['UFR_Safety_Alert']}]\n"
        f"   - Sodium Balance: Serum Na = {row['Sodium']} mEq/L | "
        f"Dialysate Na = {row['Dialysate_Na']} mEq/L\n"
        f"     * Gradient: {row['Sodium_Gradient']:+.1f} mEq/L ({row['Sodium_Gradient_Alert']})\n"
        f"   - Recommendation: {row['Fluid_Management_Plan']}\n"
        f"   - Dialysate Na Suggestion: {row['Suggested_Dialysate_Na']}\n\n"
        f"2. ANEMIA & Erythropoetin (ESA) TITRATION:\n"
        f"   - Hemoglobin: {row['Hb']} g/dL{delta_hb_str} | "
        f"Current Eprex: {int(row['Current_Eprex_Dose'])} IU/wk\n"
        f"   - Iron Profile: Ferritin = {row['Ferritin']} ng/mL | TSAT = {row['TSAT']}%\n"
        f"   - Erythropoetin Titration Plan: {row['Eprex_Titration_Plan']}\n"
        f"   - Iron Status Action: {row['Iron_Management_Plan']}\n\n"
        f"3. BONE MINERAL METABOLISM & PHOSPHATE CONTROL:\n"
        f"   - Corrected Calcium: {row['Corrected_Ca']} mg/dL | "
        f"Serum Phosphate: {row['Phosphate']} mg/dL{delta_p_str}\n"
        f"   - Phosphate Trend: {row['Phosphate_Trend']}\n"
        f"   - Ca x P Product: {row['Ca_x_P']} | Albumin: {row['Albumin']} g/dL | "
        f"Intact PTH: {row['iPTH']} pg/mL{delta_pth_str}\n"
        f"   - PTH Trend: {row['PTH_Trend']}\n"
        f"   - Current Binders: Sevelamer ({int(row['Current_Sevelamer_Tabs'])} tabs/d), "
        f"Ca-Carbonate ({int(row['Current_Ca_Carbonate_Tabs'])} tabs/d)\n"
        f"   - Phosphate Binder Plan (Sevelamer / Ca-Carbonate): {row['Phosphate_Management']}\n"
        f"   - CKD-MBD / Vitamin D / Calcimimetic Plan: {row['CKD_MBD_Recommendation']}\n\n"
        f"4. ELECTROLYTES & DIALYSIS ADEQUACY:\n"
        f"   - Serum Potassium: {row['Potassium']} mEq/L "
        f"(Digoxin: {'Yes' if row['Takes_Digoxin'] else 'No'} | "
        f"RAASi: {'Yes' if row['Takes_RAAS'] else 'No'})\n"
        f"   - Recommended Potassium Bath: {row['Potassium_Bath_Rx']}\n"
        f"   - Dialysis Adequacy (Kt/V): {row['Kt_V']} ({row['Dialysis_Adequacy']})\n"
        f"----------------------------------------------------------------------\n"
        f"Note: This report is an algorithmic clinical decision aid and requires\n"
        f"validation by the attending nephrologist / physician before execution.\n"
    )
    return note


def export_clinical_reports_to_word(reports_df, word_path):
    """Export the clinical notes into a formatted .docx document."""
    try:
        from docx import Document
        from docx.shared import Inches, Pt
    except ImportError:
        print("[!] Error: 'python-docx' library is not installed.")
        print("    Run: pip install python-docx")
        return None

    document = Document()

    section = document.sections[0]
    section.top_margin = Inches(0.75)
    section.bottom_margin = Inches(0.75)
    section.left_margin = Inches(0.75)
    section.right_margin = Inches(0.75)

    style = document.styles["Normal"]
    style.font.name = "Consolas"
    style.font.size = Pt(10)
    style.paragraph_format.space_after = Pt(0)
    style.paragraph_format.line_spacing = 1.0

    for index, note in enumerate(reports_df["Comprehensive_Clinical_Note"]):
        paragraph = document.add_paragraph()
        if index > 0:
            paragraph.paragraph_format.page_break_before = True
        paragraph.add_run(note)

    word_path = Path(word_path).resolve()
    document.save(str(word_path))
    return word_path


def run_dialysis_cdss(input_path, output_path):
    print(f"[*] Reading input file: {Path(input_path).resolve()}")
    df = clean_and_prepare_data(input_path)

    if df.empty:
        print("[!] The input file contains no patient rows.")
        return False

    print("[*] Running clinical decision support calculations...")

    df["IDWG_%"] = np.where(
        df["Dry_Weight"] > 0,
        ((df["Pre_HD_Weight"] - df["Dry_Weight"]) / df["Dry_Weight"]) * 100,
        0.0,
    ).round(2)

    df["Target_UF_Volume_L"] = (
        np.maximum(0, df["Pre_HD_Weight"] - df["Dry_Weight"])
        + df["IntraHD_Fluid_Intake_mL"] / 1000.0
    ).round(2)

    df["UFR_mL_kg_h"] = np.where(
        (df["Dry_Weight"] > 0) & (df["Dialysis_Duration_Hours"] > 0),
        (df["Target_UF_Volume_L"] * 1000.0)
        / (df["Dry_Weight"] * df["Dialysis_Duration_Hours"]),
        0.0,
    ).round(2)

    df["Sodium_Gradient"] = (df["Dialysate_Na"] - df["Sodium"]).round(1)

    def evaluate_ufr_alert(ufr):
        if ufr <= 10.0:
            return "Low risk"
        if ufr <= 13.0:
            return "Moderate risk - monitor BP"
        return "High risk - review UF volume and treatment time"

    df["UFR_Safety_Alert"] = df["UFR_mL_kg_h"].apply(evaluate_ufr_alert)

    def evaluate_idwg_alert(idwg):
        if idwg < 0:
            return "Weight below dry weight - review dry weight & nutrition"
        if idwg <= 4.0:
            return "Within target"
        if idwg <= 5.7:
            return "Borderline - dietary counseling"
        return "High IDWG - salt & fluid restriction"

    df["IDWG_Alert"] = df["IDWG_%"].apply(evaluate_idwg_alert)

    def evaluate_sodium_gradient_alert(gradient):
        if gradient > 5.0:
            return "High positive gradient - risk of post-HD thirst & high IDWG"
        if gradient >= 3.0:
            return "Positive gradient - monitor thirst"
        if gradient < -3.0:
            return "Negative gradient - risk of cramps & hypotension"
        if gradient < 0:
            return "Slightly negative gradient - monitor cramps"
        return "Iso-natremic / No gradient alert"

    df["Sodium_Gradient_Alert"] = df["Sodium_Gradient"].apply(evaluate_sodium_gradient_alert)

    def suggest_dialysate_sodium(row):
        na = row["Sodium"]
        hypo = row["Recurrent_Intradialytic_Hypotension"]
        if na < 135.0:
            return "For clinician review: 136-138 mEq/L (avoid high positive gradient)"
        if na > 145.0:
            return "For clinician review: assess hypernatremia; individualize"
        if hypo:
            return "For clinician review: consider Na modeling or 140-142 mEq/L"
        return "Continue current setting (138) and monitor gradient"

    df["Suggested_Dialysate_Na"] = df.apply(suggest_dialysate_sodium, axis=1)

    def create_fluid_management_plan(row):
        plans = []
        if row["IDWG_%"] < 0:
            plans.append("Weight below dry weight: reassess dry weight and nutritional status before UF")
        elif row["IDWG_%"] > 5.7 or row["UFR_mL_kg_h"] > 13.0:
            plans.append("Dietary sodium restriction (<2g/d), dry weight review, consider longer session")
        elif row["IDWG_%"] > 4.0:
            plans.append("Dietary sodium and fluid counseling")
        if row["Sodium_Gradient"] > 5.0:
            plans.append("Lower dialysate Na to reduce post-dialysis thirst")
        if row["Residual_Urine_Volume_mL_24h"] >= 500:
            plans.append("Preserve residual renal function (avoid nephrotoxic insults)")
        return "; ".join(plans) if plans else "Routine fluid and sodium balance monitoring"

    df["Fluid_Management_Plan"] = df.apply(create_fluid_management_plan, axis=1)

    df["Corrected_Ca"] = (df["Total_Ca"] + 0.8 * (4.0 - df["Albumin"])).round(2)
    df["Ca_x_P"] = (df["Corrected_Ca"] * df["Phosphate"]).round(2)
    df["Delta_Hb"] = (df["Hb"] - df["Previous_Hb"]).round(2)
    df["Delta_Phosphate"] = (df["Phosphate"] - df["Previous_Phosphate"]).round(2)
    df["Delta_iPTH"] = (df["iPTH"] - df["Previous_iPTH"]).round(2)

    def describe_phosphate_trend(row):
        prev = row["Previous_Phosphate"]
        curr = row["Phosphate"]
        if pd.isna(prev):
            return "No previous value (trend not assessed)"
        delta = curr - prev
        if delta <= -0.5:
            return f"Decreasing ({delta:+.1f} mg/dL from {prev:.1f})"
        if delta >= 0.5:
            return f"Increasing ({delta:+.1f} mg/dL from {prev:.1f})"
        return f"Stable ({delta:+.1f} mg/dL from {prev:.1f})"

    df["Phosphate_Trend"] = df.apply(describe_phosphate_trend, axis=1)

    def phosphate_trend_addendum(row):
        prev = row["Previous_Phosphate"]
        if pd.isna(prev):
            return ""
        delta = row["Phosphate"] - prev
        curr = row["Phosphate"]
        if delta >= 0.5:
            if curr > 5.5:
                return (
                    f" Trend: rising (+{delta:.1f} mg/dL from {prev:.1f}) - reinforce dietary "
                    "phosphorus restriction and review binder adherence."
                )
            return (
                f" Trend: rising (+{delta:.1f} mg/dL from {prev:.1f}) - monitor closely; "
                "recheck phosphate in 2-4 weeks."
            )
        if delta <= -0.5:
            if curr > 5.5:
                return (
                    f" Trend: improving ({delta:.1f} mg/dL from {prev:.1f}) - continue current "
                    "regimen and recheck in 2-4 weeks."
                )
            if curr < 4.0:
                return (
                    f" Trend: decreasing ({delta:.1f} mg/dL from {prev:.1f}) - hold/reduce binders "
                    "and monitor for hypophosphatemia."
                )
            return (
                f" Trend: decreasing ({delta:.1f} mg/dL from {prev:.1f}) - continue, consider "
                "cautious binder de-escalation only if P approaches < 4.0."
            )
        return f" Trend: stable ({delta:+.1f} mg/dL from {prev:.1f})."

    def titrate_eprex(row):
        hb = row["Hb"]
        delta = row["Delta_Hb"]
        current_dose = row["Current_Eprex_Dose"]
        ferr = row["Ferritin"]
        tsat = row["TSAT"]

        iron_deficiency = (tsat < 20.0 or ferr < 200.0)

        if hb > 13.0:
            return (
                "HOLD Erythropoetin immediately (Hb > 13.0 g/dL). "
                "Monitor weekly; re-evaluate when Hb < 11.5 at 25% lower dose."
            )

        if pd.notna(delta) and delta > 1.0:
            new_dose = int(round(current_dose * 0.75, -2))
            return f"Reduce Erythropoetin by 25% (Rapid rise: +{delta} g/dL). New dose: {new_dose} IU/wk."

        if 10.0 <= hb <= 11.5:
            return f"Maintain current Erythropoetin dose ({int(current_dose)} IU/wk) - Target Hb 10.0-11.5 met."

        if 11.5 < hb <= 13.0:
            new_dose = int(round(current_dose * 0.75, -2))
            return f"Reduce Erythropoetin dose by 25% (Target exceeded). New dose: {new_dose} IU/wk."

        if hb < 10.0:
            if iron_deficiency:
                return (
                    f"Maintain Erythropoetin ({int(current_dose)} IU/wk) & REPLETE IRON first "
                    "(TSAT < 20% or Ferritin < 200). Avoid ESA dose escalation in iron deficiency."
                )
            new_dose = int(round(current_dose * 1.25, -2))
            return f"Increase Erythropoetin dose by 25% (Hb < 10.0). New dose: {new_dose} IU/wk."

        return f"Continue Erythropoetin {int(current_dose)} IU/wk; monitor monthly Hb."

    def evaluate_iron(row):
        ferr = row["Ferritin"]
        tsat = row["TSAT"]
        if ferr > 700.0 or tsat > 40:
            return "Hold IV Iron (Ferritin > 700 ng/mL or TSAT > 40% - avoid iron overload)"
        if tsat < 20.0 or ferr < 200.0:
            return (
                "Administer IV Iron course "
                "(Absolute/Functional Iron Deficiency: TSAT < 20% or Ferritin < 200)"
            )
        if ferr < 500 and tsat < 30.0:
            return "Initiate maintenance IV Iron"
        return "Continue maintenance IV Iron (Iron stores replete: Ferritin 200-700, TSAT 20-40%)"

    df["Eprex_Titration_Plan"] = df.apply(titrate_eprex, axis=1)
    df["Iron_Management_Plan"] = df.apply(evaluate_iron, axis=1)

    def titrate_binders(row):
        p = row["Phosphate"]
        ca = row["Corrected_Ca"]
        caxp = row["Ca_x_P"]
        sev = int(row["Current_Sevelamer_Tabs"])
        ca_tabs = int(row["Current_Ca_Carbonate_Tabs"])
        al_days = int(row["Days_On_Aluminum"])

        if p > 7.0 and al_days < 28:
            return (
                f"Rescue: Aluminum Hydroxide (10cc TID with meals) - Day {al_days}/28 "
                "+ Sevelamer 6-9 tabs/day. Switch back after course."
            )

        if p < 4.0:
            return "Reduce or HOLD phosphate binders (Phosphate < 4.0 mg/dL). Risk of hypophosphatemia."

        if 4.0 <= p <= 5.5:
            return (
                f"Target phosphate met (4.0-5.5 mg/dL). Maintain current regimen: "
                f"Sevelamer {sev} tabs/d, Ca-Carbonate {ca_tabs} tabs/d."
            )

        avoid_calcium = (ca >= 9.5 or caxp >= 55.0)

        if p > 9.0:
            if avoid_calcium:
                return (
                    f"Severe hyperphosphatemia (P > 9.0, Ca={ca:.1f}). Discontinue Ca-Carbonate! "
                    "Maximize Sevelamer to 9 tabs/day (3 TID with meals) + strict dietary phosphorus restriction."
                )
            return (
                "Severe hyperphosphatemia (P > 9.0). Increase Sevelamer to 9 tabs/day (3 TID) "
                "+ low-dose Ca-Carbonate (1-2 tabs with meals) if Ca < 9.0."
            )

        if p >= 7.5:
            if avoid_calcium:
                return (
                    f"High hyperphosphatemia (P >= 7.5, Ca={ca:.1f}). Prefer non-calcium binder: "
                    f"Sevelamer 6 tabs/day (2 TID with meals). Hold/Avoid Ca-Carbonate (Ca x P = {caxp:.1f})."
                )
            return (
                "High hyperphosphatemia (P >= 7.5). Titrate to Sevelamer 6 tabs/day (2 TID) "
                "or combine with Ca-Carbonate 500mg TID with meals."
            )

        # Falls here only for 5.5 < P < 7.5 (P > 7.0 reaches this branch when the
        # aluminum rescue course has already been completed, i.e. al_days >= 28).
        if p > 7.0:
            if avoid_calcium:
                return (
                    f"High hyperphosphatemia (P > 7.0, Ca={ca:.1f}). Prefer non-calcium binder: "
                    f"Sevelamer 6 tabs/day (2 TID with meals). Hold/Avoid Ca-Carbonate (Ca x P = {caxp:.1f})."
                )
            return (
                "High hyperphosphatemia (P > 7.0). Titrate to Sevelamer 6 tabs/day (2 TID) "
                "or combine with Ca-Carbonate 500mg TID with meals."
            )

        if avoid_calcium:
            return (
                f"Moderate hyperphosphatemia (P > 5.5, Ca={ca:.1f}). "
                "Initiate/Titrate Sevelamer 3 tabs/day (1 TID with meals). Avoid calcium-based binders."
            )
        return (
            f"Moderate hyperphosphatemia (P > 5.5, Ca={ca:.1f}). "
            "Initiate Ca-Carbonate 500mg TID with meals (or Sevelamer 3 tabs/d if vascular calcification risk)."
        )

    df["Phosphate_Management"] = df.apply(titrate_binders, axis=1)
    df["Phosphate_Management"] = df.apply(
        lambda r: r["Phosphate_Management"] + phosphate_trend_addendum(r), axis=1
    )

    def describe_pth_trend(row):
        prev = row["Previous_iPTH"]
        curr = row["iPTH"]
        if pd.isna(prev):
            return "No previous value (trend not assessed)"
        delta = curr - prev
        # >30% change (or >=150 pg/mL) is the clinically meaningful signal for iPTH
        significant = abs(delta) >= max(150.0, 0.3 * prev)
        if significant and delta < 0:
            return f"Decreasing ({delta:+.0f} pg/mL from {prev:.0f})"
        if significant:
            return f"Increasing ({delta:+.0f} pg/mL from {prev:.0f})"
        return f"Stable ({delta:+.0f} pg/mL from {prev:.0f})"

    df["PTH_Trend"] = df.apply(describe_pth_trend, axis=1)

    def pth_trend_addendum(row):
        prev = row["Previous_iPTH"]
        if pd.isna(prev):
            return ""
        delta = row["iPTH"] - prev
        curr = row["iPTH"]
        if abs(delta) < max(150.0, 0.3 * prev):
            return (
                f" PTH trend stable ({delta:+.0f} pg/mL from {prev:.0f}); "
                "continue current MBD regimen and recheck in 3 months."
            )
        if delta >= 0:
            if curr > 600.0:
                return (
                    f" PTH rising rapidly ({delta:+.0f} pg/mL from {prev:.0f}) - "
                    "review adherence, calcium/phosphate control, and consider calcimimetic "
                    "escalation; exclude tertiary hyperparathyroidism."
                )
            return (
                f" PTH rising ({delta:+.0f} pg/mL from {prev:.0f}) - reassess Ca, phosphate "
                "and vitamin D dosing; recheck PTH in 4-8 weeks."
            )
        if curr < 150.0:
            return (
                f" PTH falling below target ({delta:+.0f} pg/mL from {prev:.0f}) - "
                "hold/reduce calcitriol and calcimimetic to avoid adynamic bone disease; "
                "recheck in 4-8 weeks."
            )
        return (
            f" PTH falling ({delta:+.0f} pg/mL from {prev:.0f}) - continue current regimen "
            "and recheck in 3 months."
        )

    def evaluate_mbd(row):
        ipth = row["iPTH"]
        caxp = row["Ca_x_P"]
        ca = row["Corrected_Ca"]
        if ipth > 450.0:
            if caxp > 55.0 or ca > 9.5:
                return (
                    "Cinacalcet 30mg daily (Calcimimetic preferred; "
                    "Avoid Calcitriol due to Ca x P > 55 or Ca >= 9.5)"
                )
            return "Calcitriol post-HD QOD (Monitor Ca & P monthly)"
        if ipth < 150.0:
            return "Reduce/Hold Calcitriol & Cinacalcet (Risk of adynamic bone disease)"
        return "Maintain current vitamin D / MBD protocol (Target iPTH 150-450)"

    df["CKD_MBD_Recommendation"] = df.apply(evaluate_mbd, axis=1)
    df["CKD_MBD_Recommendation"] = df.apply(
        lambda r: r["CKD_MBD_Recommendation"] + pth_trend_addendum(r), axis=1
    )

    def evaluate_potassium(row):
        k = row["Potassium"]
        dig = row["Takes_Digoxin"]
        if k < 3.8:
            bath = "K-Bath 3.0 mEq/L"
            bath_k = 3.0
        elif k <= 5.5:
            bath = "K-Bath 2.0 mEq/L"
            bath_k = 2.0
        elif k <= 6.5:
            bath = "K-Bath 1.0 mEq/L"
            bath_k = 1.0
        else:
            bath = "Urgent K-Bath 1.0 mEq/L + ECG Monitoring"
            bath_k = 1.0
        if dig and bath_k <= 1.0:
            if k > 6.5:
                bath += " [Digoxin: do NOT delay urgent K lowering; monitor ECG and recheck K closely]"
            else:
                bath += " [Caution: Digoxin interaction; prefer 2.0 with close ECG]"
        return bath

    df["Potassium_Bath_Rx"] = df.apply(evaluate_potassium, axis=1)

    def evaluate_adequacy(ktv):
        if ktv >= 2.0:
            return "Above target adequacy - no change required; confirm clinically"
        if ktv >= 1.2:
            return "Target met (Adequate dialysis)"
        if ktv >= 0.8:
            return "Suboptimal: Increase blood flow (Qb) & check dialyzer"
        return "Critical: Review vascular access & add treatment session"

    df["Dialysis_Adequacy"] = df["Kt_V"].apply(evaluate_adequacy)

    print("[*] Generating comprehensive narrative reports for each patient...")
    df["Comprehensive_Clinical_Note"] = df.apply(generate_narrative_report, axis=1)

    reports_df = df[["Patient_ID", "Patient_Name", "Comprehensive_Clinical_Note"]].copy()

    print(f"[*] Formatting and saving Excel: {Path(output_path).resolve()}")

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="CDSS_Output", index=False)
        reports_df.to_excel(writer, sheet_name="Patient_Clinical_Reports", index=False)

    workbook = openpyxl.load_workbook(output_path)

    ws1 = workbook["CDSS_Output"]
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    centered = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin_border = Border(
        left=Side(style="thin", color="D3D3D3"),
        right=Side(style="thin", color="D3D3D3"),
        top=Side(style="thin", color="D3D3D3"),
        bottom=Side(style="thin", color="D3D3D3"),
    )

    for cell in ws1[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = centered
        cell.border = thin_border

    for col in ws1.columns:
        max_len = max(len(str(cell.value or "")) for cell in col)
        col_letter = get_column_letter(col[0].column)
        ws1.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 45)

    ws1.freeze_panes = "A2"

    ws2 = workbook["Patient_Clinical_Reports"]
    for cell in ws2[1]:
        cell.font = header_font
        cell.fill = PatternFill(start_color="203764", end_color="203764", fill_type="solid")
        cell.alignment = centered
        cell.border = thin_border

    # Narrative notes start with "====" and would otherwise be stored as formulas.
    for sheet in (ws1, ws2):
        headers = [cell.value for cell in sheet[1]]
        if "Comprehensive_Clinical_Note" not in headers:
            continue
        note_col = headers.index("Comprehensive_Clinical_Note") + 1
        for r in range(2, sheet.max_row + 1):
            cell = sheet.cell(row=r, column=note_col)
            if isinstance(cell.value, str) and cell.value.startswith("="):
                cell.data_type = "s"

    ws2.column_dimensions["A"].width = 15
    ws2.column_dimensions["B"].width = 25
    ws2.column_dimensions["C"].width = 90

    for row in ws2.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = thin_border

    ws2.freeze_panes = "A2"
    workbook.save(output_path)
    workbook.close()

    abs_excel = Path(output_path).resolve()
    print(f"[+] Excel workbook saved to: {abs_excel}")

    word_path = abs_excel.with_name("Dialysis_CDSS_Reports_v3.docx")
    saved_word = export_clinical_reports_to_word(reports_df, word_path)
    if saved_word:
        print(f"[+] Word reports saved to: {saved_word}")
    else:
        print("[!] WARNING: Word report was NOT written (see message above).")
    return True


def find_input_file(candidate_names=None):
    """Smartly locate input files across common folders and user directory."""
    if candidate_names is None:
        candidate_names = ["Dialysis_CDSS_Input_v3.xlsx"]

    script_dir = Path(__file__).resolve().parent if "__file__" in globals() else Path.cwd()
    cwd = Path.cwd()
    desktop_dir = Path.home() / "Desktop"
    downloads_dir = Path.home() / "Downloads"

    search_dirs = [script_dir, cwd, desktop_dir, downloads_dir]

    for fname in candidate_names:
        for sdir in search_dirs:
            p = sdir / fname
            if p.exists():
                return p.resolve()

    print("[*] Searching recursively across your user directory, please wait...")
    home_dir = Path.home()
    try:
        for fname in candidate_names:
            for match in home_dir.rglob(fname):
                if not any(part.startswith(".") for part in match.parts):
                    return match.resolve()
    except Exception as search_err:
        print(f"[!] Directory search notice: {search_err}")

    return None


if __name__ == "__main__":
    input_excel = find_input_file()

    if not input_excel:
        print("[!] Could not locate any Dialysis CDSS input Excel file.")
        print("    Please ensure 'Dialysis_CDSS_Input_v3.xlsx' is in your Desktop, Downloads, or script folder.")
        sys.exit(1)
    else:
        output_excel = input_excel.with_name("Dialysis_CDSS_Output_v3.xlsx")
        try:
            completed = run_dialysis_cdss(input_excel, output_excel)
            if not completed:
                sys.exit(1)
            print("\n[✓] Everything completed successfully!")
        except Exception as error:
            print(f"[!] Processing error: {error}")
            sys.exit(1)
