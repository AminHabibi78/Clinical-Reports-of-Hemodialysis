import math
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
    """Parse common English and Persian boolean values.

    Returns True/False for recognized values and None for an unrecognized
    non-empty value so the caller can flag it instead of silently treating it
    as False.
    """
    if pd.isna(value):
        return False
    value_str = str(value).strip().lower().replace("\u200c", " ")
    if value_str == "":
        return False
    true_values = {
        "true", "1", "1.0", "yes", "y", "بله", "آری", "بلی", "دارد",
        "مصرف می‌کند", "مصرف میکند", "صحیح", "درست"
    }
    false_values = {
        "false", "0", "0.0", "no", "n", "خیر", "نه", "ندارد", "غلط", "نادرست"
    }
    if value_str in true_values:
        return True
    if value_str in false_values:
        return False
    return None


# ----------------------------------------------------------
# Eprex weekly totals actually used with 4000 IU and 10000 IU
# ampoules. Only these weekly totals are offered.
# ----------------------------------------------------------
EPREX_AMPOULE_SIZES = (10000, 4000)
EPREX_WEEKLY_DOSES = (4000, 8000,10000, 12000, 14000, 18000, 24000, 30000)
EPREX_DOSE_BREAKDOWN = {
    4000: "1 x 4000 IU",
    8000: "2 x 4000 IU",
    10000: "1 x 10000 IU, or 3 x 4000 IU one week and 2 x 4000 IU the next (mean 10000 IU/week)",
    12000: "3 x 4000 IU",
    14000: "1 x 10000 IU + 1 x 4000 IU",
    18000: "1 x 10000 IU + 2 x 4000 IU",
    24000: "2 x 10000 IU + 1 x 4000 IU",
    30000: "3 x 10000 IU",
}


# ----------------------------------------------------------
# Serum phosphate: in dialysis patients, UpToDate
# ("Management of hyperphosphatemia in adults with chronic
# kidney disease") recommends treating when phosphate is
# >5.5 mg/dL (1.78 mmol/L) and targeting 3.5-5.5 mg/dL
# (1.13-1.78 mmol/L) - a range compatible with KDIGO 2017
# Rec 4.1.2 (lower elevated phosphate toward normal) while
# avoiding over-restriction, protein malnutrition and
# hypophosphatemia. Rec 4.1.5 adds that treatment should be
# driven by progressively or persistently elevated levels.
# ----------------------------------------------------------
PHOSPHATE_NORMAL_LOW = 3.5
PHOSPHATE_NORMAL_HIGH = 5.5
PHOSPHATE_HOLD_THRESHOLD = 3.5
PHOSPHATE_TREND_HOLD = 4.0  # falling phosphate in the lower half of target: stop binders
# Hard ceilings for maximal_phosphate_lowering(). Aluminum is rescue after
# this ceiling, not part of it. Diet and dialytic removal are not scored.
SEVELAMER_MAX_TABS = 9
CA_CARBONATE_MAX_TABS = 6
CA_BINDER_NO_FURTHER = 9.5  # at/above this corrected Ca, do not add more Ca-carbonate
# Calcium carbonate as a PHOSPHATE BINDER in hyperphosphatemia (off-label use in
# CKD): each 500 mg tablet supplies ~200 mg elemental calcium. Give WITH MEALS.
# Start low (500 mg three times daily = 3 tabs/d), titrate every 2-3 weeks,
# usual range 1250-3750 mg/day carbonate, do not exceed 3750 mg/day carbonate
# (1500 mg/day elemental Ca), and keep TOTAL elemental calcium from diet +
# binders <=2000 mg/day.
CA_CARBONATE_TAB_MG = 500
CA_CARBONATE_ELEMENTAL_MG_PER_TAB = 200
CA_CARBONATE_START_TABS = 3
CA_CARBONATE_LABEL_MAX_MG_DAY = 3750
CA_CARBONATE_MAX_ELEMENTAL_MG_DAY = 1500
TOTAL_ELEMENTAL_CA_MAX_MG_DAY = 2000
CA_BINDER_TITRATION_INTERVAL = "2-3 weeks"
# Calcium carbonate as CALCIUM SUPPLEMENTATION in hypocalcemia (OTC labeling):
# 500 mg to 4 g/day carbonate (200 mg to 1.6 g/day elemental Ca) in 1-3 divided
# doses, taken AWAY FROM MEALS (food impairs absorption). The 3750 mg/day
# binder ceiling does NOT apply to supplementation. Recommended elemental
# calcium intake (diet + supplement if needed) is ~1.2 g/day (1-1.2 g/day in
# other adults), preferably from dietary sources.
CA_SUPPLEMENT_MIN_MG_DAY = 500
CA_SUPPLEMENT_MAX_MG_DAY = 4000
CA_SUPPLEMENT_MIN_ELEMENTAL_MG_DAY = 200
CA_SUPPLEMENT_MAX_ELEMENTAL_MG_DAY = 1600
CA_SUPPLEMENT_DIVIDED_DOSES = "1-3 divided doses"
CA_RDI_ELEMENTAL_MG_DAY = 1200
# A 4-hour session three times weekly (12 h/week) removes about 900 mg phosphorus.
# Below that weekly time, phosphate control should favor more sessions.
HD_SESSIONS_PER_WEEK = 3
STANDARD_DIALYSIS_HOURS_WEEK = 12.0
STANDARD_PHOSPHORUS_REMOVAL_MG = 900

# ----------------------------------------------------------
# iPTH target expressed as multiples of the assay upper limit
# of normal (KDIGO 2017 Rec 4.2.3: 2-9x ULN). The ULN differs between
# intact-PTH assays, so it is an optional input column
# (PTH_ULN / iPTH_ULN); when absent or invalid the default
# below is used.
# ----------------------------------------------------------
# Single-pool Kt/V, Daugirdas second generation (1993):
# spKt/V = -ln(R - 0.008*t) + (4 - 3.5*R) * UF / W
# R = post-BUN / pre-BUN, t = session hours,
# UF = pre-weight - post-weight (kg treated as L), W = post-weight (kg).
# Session target is >= 1.2 for thrice-weekly HD (KDOQI); fewer sessions/week
# need a higher single-pool target (see adequacy_target()).
def daugirdas_spktv(pre_bun, post_bun, hours, pre_weight, post_weight):
    """Return single-pool Kt/V, or NaN when an input cannot support the formula."""
    values = (pre_bun, post_bun, hours, pre_weight, post_weight)
    if any(pd.isna(v) for v in values):
        return np.nan
    pre_bun = float(pre_bun)
    post_bun = float(post_bun)
    hours = float(hours)
    pre_weight = float(pre_weight)
    post_weight = float(post_weight)
    if pre_bun <= 0 or post_bun <= 0 or hours <= 0 or post_weight <= 0:
        return np.nan
    ratio = post_bun / pre_bun
    if ratio >= 1.0:
        # Post-dialysis BUN must be lower than pre-dialysis BUN; otherwise
        # the formula yields a negative Kt/V (negative URR).
        return np.nan
    generated = ratio - 0.008 * hours
    if generated <= 0:
        return np.nan
    ultrafiltration = pre_weight - post_weight
    if ultrafiltration < 0:
        return np.nan
    return float(
        -np.log(generated) + (4.0 - 3.5 * ratio) * (ultrafiltration / post_weight)
    )


def weekly_dialysis_hours(row):
    """Session length times sessions/week. Missing frequency stays at 3/week."""
    hours = row.get("Dialysis_Duration_Hours")
    if pd.isna(hours) or float(hours) <= 0:
        return None, None
    sessions = HD_SESSIONS_PER_WEEK
    recorded = row.get("Dialysis_Sessions_per_week")
    if pd.notna(recorded) and float(recorded) > 0:
        sessions = float(recorded)
    return float(hours) * sessions, sessions


def adequacy_target(sessions):
    """Per-session spKt/V target depends on weekly frequency.

    KDOQI minimum is 1.2 for 3 sessions/week; fewer weekly sessions require a
    higher per-session target (about 1.8 for 2 sessions/week). Missing or
    invalid frequency falls back to the 3/week standard.
    """
    if sessions is None or pd.isna(sessions) or float(sessions) <= 0:
        sessions = HD_SESSIONS_PER_WEEK
    count = float(sessions)
    if count <= 2:
        return 1.8, count
    return 1.2, count


# Below this spKt/V, dialysis frequency must be escalated to 4 sessions/week
# (regardless of the current schedule).
ADEQUACY_FOUR_SESSIONS_THRESHOLD = 0.8


# ----------------------------------------------------------
# Dialysis adequacy: single-pool Kt/V -> equilibrated eKt/V and
# weekly standard Kt/V (stdKt/V).
#   eKt/V   = spKt/V - 0.6 * spKt/V / t + 0.03   (Daugirdas 2010,
#             t in hours; corrects for post-dialysis urea rebound)
#   stdKt/V = (10080*a/t) / (a/eKt/V + 10080/(N*t) - 1)  (Leypoldt, a = 1-exp(-eKt/V),
#             t_week = session length x sessions/week in minutes;
#             does NOT include residual kidney urea clearance)
# KDOQI 2015 target: stdKt/V >= 2.3 (3x/week HD)
# ----------------------------------------------------------
STDKTV_TARGET = 2.3


def adequacy_metrics(row):
    """Return (eKt/V, stdKt/V) for one row; NaN when inputs are insufficient."""
    sp = row.get("Kt_V")
    hours = row.get("Dialysis_Duration_Hours")
    if pd.isna(sp) or pd.isna(hours) or float(hours) <= 0:
        return np.nan, np.nan
    sp = float(sp)
    t = float(hours)
    ektv = sp - 0.6 * sp / t + 0.03
    weekly, _ = weekly_dialysis_hours(row)
    if weekly is None or weekly <= 0:
        return round(ektv, 2), np.nan
    sessions = row.get("Dialysis_Sessions_per_week")
    if pd.isna(sessions) or float(sessions) <= 0:
        sessions = HD_SESSIONS_PER_WEEK
    n = float(sessions)
    t_min = float(hours) * 60.0
    a = 1.0 - math.exp(-ektv)
    # Leypoldt / Daugirdas standard Kt/V (no residual kidney urea clearance):
    # stdKt/V = (10080*a/t) / (a/eKt/V + 10080/(N*t) - 1)
    denominator = a / ektv + 10080.0 / (n * t_min) - 1.0
    if denominator <= 0:
        return round(ektv, 2), np.nan
    std = (10080.0 * a / t_min) / denominator
    return round(ektv, 2), round(std, 2)


def phosphate_session_increase(row):
    """Prefer more sessions when weekly dialysis time is under 12 hours."""
    weekly, sessions = weekly_dialysis_hours(row)
    if weekly is None or weekly >= STANDARD_DIALYSIS_HOURS_WEEK:
        return ""
    hours = float(row["Dialysis_Duration_Hours"])
    return (
        f"Weekly dialysis time is {weekly:.1f} h ({sessions:.0f} x {hours:.1f} h), under "
        f"{STANDARD_DIALYSIS_HOURS_WEEK:.0f} h/week. Three 4-hour sessions remove about "
        f"{STANDARD_PHOSPHORUS_REMOVAL_MG} mg of phosphorus. For phosphate reduction, "
        "prefer increasing the number of sessions toward at least 12 h/week rather than "
        "relying on binders alone. "
    )


def maximal_phosphate_lowering(row):
    """Whether drug phosphate-lowering therapy is already at this CDSS ceiling.

    Reached only when sevelamer is at SEVELAMER_MAX_TABS and calcium carbonate
    is at the highest dose still allowed for the current corrected calcium
    (CA_CARBONATE_MAX_TABS while Ca is below CA_BINDER_NO_FURTHER; otherwise
    no further calcium binder). Missing doses are not treated as maximal.

    Returns (reached, gaps). gaps lists what is still short of the ceiling.
    """
    sev = row.get("Current_Sevelamer_Tabs")
    ca_tabs = row.get("Current_Ca_Carbonate_Tabs")
    ca = row.get("Corrected_Ca")
    gaps = []
    if pd.isna(sev) or int(sev) < SEVELAMER_MAX_TABS:
        have = "missing" if pd.isna(sev) else str(int(sev))
        gaps.append(f"sevelamer {have}/{SEVELAMER_MAX_TABS} tabs/d")
    if pd.isna(ca):
        gaps.append("corrected calcium missing, so the Ca-carbonate ceiling cannot be judged")
    elif float(ca) < CA_BINDER_NO_FURTHER:
        if pd.isna(ca_tabs) or int(ca_tabs) < CA_CARBONATE_MAX_TABS:
            have = "missing" if pd.isna(ca_tabs) else str(int(ca_tabs))
            gaps.append(
                f"Ca-carbonate {have}/{CA_CARBONATE_MAX_TABS} tabs/d "
                f"(still allowed while corrected Ca is {float(ca):.1f})"
            )
    return (len(gaps) == 0), gaps


CA_X_P_MAX = 55.0


def active_vitamin_d_phosphate_action(row):
    """Whether calcium and phosphate allow an increase in calcitriol or another active vitamin D.

    Calcitriol is increased only when both are known and their product (corrected Ca x phosphate)
    is <= 55, phosphate is <= 5.5, and corrected Ca is <= 9.5. Above 10.2, active vitamin D is
    contraindicated. Returns (action, text): increase, keep, stop, or blocked.
    """
    phosphate = row.get("Phosphate")
    ca = row.get("Corrected_Ca")
    caxp = row.get("Ca_x_P")
    if pd.isna(caxp) and pd.notna(phosphate) and pd.notna(ca):
        caxp = float(ca) * float(phosphate)
    if pd.isna(phosphate) or pd.isna(ca) or pd.isna(caxp):
        return "blocked", (
            "Corrected calcium or phosphate is missing: do not start or increase calcitriol. "
            f"An increase is allowed only when both are known and Ca x P is <= {CA_X_P_MAX:.0f}"
        )
    phosphate = float(phosphate)
    ca = float(ca)
    caxp = float(caxp)
    product_ok = caxp <= CA_X_P_MAX
    product_bit = (
        f"Ca x P is {caxp:.1f} (corrected Ca {ca:.1f} x phosphate {phosphate:.1f}), "
        + (
            f"which is <= {CA_X_P_MAX:.0f}. "
            if product_ok
            else f"which is above {CA_X_P_MAX:.0f}: do not start or increase calcitriol. "
        )
    )
    binders_max, gaps = maximal_phosphate_lowering(row)
    gap_txt = "; ".join(gaps) if gaps else "binder doses are not recorded"
    if ca > 10.2:
        return "stop", (
            product_bit
            + "Corrected Ca >10.2: calcitriol or another active vitamin D analog is contraindicated "
            "until hypercalcemia resolves, then restart at half the previous dose"
        )
    if not product_ok:
        extra = ""
        if phosphate > 6.5 and binders_max:
            extra = (
                " Phosphate is also >6.5 with maximal phosphate-lowering therapy already in place: "
                "stop calcitriol or a synthetic vitamin D analog, and restart at half the previous dose only after phosphate improves."
            )
        elif phosphate > PHOSPHATE_NORMAL_HIGH:
            extra = " Phosphate is also above 5.5, so active vitamin D must not be increased."
        return ("stop" if phosphate > 6.5 and binders_max else "keep"), product_bit + extra.strip()
    if phosphate > 6.5 and binders_max:
        return "stop", (
            product_bit
            + "Phosphate does not allow active vitamin D: phosphate is >6.5 and maximal phosphate-lowering therapy "
            f"is already in place (sevelamer >= {SEVELAMER_MAX_TABS} tabs/d and Ca-carbonate at its calcium-specific ceiling). "
            "Stop calcitriol or a synthetic vitamin D analog. After phosphate improves, restart at half the previous dose. "
            "Do not treat a value only slightly above 5.5 as this stop rule"
        )
    if phosphate > 6.5:
        return "keep", (
            product_bit
            + "Phosphate does not allow an increase in active vitamin D: phosphate is >6.5, but maximal phosphate-lowering therapy "
            f"is not reached ({gap_txt}). Intensify those binders first. "
            "The calcitriol stop rule applies only after that ceiling; do not increase calcitriol now"
        )
    if phosphate > PHOSPHATE_NORMAL_HIGH and binders_max:
        return "keep", (
            product_bit
            + "Phosphate does not allow an increase in active vitamin D: phosphate is above 5.5 but not above 6.5, "
            "and maximal phosphate-lowering therapy is already in place. Do not increase calcitriol. "
            "A dose already in use may be kept, not raised. When phosphate is later <=5.5 and Ca x P stays "
            f"<= {CA_X_P_MAX:.0f}, a low start is calcitriol 0.25 mcg thrice weekly, increased every 4-8 weeks "
            "only while calcium and phosphate stay controlled"
        )
    if phosphate > PHOSPHATE_NORMAL_HIGH:
        return "keep", (
            product_bit
            + "Phosphate does not allow an increase in active vitamin D: phosphate is above 5.5 but not above 6.5, "
            f"and binders are not yet maximal ({gap_txt}). Raise binders to that ceiling before treating the vitamin D dose "
            "as maximized or adding cinacalcet for phosphate. Do not increase calcitriol now"
        )
    if ca > 9.5:
        cina_status, cina_dose = cinacalcet_prescription(row)
        if cina_status == "on":
            nxt = next_cinacalcet_step(cina_dose)
            if nxt is None:
                cina_text = (
                    f"Cinacalcet is already prescribed at {cina_dose:.0f} mg/day, the 180 mg daily ceiling: "
                    "do not increase it; review adherence and calcium intake."
                )
            else:
                cina_text = (
                    f"Cinacalcet is already prescribed at {cina_dose:.0f} mg/day: "
                    "review adherence and consider increasing the dose "
                    f"(next step: {nxt} mg once daily, no faster than every 4 weeks) rather than restarting it."
                )
        elif cina_status == "off":
            cina_text = (
                "Cinacalcet is not prescribed: add it (start 30 mg once daily, "
                "only while corrected Ca is >=8.4) to avoid frank hypercalcemia."
            )
        else:
            cina_text = (
                "Current_Cinacalcet_mg_day is blank or missing: record the current dose "
                "before deciding whether to start or increase cinacalcet."
            )
        return "keep", (
            product_bit
            + "Phosphate and Ca x P would allow active vitamin D, but corrected Ca is >9.5: do not increase calcitriol. "
            + cina_text
        )
    return "increase", (
        product_bit
        + "Calcium and phosphate allow an increase in active vitamin D. "
        "First-line is calcitriol 0.25 mcg thrice weekly, increased every 4-8 weeks only while corrected Ca stays <=9.5, "
        f"phosphate stays <=5.5, and Ca x P stays <= {CA_X_P_MAX:.0f}. "
        "If PTH is still high near a physiologic cap of about 0.5-1 mcg/day, add a calcimimetic rather than pushing vitamin D further"
    )


# mcg per hemodialysis dose, thrice weekly. 0 = not prescribed. Blank = unknown.
VITD_STEPS = (0.25, 0.5, 0.75, 1.0, 1.5, 2.0)
VITD_COLUMN = "Current_Calcitriol_mcg"


def calcitriol_prescription(row):
    """Read Current_Calcitriol_mcg. Do not infer a prescription from a blank cell.

    Returns (status, mcg_per_dialysis_dose): on, off (0), or unknown.
    """
    index = getattr(row, "index", [])
    if VITD_COLUMN not in index:
        return "unknown", None
    dose = row.get(VITD_COLUMN)
    if pd.isna(dose):
        return "unknown", None
    try:
        dose = float(dose)
    except (TypeError, ValueError):
        return "unknown", None
    if dose <= 0:
        return "off", 0.0
    return "on", dose


def next_calcitriol_step(dose):
    for step in VITD_STEPS:
        if step > float(dose) + 1e-9:
            return step
    return None


def previous_calcitriol_step(dose):
    lower = [step for step in VITD_STEPS if step < float(dose) - 1e-9]
    return lower[-1] if lower else 0.0


def active_vitamin_d_recommendation(row, goal):
    """One calcitriol decision from the recorded dose plus the calcium-phosphate gate.

    goal is raise, reduce, or maintain. A blank dose is never treated as zero.
    """
    status, dose = calcitriol_prescription(row)
    action, gate = active_vitamin_d_phosphate_action(row)
    if status == "unknown":
        return (
            "Current_Calcitriol_mcg is blank, so it is not treated as zero and no start, "
            "increase, or stop dose is invented. Record mcg per hemodialysis dose, thrice weekly "
            "(0 if not prescribed; steps 0.25, 0.5, 0.75, 1, 1.5, 2). "
            + gate
        )
    recorded = (
        "Calcitriol is not prescribed (0). "
        if status == "off"
        else f"Recorded calcitriol is {dose:g} mcg per dialysis dose. "
    )
    if goal == "reduce":
        if status == "off":
            return recorded + "Do not start it while iPTH is below target. " + gate
        lower = previous_calcitriol_step(dose)
        if lower <= 0:
            return recorded + "Hold or stop it while iPTH is below target. Do not increase it. " + gate
        return (
            recorded
            + f"Reduce to {lower:g} mcg thrice weekly, or hold it, while iPTH is below target. "
            + gate
        )
    if action == "stop":
        if status == "off":
            return recorded + "Do not start it. " + gate
        half = dose / 2.0
        return (
            recorded
            + "Stop it now. If it is restarted after the blocker improves, use about half "
            f"({half:g} mcg per dialysis dose), not the current dose. "
            + gate
        )
    if action != "increase":
        if status == "off":
            return recorded + "Do not start it until corrected calcium, phosphate, and Ca x P allow it. " + gate
        return recorded + "Keep this dose; do not increase it. " + gate
    if goal == "maintain":
        if status == "off":
            return recorded + "iPTH is in the target band, so do not start calcitriol only to raise PTH. " + gate
        return recorded + "iPTH is in range; do not increase this dose. " + gate
    if status == "off":
        return (
            recorded
            + "Start 0.25 mcg thrice weekly after dialysis. Recheck calcium and phosphate in 1-2 weeks "
            "and iPTH every 4-8 weeks. "
            + gate
        )
    nxt = next_calcitriol_step(dose)
    if nxt is None:
        return (
            recorded
            + "This is the top step in this aid (2 mcg thrice weekly, about 0.9 mcg/day). "
            "Do not increase further; use a calcimimetic if PTH stays high. "
            + gate
        )
    return (
        recorded
        + f"The next step is {nxt:g} mcg thrice weekly, only while calcium, phosphate, and Ca x P stay allowed. "
        "Recheck every 4-8 weeks. "
        + gate
    )


# Daily cinacalcet steps only. A blank cell is unknown, never "not prescribed".
CINA_DAILY_STEPS = (30, 60, 90, 180)
CINA_COLUMN = "Current_Cinacalcet_mg"


def cinacalcet_prescription(row):
    """Read Current_Cinacalcet_mg_day. Do not infer a prescription from missing data.

    Returns (status, dose_mg):
      on      — a positive daily dose is recorded
      off     — the cell is numeric and 0 (or negative)
      unknown — the column is absent or the cell is blank/invalid
    """
    index = getattr(row, "index", [])
    if CINA_COLUMN not in index:
        return "unknown", None
    dose = row.get(CINA_COLUMN)
    if pd.isna(dose):
        return "unknown", None
    try:
        dose = float(dose)
    except (TypeError, ValueError):
        return "unknown", None
    if dose <= 0:
        return "off", 0.0
    return "on", dose


def next_cinacalcet_step(dose_mg):
    """Next daily step above the recorded dose, or None at the 180 mg ceiling."""
    for step in CINA_DAILY_STEPS:
        if dose_mg < step - 0.1:
            return step
    return None


def cinacalcet_titration_text(row, for_phosphate=False):
    """Start, step up, or refuse a dose change from the recorded cinacalcet column."""
    status, dose = cinacalcet_prescription(row)
    phosphate_note = (
        "Phosphate remains high after maximal phosphate-lowering therapy; cinacalcet also lowers serum phosphate modestly. "
        if for_phosphate
        else ""
    )
    if status == "unknown":
        return (
            phosphate_note
            + "Current_Cinacalcet_mg_day is blank or missing: do not write a new 30 mg start or a dose increase until the current dose is recorded"
        )
    if status == "off":
        return (
            phosphate_note
            + "Cinacalcet is not prescribed: start 30 mg orally once daily, then 60, 90, and at most 180 mg daily, "
            "no faster than every 4 weeks, and only while corrected Ca is ≥8.4. Do not use thrice-weekly cinacalcet. "
            "Etelcalcetide only after an inadequate cinacalcet response: stop cinacalcet for at least 7 days, then 5 mg IV thrice weekly, maximum 15 mg thrice weekly"
        )
    nxt = next_cinacalcet_step(dose)
    if nxt is None:
        return (
            phosphate_note
            + f"Cinacalcet is already prescribed at {dose:.0f} mg/day, the 180 mg daily ceiling: do not increase it. "
            "If the response is inadequate, stop cinacalcet for at least 7 days, then etelcalcetide 5 mg IV thrice weekly, maximum 15 mg thrice weekly"
        )
    return (
        phosphate_note
        + f"Cinacalcet is already prescribed at {dose:.0f} mg/day: increase to {nxt} mg once daily "
        "(do not restart at 30 mg), no faster than every 4 weeks, and only while corrected Ca is ≥8.4. "
        "Do not use thrice-weekly cinacalcet"
    )


def cinacalcet_low_calcium_action(row):
    """Hold/reduce only when a dose is actually recorded; otherwise do not guess."""
    status, dose = cinacalcet_prescription(row)
    if status == "on":
        return (
            f"Cinacalcet is prescribed at {dose:.0f} mg/day: hold or reduce it first. "
            "Calcimimetics lower serum calcium, and hypocalcemia became more common after they were introduced"
        )
    if status == "off":
        return "Cinacalcet is not prescribed (0 mg/day): do not start it while corrected calcium is low"
    return (
        "Current_Cinacalcet_mg_day is blank or missing: do not choose hold versus start until that dose is recorded"
    )


PTH_ULN_DEFAULT = 65.0
PTH_TARGET_LOW_MULT = 2.0
PTH_TARGET_HIGH_MULT = 9.0
PTH_PTHERECTOMY_THRESHOLD = 800.0  # pg/mL, severe refractory HPT

# IV iron thresholds (KDIGO 2026 / standard HD practice), single source of truth
IRON_LOAD_FERRITIN = 700.0   # hold iron above this ferritin
IRON_LOAD_TSAT = 40.0        # ... or at/above this TSAT
IRON_DEFICIENT_FERRITIN = 200.0  # absolute deficiency below this ferritin
IRON_DEFICIENT_TSAT = 20.0       # ... and this TSAT
IRON_INITIATE_FERRITIN = 500.0   # initiate/maintain up to this ferritin
IRON_INITIATE_TSAT = 30.0        # ... and this TSAT
IRON_REPLETION_COURSE_MG = 1000.0  # total elemental course, not a weekly order
IRON_MAINTENANCE_TARGET_MG = 100.0  # maintenance weekly target
IRON_MAX_ORDER_MG = 300.0  # review orders above this weekly dose
# KDIGO 2026 Rec 2.1 decides whether to give IV iron in G5HD. It does not
# pick a product or a vial. Split a ~1000 mg course by the labeled elemental
# vial. A 100 mg sucrose ampoule is not a ferric carboxymaltose or gluconate dose.
IRON_PRODUCTS = (
    {
        "id": "sucrose",
        "tokens": ("sucrose", "venofer", "\u0633\u0648\u06a9\u0631\u0648\u0632", "\u0648\u0646\u0648\u0641\u0631"),
        "label": "Iron sucrose",
        "vials_mg": (100,),
        "session_mg": 100,
        "repletion_sessions": 10,
        "maintenance_mg_week": 100,
        "schedule": (
            "100 mg IV on a hemodialysis session. Repletion is 10 x 100 mg "
            "(~1000 mg elemental), then recheck. Maintenance, when iron is still "
            "indicated, is one 100 mg ampoule once weekly"
        ),
    },
    {
        "id": "gluconate",
        "tokens": ("gluconate", "ferrlecit", "\u06af\u0644\u0648\u06a9\u0648\u0646\u0627\u062a"),
        "label": "Ferric gluconate",
        "vials_mg": (62.5,),
        "session_mg": 62.5,
        "repletion_sessions": 16,
        "maintenance_mg_week": 62.5,
        "schedule": (
            "62.5 mg elemental IV during hemodialysis. Repletion is 16 x 62.5 mg "
            "(~1000 mg). Maintenance, when still indicated, is one 62.5 mg ampoule once weekly"
        ),
    },
    {
        "id": "fcm",
        "tokens": ("carboxy", "fcm", "ferinject", "injectafer", "\u06a9\u0631\u0628\u0648\u06a9\u0633\u06cc", "\u0641\u0631\u06cc\u0646\u062c\u06a9\u062a"),
        "label": "Ferric carboxymaltose",
        "vials_mg": (500, 1000),
        "session_mg": None,
        "repletion_sessions": None,
        "maintenance_mg_week": None,
        "schedule": (
            "Labeled vials are 500 mg and 1000 mg, given as an infusion, not 100 mg "
            "each hemodialysis session. A ~1000 mg course is one 1000 mg vial or two "
            "500 mg vials separated by at least 7 days. There is no weekly 100 mg maintenance ampoule"
        ),
    },
    {
        "id": "derisomaltose",
        "tokens": ("derisomaltose", "isomaltoside", "monofer", "\u0645\u0648\u0646\u0648\u0641\u0631"),
        "label": "Ferric derisomaltose",
        "vials_mg": (500, 1000),
        "session_mg": None,
        "repletion_sessions": None,
        "maintenance_mg_week": None,
        "schedule": (
            "Labeled vials are 500 mg and 1000 mg as a single infusion. A ~1000 mg course "
            "is one 1000 mg vial or two 500 mg vials. Not a 100 mg weekly ampoule"
        ),
    },
    {
        "id": "dextran",
        "tokens": ("dextran", "cosmofer", "\u062f\u06a9\u0633\u062a\u0631\u0627\u0646"),
        "label": "Iron dextran",
        "vials_mg": (100,),
        "session_mg": 100,
        "repletion_sessions": 10,
        "maintenance_mg_week": 100,
        "schedule": (
            "100 mg elemental per hemodialysis session after a test dose (10 x 100 mg for "
            "~1000 mg). Hypersensitivity risk is higher than with sucrose or gluconate"
        ),
    },
    {
        "id": "ferumoxytol",
        "tokens": ("ferumoxytol", "feraheme"),
        "label": "Ferumoxytol",
        "vials_mg": (510,),
        "session_mg": 510,
        "repletion_sessions": 2,
        "maintenance_mg_week": None,
        "schedule": (
            "510 mg IV for 2 doses, 3 to 8 days apart (~1020 mg). Not a 100 mg weekly ampoule"
        ),
    },
)


def match_iron_product(name):
    """Return the labeled-vial spec for a product name, or None."""
    if pd.isna(name) or not str(name).strip():
        return None
    low = str(name).strip().lower()
    for spec in IRON_PRODUCTS:
        if any(token in low for token in spec["tokens"]):
            return spec
    return None


def iron_decision(ferritin, tsat):
    """Classify iron studies. Discordant pairs are not treated as overload."""
    if pd.isna(ferritin) or pd.isna(tsat):
        return "missing", "Iron studies incomplete - do not dose IV iron", None
    discordant = (
        (ferritin < IRON_DEFICIENT_FERRITIN and tsat >= IRON_LOAD_TSAT)
        or (ferritin > IRON_LOAD_FERRITIN and tsat < IRON_DEFICIENT_TSAT)
    )
    if discordant:
        return (
            "discordant",
            "Discordant ferritin and TSAT - repeat both before treating as overload or deficiency",
            None,
        )
    if ferritin > IRON_LOAD_FERRITIN or tsat >= IRON_LOAD_TSAT:
        return "hold", "Hold IV iron", 0.0
    if ferritin < IRON_DEFICIENT_FERRITIN and tsat < IRON_DEFICIENT_TSAT:
        return (
            "repletion",
            "Repletion course about 1000 mg elemental total, then reassess. Split that course by the labeled vial, not by a universal 100 mg ampoule",
            None,
        )
    if ferritin <= IRON_INITIATE_FERRITIN and tsat <= IRON_INITIATE_TSAT:
        return "maintain", "IV iron still indicated (G5HD: ferritin <=500 and TSAT <=30)", IRON_MAINTENANCE_TARGET_MG
    return (
        "none",
        (
            f"No new IV iron course (Ferritin > {IRON_INITIATE_FERRITIN:.0f} "
            f"or TSAT > {IRON_INITIATE_TSAT:.0f})"
        ),
        0.0,
    )


def pth_change_is_significant(previous, delta):
    """A >=30% change or an absolute change of >=150 pg/mL is meaningful."""
    if pd.isna(previous) or pd.isna(delta):
        return False
    previous = float(previous)
    if previous <= 0:
        return abs(float(delta)) >= 150.0
    return abs(float(delta)) >= 150.0 or abs(float(delta)) >= 0.3 * previous


def pth_target_bounds(pth_uln):
    """Return (low, high) pg/mL target bounds for a given PTH ULN."""
    try:
        uln = float(pth_uln)
    except (TypeError, ValueError):
        uln = np.nan
    if pd.isna(uln) or uln <= 0:
        uln = PTH_ULN_DEFAULT
    return PTH_TARGET_LOW_MULT * uln, PTH_TARGET_HIGH_MULT * uln


def feasible_eprex_doses(max_dose=30000):
    """Allowed weekly Eprex totals, plus 0 for a hold."""
    return [0] + [dose for dose in EPREX_WEEKLY_DOSES if dose <= max_dose]


def round_eprex_dose(target_dose, direction="nearest"):
    """Snap a calculated dose to the nearest attainable weekly dose.

    direction: "nearest" (ties go to the lower dose), "down" or "up".
    """
    target_dose = float(target_dose)
    if target_dose <= 0:
        return 0
    doses = feasible_eprex_doses(max(max_dose_for(target_dose), 30000))
    lower = [d for d in doses if d <= target_dose]
    upper = [d for d in doses if d >= target_dose]
    if direction == "down":
        return lower[-1] if lower else 0
    if direction == "up":
        return upper[0] if upper else doses[-1]
    if not lower:
        return upper[0]
    if not upper:
        return lower[-1]
    low, high = lower[-1], upper[0]
    if target_dose - low < high - target_dose:
        return low
    if high - target_dose < target_dose - low:
        return high
    return low


def max_dose_for(target_dose):
    """Upper bound used when building the feasible-dose list."""
    return 30000


def describe_eprex_dose(dose):
    """Human-readable ampoule breakdown of a weekly Eprex dose."""
    dose = int(dose)
    if dose <= 0:
        return "0 IU/wk (HOLD)"
    breakdown = EPREX_DOSE_BREAKDOWN.get(dose)
    if breakdown is None:
        allowed = ", ".join(str(item) for item in EPREX_WEEKLY_DOSES)
        return f"{dose} IU/wk (not an allowed weekly total; use {allowed})"
    return f"{dose} IU/wk ({breakdown})"


# ----------------------------------------------------------
# KDIGO 2026 ESA dosing for CKD G5D (3 sessions per week)
#   Initial  : 50-100 U/kg per session, 3 times weekly
#   Increase : +25 U/kg per session if Hb rise <1.0 g/dL after 4 weeks
#   Decrease : -10 to -25 U/kg per session if Hb rise >2.0 g/dL in 4 weeks
# Weekly doses are 3 x the per-session dose; the result is still
# snapped to 4000, 8000, 12000, 14000, 18000, 24000, or 30000 IU/week.
# ----------------------------------------------------------
EPREX_SESSIONS_PER_WEEK = 3
EPREX_INITIAL_U_PER_KG_DOSE = (50.0, 100.0)
EPREX_INCREASE_U_PER_KG_DOSE = 25.0
EPREX_DECREASE_U_PER_KG_DOSE = (10.0, 25.0)


def eprex_weekly_dose(weight_kg, units_per_kg_per_dose,
                      sessions_per_week=EPREX_SESSIONS_PER_WEEK):
    """Convert a per-session weight-based dose into an IU/week dose."""
    if weight_kg is None or pd.isna(weight_kg) or float(weight_kg) <= 0:
        return np.nan
    return float(units_per_kg_per_dose) * float(weight_kg) * int(sessions_per_week)


def weight_based_eprex_adjust(current_dose, weight_kg, units_per_kg_per_dose,
                              direction="up",
                              sessions_per_week=EPREX_SESSIONS_PER_WEEK):
    """Step the weekly dose by +/- N U/kg/session and snap to an ampoule dose.

    Returns NaN when the dry weight is missing, so callers can fall back to a
    percentage-based adjustment.
    """
    step = eprex_weekly_dose(weight_kg, units_per_kg_per_dose, sessions_per_week)
    if pd.isna(step):
        return np.nan
    if direction == "up":
        target = float(current_dose) + step
    else:
        target = float(current_dose) - step
    target = max(target, 0.0)
    return round_eprex_dose(target, direction)


def clean_and_prepare_data(file_path):
    """Read the input workbook, clean column names, and apply defaults."""
    file_path = Path(file_path).resolve()
    if not file_path.exists():
        raise FileNotFoundError(f"Input file not found at: {file_path}")

    with pd.ExcelFile(file_path) as excel_file:
        preferred = ["Input_Data", "Patient_Data"]
        sheet_name = next((n for n in preferred if n in excel_file.sheet_names), None)
        if sheet_name is None:
            raise ValueError(
                "Input workbook has no 'Input_Data' or 'Patient_Data' sheet. "
                f"Found sheets: {excel_file.sheet_names}"
            )
        preview = pd.read_excel(file_path, sheet_name=sheet_name, header=None, nrows=2)
        first = [str(v).strip() for v in preview.iloc[0].tolist()]
        header_row = 1 if "Patient_Name" not in first and "Patient_Name" in [str(v).strip() for v in preview.iloc[1].tolist()] else 0
        df = pd.read_excel(file_path, sheet_name=sheet_name, header=header_row)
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
        "iPTH_ULN": "PTH_ULN",
        "PTH_ULN_pg_mL": "PTH_ULN",
        "Prev_iPTH_pg_mL": "Previous_iPTH",
        "Prev_iPTH": "Previous_iPTH",
        "Previous_iPTH_pg_mL": "Previous_iPTH",
        "Potassium_mEq_L": "Potassium",
        "Dialysate_K_mEq_L": "Dialysate_K",
        "Dialysate_Na_mEq_L": "Dialysate_Na",
        "Current_Eprex_Dose_IU_week": "Current_Eprex_Dose",
        "Iron_Dose_mg_week": "Iron_Dose_per_week_mg",
        "Current_Iron_Dose_mg_week": "Iron_Dose_per_week_mg",
        "Iron_Ampoule_Dose_mg": "Iron_Ampoule_mg",
        "Iron_Product": "Iron_Product",
        "آمپول آهن در هفته": "Iron_Ampoules_per_week_input",
        "تعداد آمپول آهن در هفته": "Iron_Ampoules_per_week_input",
        "دوز آهن هفتگی": "Iron_Dose_per_week_mg",
        "Current_Ca_Carbonate_Tabs_day": "Current_Ca_Carbonate_Tabs",
        "Current_Sevelamer_Tabs_day": "Current_Sevelamer_Tabs",
        "Current_Cinacalcet_mg_day": "Current_Cinacalcet_mg",
        "Current_Cinacalcet_Dose_mg_day": "Current_Cinacalcet_mg",
        "Current_Cinacalcet_Dose_mg": "Current_Cinacalcet_mg",
        "Current_Cinacalcet_Regimen": "Current_Cinacalcet_mg",
        "Current_Calcitriol_mcg_dose": "Current_Calcitriol_mcg",
        "Current_Calcitriol_Dose_mcg": "Current_Calcitriol_mcg",
        "Current_Calcitriol_mcg_TIW": "Current_Calcitriol_mcg",
        "Serum_Na_mEq_L": "Sodium",
        "Serum_Na": "Sodium",
        "Pre_BUN_mg_dL": "Pre_BUN",
        "Predialysis_BUN": "Pre_BUN",
        "BUN_Pre": "Pre_BUN",
        "Post_BUN_mg_dL": "Post_BUN",
        "Postdialysis_BUN": "Post_BUN",
        "BUN_Post": "Post_BUN",
        "Post_HD_Weight_kg": "Post_HD_Weight",
        "Postdialysis_Weight": "Post_HD_Weight",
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
        "Dry_Weight": np.nan,
        "Pre_HD_Weight": np.nan,
        "Hb": np.nan,
        "Previous_Hb": np.nan,
        "Current_Eprex_Dose": 4000.0,
        "Iron_Dose_per_week_mg": 0.0,
        "Ferritin": 200.0,
        "TSAT": 25.0,
        "Total_Ca": 9.0,
        "Albumin": 4.0,
        "Phosphate": 4.5,
        "Previous_Phosphate": np.nan,
        "iPTH": 300.0,
        "PTH_ULN": PTH_ULN_DEFAULT,
        "Previous_iPTH": np.nan,
        "Potassium": 4.5,
        "Sodium": 138.0,
        "Current_Sevelamer_Tabs": 0,
        "Current_Ca_Carbonate_Tabs": 0,
        "Days_On_Aluminum": 0,
        "Dialysis_Duration_Hours": 4.0,
        "Dialysate_K": 2.0,
        "Dialysate_Na": 138.0,
        "Residual_Urine_Volume_mL_24h": 0.0,
        "IntraHD_Fluid_Intake_mL": 0.0,
        "PreHD_BP_Systolic": 130.0,
    }

    critical_columns = {
        "Dry_Weight", "Pre_HD_Weight", "Hb", "Ferritin", "TSAT",
        "Total_Ca", "Albumin", "Phosphate", "iPTH", "Potassium", "Kt_V",
        "Sodium", "Dialysate_K", "Dialysate_Na",
    }
    # These must stay missing rather than becoming a plausible-looking default.
    # Dialysate calcium is not an input: this aid does not choose a calcium bath.
    no_silent_default = {
        "Ferritin", "TSAT", "Total_Ca", "Albumin", "Phosphate", "iPTH",
        "Potassium", "Sodium", "Kt_V", "Pre_HD_Weight",
        "Dialysate_K", "Dialysate_Na",
    }
    flags = pd.Series([[] for _ in range(len(df))], index=df.index)
    eprex_dose_missing = pd.Series(False, index=df.index)

    for column, default_value in numeric_defaults.items():
        if column not in df.columns:
            if column in {"Dry_Weight", "Hb", "Current_Eprex_Dose"}:
                raise ValueError(f"Missing required column: {column}")
            df[column] = np.nan if column in no_silent_default else default_value
            if column in critical_columns or column in no_silent_default:
                flags = flags.apply(lambda f: f + [f"Missing column: {column}"])
            continue
        raw = df[column].map(_normalize_numeric_text)
        numeric = pd.to_numeric(raw, errors="coerce")
        if column in {"Dry_Weight", "Hb"}:
            invalid = ~np.isfinite(numeric)
            if column == "Dry_Weight":
                invalid |= numeric <= 0
            if invalid.any():
                rows = ", ".join(str(idx + header_row + 2) for idx in df.index[invalid])
                raise ValueError(f"Missing or invalid {column} in Excel row(s): {rows}")
        if column == "PTH_ULN":
            for idx in df.index:
                if pd.isna(numeric.at[idx]):
                    flags.at[idx].append(
                        f"Missing value: PTH_ULN (default {PTH_ULN_DEFAULT:.0f} used)"
                    )
        if column not in critical_columns and column not in {"PTH_ULN", "Current_Eprex_Dose"}:
            for idx in df.index:
                if pd.isna(numeric.at[idx]):
                    flags.at[idx].append(
                        f"Missing value: {column} (default {default_value} used)"
                    )
        if column in critical_columns:
            for idx in df.index:
                original = df.at[idx, column]
                formula = isinstance(original, str) and original.strip().startswith("=")
                # Kt/V may be an Excel formula. Judge it after Daugirdas runs.
                if column == "Kt_V" and (formula or pd.isna(original) or str(original).strip() == ""):
                    continue
                if pd.isna(original):
                    flags.at[idx].append(f"Missing value: {column}")
                elif pd.isna(numeric.at[idx]):
                    flags.at[idx].append(f"Invalid value: {column}={df.at[idx, column]!r}")
        if column in {"Previous_Phosphate", "Previous_iPTH"}:
            for idx in df.index:
                if pd.notna(df.at[idx, column]) and pd.isna(numeric.at[idx]):
                    flags.at[idx].append(
                        f"Invalid value: {column}={df.at[idx, column]!r}"
                    )
        if column == "Current_Eprex_Dose":
            # Keep the fact that no ESA dose was documented: the numeric
            # default is only a placeholder, and ESA-naive patients need the
            # 50-100 U/kg/dose starting range instead of a titration step.
            eprex_dose_missing = numeric.isna()
            for idx in df.index[eprex_dose_missing]:
                flags.at[idx].append("Missing value: Current_Eprex_Dose")
        if column in no_silent_default:
            df[column] = numeric
        else:
            df[column] = numeric.fillna(default_value)

    # Cinacalcet dose is required for hold-versus-start. Blank stays unknown;
    # it is never filled with 0.
    if CINA_COLUMN not in df.columns:
        df[CINA_COLUMN] = np.nan
        flags = flags.apply(lambda f: f + ["Missing column: Current_Cinacalcet_mg_day"])
    else:
        cina_raw = df[CINA_COLUMN].map(_normalize_numeric_text)
        cina_num = pd.to_numeric(cina_raw, errors="coerce")
        for idx in df.index:
            original = df.at[idx, CINA_COLUMN]
            if pd.isna(original) or str(original).strip() == "":
                flags.at[idx].append("Missing value: Current_Cinacalcet_mg_day")
            elif pd.isna(cina_num.at[idx]):
                flags.at[idx].append(
                    f"Invalid value: Current_Cinacalcet_mg_day={original!r}"
                )
        df[CINA_COLUMN] = cina_num

    # Calcitriol dose is required for start-versus-increase. Blank stays unknown.
    if VITD_COLUMN not in df.columns:
        df[VITD_COLUMN] = np.nan
        flags = flags.apply(lambda f: f + ["Missing column: Current_Calcitriol_mcg"])
    else:
        vitd_raw = df[VITD_COLUMN].map(_normalize_numeric_text)
        vitd_num = pd.to_numeric(vitd_raw, errors="coerce")
        for idx in df.index:
            original = df.at[idx, VITD_COLUMN]
            if pd.isna(original) or str(original).strip() == "":
                flags.at[idx].append("Missing value: Current_Calcitriol_mcg")
            elif pd.isna(vitd_num.at[idx]):
                flags.at[idx].append(
                    f"Invalid value: Current_Calcitriol_mcg={original!r}"
                )
        df[VITD_COLUMN] = vitd_num

    # The weekly ampoule count is derived, not entered: one dose column (the
    # weekly mg order) plus the ampoule strength is enough. Legacy sheets that
    # still carry a per-week ampoule count are converted once using the
    # ampoule strength, then dropped.
    legacy_ampoules = df.pop("Iron_Ampoules_per_week_input") if "Iron_Ampoules_per_week_input" in df else None
    if legacy_ampoules is not None:
        legacy = pd.to_numeric(legacy_ampoules.map(_normalize_numeric_text), errors="coerce")
        rows = (df["Iron_Dose_per_week_mg"] <= 0) & legacy.notna()
        df.loc[rows, "Iron_Dose_per_week_mg"] = (
            legacy[rows] * df.loc[rows, "Iron_Ampoule_mg"]
        ).round(0)

    # spKt/V from pre/post BUN and weights. The input sheet stores the same
    # expression as an Excel formula so the number is visible without a
    # hand calculation. Pandas does not evaluate that formula, so the
    # engine recomputes it here and uses that result.
    for column in ("Pre_BUN", "Post_BUN", "Post_HD_Weight"):
        if column not in df.columns:
            df[column] = np.nan
        else:
            df[column] = pd.to_numeric(df[column].map(_normalize_numeric_text), errors="coerce")
    calculated_ktv = []
    ktv_source = []
    urr_values = []
    for idx in df.index:
        pre_bun = df.at[idx, "Pre_BUN"]
        post_bun = df.at[idx, "Post_BUN"]
        post_wt = df.at[idx, "Post_HD_Weight"]
        pre_wt = df.at[idx, "Pre_HD_Weight"]
        ktv = daugirdas_spktv(
            pre_bun,
            post_bun,
            df.at[idx, "Dialysis_Duration_Hours"],
            pre_wt,
            post_wt,
        )
        components = [pre_bun, post_bun, post_wt, pre_wt]
        any_component = any(pd.notna(v) for v in components)
        all_components = all(pd.notna(v) for v in components)
        if any_component and not all_components:
            flags.at[idx].append(
                "Incomplete adequacy inputs: need Pre_BUN, Post_BUN, "
                "Pre_HD_Weight, and Post_HD_Weight"
            )
        if all_components and pd.isna(ktv):
            flags.at[idx].append(
                "Daugirdas spKt/V could not be calculated "
                "(check BUN ratio, session hours, and that post-weight is not above pre-weight)"
            )
        entered = df.at[idx, "Kt_V"] if "Kt_V" in df.columns else np.nan
        if pd.notna(ktv):
            rounded = round(float(ktv), 2)
            if pd.notna(entered) and abs(float(entered) - rounded) > 0.15:
                flags.at[idx].append(
                    f"Entered Kt/V {float(entered):.2f} replaced by Daugirdas spKt/V {rounded:.2f}"
                )
            calculated_ktv.append(rounded)
            ktv_source.append("Daugirdas")
            urr_values.append(round((1.0 - float(post_bun) / float(pre_bun)) * 100.0, 1))
        else:
            calculated_ktv.append(entered if pd.notna(entered) else np.nan)
            ktv_source.append("entered" if pd.notna(entered) else "")
            urr_values.append(np.nan)
            if pd.isna(entered):
                flags.at[idx].append(
                    "Missing Kt/V: enter Pre_BUN, Post_BUN, and Post_HD_Weight "
                    "(the sheet formula fills Kt/V) or type Kt/V directly"
                )
    df["Kt_V"] = calculated_ktv
    df["Kt_V_Source"] = ktv_source
    df["URR_percent"] = urr_values

    # Plausibility checks for values that would corrupt downstream dosing math.
    range_rules = {
        "Dry_Weight": (20.0, 200.0),
        "Hb": (2.0, 25.0),
        "TSAT": (0.0, 100.0),
        "Potassium": (1.0, 10.0),
        "Ferritin": (0.0, 10000.0),
        "Iron_Dose_per_week_mg": (0.0, 1000.0),
        "Iron_Ampoule_mg": (10.0, 1000.0),
        "Dialysis_Duration_Hours": (1.0, 12.0),
        "Previous_Phosphate": (0.5, 20.0),
        "Previous_iPTH": (1.0, 3000.0),
        "PTH_ULN": (5.0, 500.0),
        "Dialysate_K": (0.0, 4.0),
        "Dialysate_Na": (120.0, 160.0),
        "Albumin": (1.0, 6.0),
        "Total_Ca": (4.0, 15.0),
        "Phosphate": (0.5, 20.0),
        "iPTH": (1.0, 5000.0),
        "Kt_V": (0.2, 3.0),
        "Sodium": (110.0, 180.0),
        "Previous_Hb": (2.0, 25.0),
    }
    for column, (low, high) in range_rules.items():
        if column in df.columns:
            bad = (df[column] < low) | (df[column] > high)
            for idx in df.index[bad]:
                note = f"Out of range: {column}={df.at[idx, column]}"
                if column == "Albumin" and df.at[idx, column] > 6.0:
                    note += " (albumin >6 may be g/L, not g/dL)"
                if column == "Kt_V" and df.at[idx, column] > 2.2:
                    note += " (implausibly high - verify the calculation)"
                flags.at[idx].append(note)

    df["Current_Eprex_Dose_Missing"] = eprex_dose_missing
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
            parsed = df[column].apply(parse_boolean)
            unknown = parsed.isna()
            for idx in df.index[unknown]:
                flags.at[idx].append(
                    f"Invalid value: {column}={df.at[idx, column]!r} (treated as False)"
                )
            df[column] = parsed.fillna(False).astype(bool)
    df["Input_Data_Flags"] = flags.apply(lambda f: "; ".join(f) if f else "OK")

    return df


def generate_narrative_report(row):
    """Generates an organized, clinical consultation-grade summary note for each patient."""
    if bool(row.get("Current_Eprex_Dose_Missing", False)):
        current_eprex_text = "not documented (ESA-naive)"
    else:
        current_eprex_text = f"{int(row['Current_Eprex_Dose'])} IU/wk"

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
        f"     * Gradient: {row['Sodium_Gradient'] if pd.notna(row['Sodium_Gradient']) else 'not calculated'} mEq/L ({row['Sodium_Gradient_Alert']})\n"
        f"   - Recommendation: {row['Fluid_Management_Plan']}\n"
        f"   - Dialysate Na Suggestion: {row['Suggested_Dialysate_Na']}\n\n"
        f"2. ANEMIA & Erythropoetin (ESA) TITRATION:\n"
        f"   - Hemoglobin: {row['Hb']} g/dL{delta_hb_str} | "
        f"Current Eprex: {current_eprex_text}\n"
        f"   - Iron: Ferritin = {row['Ferritin']} ng/mL | TSAT = {row['TSAT']}%\n"
        f"   - Erythropoetin Titration Plan: {row['Eprex_Titration_Plan']}\n"
        f"   - Iron Plan: {row.get('Iron_Plan', row['Iron_Management_Plan'])}\n\n"
        f"3. BONE MINERAL METABOLISM & PHOSPHATE CONTROL:\n"
        f"   - Corrected Calcium: {row['Corrected_Ca']} mg/dL | "
        f"Serum Phosphate: {row['Phosphate']} mg/dL{delta_p_str}\n"
        f"   - Phosphate Trend: {row['Phosphate_Trend']}\n"
        f"   - Ca x P Product: {row['Ca_x_P']} | Albumin: {row['Albumin']} g/dL | "
        f"Intact PTH: {row['iPTH']} pg/mL{delta_pth_str} "
        f"(target {row.get('PTH_Target', '2-9x ULN')})\n"
        f"   - PTH Trend: {row['PTH_Trend']}\n"
        f"   - Current Binders: Sevelamer ({int(row['Current_Sevelamer_Tabs'])} tabs/d), "
        f"Ca-Carbonate ({int(row['Current_Ca_Carbonate_Tabs'])} tabs/d)\n"
        f"   - Calcium-based binder load: {int(row['Elemental_Ca_mg_day'])} mg/d elemental Ca "
        f"(Ca-Carbonate tabs: {int(row['Current_Ca_Carbonate_Tabs'])}/d) | "
        f"   - Phosphate Binder Plan (Sevelamer / Ca-Carbonate): {row['Phosphate_Management']}\n"
        f"   - CKD-MBD / Vitamin D / Calcimimetic Plan: {row['CKD_MBD_Recommendation']}\n\n"
        f"4. ELECTROLYTES & DIALYSIS ADEQUACY:\n"
        f"   - Serum Potassium: {row['Potassium']} mEq/L "
        f"(Digoxin: {'Yes' if row['Takes_Digoxin'] else 'No'} | "
        f"RAASi: {'Yes' if row['Takes_RAAS'] else 'No'})\n"
        f"   - Recommended Potassium Bath: {row['Potassium_Bath_Rx']}\n"
        f"   - Dialysis Adequacy (spKt/V): {row['Kt_V']} ({row['Dialysis_Adequacy']})"
        + (
            ""
            if pd.isna(row.get("URR_percent"))
            else f" | URR {row['URR_percent']}%"
        )
        + (f" [{row['Kt_V_Source']}]" if row.get("Kt_V_Source") else "")
        + "\n"
        f"   - Equilibrated eKt/V: {_fmt_or_na(row.get('eKt_V'))} | "
        f"Weekly stdKt/V: {_fmt_or_na(row.get('stdKt_V'))} "
        f"({row.get('StdKt_V_Adequacy', 'not calculated')})\n"
        f"----------------------------------------------------------------------\n"
        f"Note: This report is an algorithmic clinical decision aid and requires\n"
        f"validation by the attending nephrologist / physician before execution.\n"
    )
    return note


def _fmt_or_na(value):
    return "not calculated" if pd.isna(value) else f"{float(value):.2f}"


def _summary_value(value, missing="not recorded"):
    if pd.isna(value) or value == "":
        return missing
    if isinstance(value, float) and value == int(value):
        return str(int(value))
    return str(value)


def _brief(text, sentences=2):
    text = " ".join(str(text or "").split())
    parts = [part.strip() for part in text.split(". ") if part.strip()]
    if not parts:
        return ""
    chosen = parts[:sentences]
    out = ". ".join(chosen)
    if not out.endswith("."):
        out += "."
    return out


def treatment_summary_frame(df):
    """Short English row: dialysis settings, Eprex, iron ampoule, binders, calcitriol, cinacalcet. No labs, no ID."""
    records = []
    for _, row in df.iterrows():
        weekly, sessions = weekly_dialysis_hours(row)
        if weekly is None:
            schedule = "Session length not recorded"
        else:
            hours = float(row["Dialysis_Duration_Hours"])
            schedule = f"{hours:g} h x {sessions:.0f} = {weekly:.1f} h/week"
        dialysis_bits = [
            schedule,
            f"Na: {_summary_value(row.get('Suggested_Dialysate_Na'), '')}",
            f"K bath: {_summary_value(row.get('Potassium_Bath_Rx'), '')}",
            "Kt/V {}{}: {}".format(
                _summary_value(row.get("Kt_V")),
                "" if pd.isna(row.get("URR_percent")) else f" (URR {row['URR_percent']}%)",
                _summary_value(row.get("Dialysis_Adequacy"), ""),
            ),
            f"eKt/V {_summary_value(row.get('eKt_V'))} | stdKt/V {_summary_value(row.get('stdKt_V'))}",
        ]
        fluid = str(row.get("Fluid_Management_Plan") or "")
        if fluid and "Routine fluid" not in fluid:
            dialysis_bits.append(fluid)
        phosphate = row.get("Phosphate")
        if (
            weekly is not None
            and weekly < STANDARD_DIALYSIS_HOURS_WEEK
            and pd.notna(phosphate)
            and float(phosphate) > 5.5
        ):
            dialysis_bits.append(
                f"High phosphate and weekly time under {STANDARD_DIALYSIS_HOURS_WEEK:.0f} h: "
                "increase sessions toward at least 12 h/week "
                f"(3 x 4 h removes about {STANDARD_PHOSPHORUS_REMOVAL_MG} mg phosphorus) "
                "before relying on binders alone."
            )
        phosphate_plan = str(row.get("Phosphate_Management") or "")
        marker = "rather than relying on binders alone. "
        if phosphate_plan.startswith("Weekly dialysis time") and marker in phosphate_plan:
            phosphate_plan = phosphate_plan.split(marker, 1)[1]
        cina = row.get("Current_Cinacalcet_mg")
        if pd.isna(cina):
            cina_txt = "not recorded"
        elif float(cina) == 0:
            cina_txt = "not prescribed"
        else:
            cina_txt = f"{_summary_value(cina)} mg/day"
        vitd = row.get("Current_Calcitriol_mcg")
        if pd.isna(vitd):
            vitd_txt = "not recorded"
        elif float(vitd) == 0:
            vitd_txt = "not prescribed"
        else:
            vitd_txt = f"{_summary_value(vitd)} mcg/session"
        eprex_now = row.get("Current_Eprex_Dose")
        eprex_prefix = (
            f"Now {float(eprex_now):.0f} IU/week. " if pd.notna(eprex_now) else "Current Eprex dose not recorded. "
        )
        binders_now = (
            f"Now Ca-carbonate {_summary_value(row.get('Current_Ca_Carbonate_Tabs'))} tabs/day, "
            f"sevelamer {_summary_value(row.get('Current_Sevelamer_Tabs'))} tabs/day. "
        )
        mbd = str(row.get("CKD_MBD_Recommendation") or "")
        pieces = [part.strip() for part in mbd.split(". ") if part.strip()]
        cina_pieces = [part for part in pieces if "cinacalcet" in part.lower()]
        vitd_pieces = [part for part in pieces if "cinacalcet" not in part.lower()]
        calcitriol_plan = f"Now {vitd_txt}. " + ". ".join(vitd_pieces)
        cinacalcet_plan = f"Now {cina_txt}. " + ". ".join(cina_pieces)
        records.append({
            "Patient": row.get("Patient_Name"),
            "Dialysis": " ".join(bit for bit in dialysis_bits if bit),
            "Eprex": eprex_prefix + _summary_value(row.get("Eprex_Titration_Plan"), ""),
            "Iron": _summary_value(row.get("Iron_Management_Plan"), ""),
            "Binders": binders_now + _brief(phosphate_plan, 2),
            "Calcitriol": _brief(calcitriol_plan, 2),
            "Cinacalcet": _brief(cinacalcet_plan, 2),
        })
    return pd.DataFrame.from_records(records)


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

    def _weekly_vial_count(row):
        """Ampoules of the vial size written on the sheet. Blank if no weekly order."""
        weekly = row.get("Iron_Dose_per_week_mg")
        entered = row.get("Iron_Ampoule_mg")
        if pd.isna(weekly) or weekly <= 0 or pd.isna(entered) or float(entered) <= 0:
            return np.nan
        return int(np.ceil(float(weekly) / float(entered)))

    df["Iron_Ampoules_per_week"] = df.apply(_weekly_vial_count, axis=1)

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
        if pd.isna(gradient):
            return "Not assessed - serum Na or dialysate Na missing"
        if gradient > 5.0:
            return "High positive gradient - risk of post-HD thirst & high IDWG"
        if gradient > 3.0:
            return "Above normal gradient (>3) - monitor thirst"
        if gradient < -3.0:
            return "Negative gradient - risk of cramps & hypotension"
        if gradient < 0:
            return "Slightly negative gradient - monitor cramps"
        return "Normal gradient (0 to +3 mEq/L) / No gradient alert"

    df["Sodium_Gradient_Alert"] = df["Sodium_Gradient"].apply(evaluate_sodium_gradient_alert)

    def suggest_dialysate_sodium(row):
        na = row["Sodium"]
        current = row.get("Dialysate_Na")
        cur_txt = (
            f"{float(current):.0f} mEq/L" if pd.notna(current) else "not documented"
        )
        hypo = row["Recurrent_Intradialytic_Hypotension"]
        if pd.isna(na) or pd.isna(current):
            return (
                "Serum Na or dialysate Na not documented - do not assume 138; "
                "individualize after the lab is recorded"
            )
        gradient = float(current) - float(na)

        def target_na():
            # Aim for the middle of the normal gradient (0 to +3 mEq/L): +1.5
            t = float(na) + 1.5
            t = min(145.0, max(136.0, t))
            return round(t * 2) / 2.0

        tgt = target_na()
        tgt_txt = f"{tgt:g} mEq/L"
        if na < 135.0:
            return (
                f"Current dialysate Na {cur_txt}: for clinician review, suggested "
                f"dialysate Na {tgt_txt} (serum Na {float(na):.0f} + 1.5; keep gradient "
                "0 to +3, avoid high positive gradient)"
            )
        if na > 145.0:
            return (
                f"Current dialysate Na {cur_txt}: for clinician review, assess "
                f"hypernatremia and individualize; suggested dialysate Na {tgt_txt} "
                "(capped at 145)"
            )
        if gradient > 5.0:
            return (
                f"Do not continue current setting: dialysate Na {cur_txt} is "
                f"{gradient:+.1f} mEq/L above serum Na {float(na):.0f}. Lower dialysate "
                f"Na to {tgt_txt} (serum Na + 1.5) to keep the gradient in the normal "
                "0 to +3 mEq/L (high positive gradient causes post-HD thirst and high IDWG)"
            )
        if gradient < -3.0:
            return (
                f"Do not continue current setting: dialysate Na {cur_txt} is "
                f"{gradient:+.1f} mEq/L below serum Na {float(na):.0f}. Raise dialysate "
                f"Na to {tgt_txt} (serum Na + 1.5) to keep the gradient in the normal "
                "0 to +3 mEq/L and avoid cramps and intradialytic hypotension"
            )
        if hypo:
            return (
                f"Current dialysate Na {cur_txt}: for clinician review, consider Na "
                f"modeling or {tgt_txt} (serum Na + 1.5)"
            )
        if gradient > 3.0:
            return (
                f"Current dialysate Na {cur_txt}: gradient {gradient:+.1f} mEq/L is "
                f"above the normal 0 to +3 mEq/L - suggested dialysate Na {tgt_txt} "
                "(serum Na + 1.5); monitor thirst and IDWG"
            )
        if gradient >= 0:
            return (
                f"Continue current setting ({cur_txt}): gradient {gradient:+.1f} mEq/L is "
                "within the normal 0 to +3 mEq/L; monitor gradient"
            )
        return (
            f"Continue current setting ({cur_txt}): gradient {gradient:+.1f} mEq/L is "
            "slightly negative (acceptable down to -3); monitor cramps"
        )

    df["Suggested_Dialysate_Na"] = df.apply(suggest_dialysate_sodium, axis=1)

    def recommended_dialysate_na(row):
        na = row["Sodium"]
        cur = row.get("Dialysate_Na")
        if pd.isna(na) or pd.isna(cur):
            return np.nan
        grad = float(cur) - float(na)
        if -3.0 <= grad <= 3.0:
            return float(cur)
        t = min(145.0, max(136.0, float(na) + 1.5))
        return round(t * 2) / 2.0

    df["Recommended_Dialysate_Na"] = df.apply(recommended_dialysate_na, axis=1)

    def create_fluid_management_plan(row):
        plans = []
        if row["IDWG_%"] < 0:
            plans.append("Weight below dry weight: reassess dry weight and nutritional status before UF")
        elif row["IDWG_%"] > 5.7 or row["UFR_mL_kg_h"] > 13.0:
            plans.append("Dietary sodium restriction (<2g/d), dry weight review, consider longer session")
        elif row["IDWG_%"] > 4.0:
            plans.append("Dietary sodium and fluid counseling")
        if pd.notna(row["Sodium_Gradient"]) and row["Sodium_Gradient"] > 5.0:
            plans.append("Lower dialysate Na to reduce post-dialysis thirst")
        if row["Residual_Urine_Volume_mL_24h"] >= 500:
            plans.append("Preserve residual renal function (avoid nephrotoxic insults)")
        return "; ".join(plans) if plans else "Routine fluid and sodium balance monitoring"

    df["Fluid_Management_Plan"] = df.apply(create_fluid_management_plan, axis=1)

    df["Corrected_Ca"] = (df["Total_Ca"] + 0.8 * (4.0 - df["Albumin"])).round(2)
    df["Ca_x_P"] = (df["Corrected_Ca"] * df["Phosphate"]).round(2)
    # Elemental calcium delivered by Ca-Carbonate 500 mg tablets (~200 mg Ca
    # each). Used to flag an excessive calcium-based binder load (KDIGO 2017
    # Rec 4.1.6: restrict the dose of calcium-based phosphate binders).
    df["Elemental_Ca_mg_day"] = (
        df["Current_Ca_Carbonate_Tabs"].clip(lower=0) * 200
    ).round(0)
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
            if curr > PHOSPHATE_NORMAL_HIGH:
                return (
                    f" Trend: rising (+{delta:.1f} mg/dL from {prev:.1f}) - reinforce dietary "
                    "phosphorus restriction and review binder adherence."
                )
            return (
                f" Trend: rising (+{delta:.1f} mg/dL from {prev:.1f}) - monitor closely; "
                "recheck phosphate in 2-4 weeks."
            )
        if delta <= -0.5:
            if curr > PHOSPHATE_NORMAL_HIGH:
                return (
                    f" Trend: improving ({delta:.1f} mg/dL from {prev:.1f}) - continue current "
                    "regimen and recheck in 2-4 weeks."
                )
            if curr <= PHOSPHATE_TREND_HOLD:
                return (
                    f" Trend: decreasing ({delta:.1f} mg/dL from {prev:.1f}) toward the lower "
                    "half of the normal range."
                )
            return (
                f" Trend: decreasing ({delta:.1f} mg/dL from {prev:.1f}) - continue, consider "
                f"cautious binder de-escalation only if P approaches < "
                f"{PHOSPHATE_HOLD_THRESHOLD:.1f}."
            )
        return f" Trend: stable ({delta:+.1f} mg/dL from {prev:.1f})."

    def titrate_eprex(row):
        hb = row["Hb"]
        delta = row["Delta_Hb"]
        current_dose = row["Current_Eprex_Dose"]
        if bool(row.get("Current_Eprex_Dose_Missing", False)):
            current_dose = np.nan
        ferr = row["Ferritin"]
        tsat = row["TSAT"]
        weight = row.get("Dry_Weight")
        has_weight = pd.notna(weight) and float(weight) > 0

        # KDIGO 2026 Rec 2.1 (CKD G5HD): initiate iron if ferritin <=500 and TSAT <=30%
        iron_deficiency = (
            pd.notna(ferr) and pd.notna(tsat)
            and ferr <= IRON_INITIATE_FERRITIN and tsat <= IRON_INITIATE_TSAT
        )

        def next_dose(units_per_kg, direction):
            """Step the dose by N U/kg/session; fall back to 25% without weight.

            A calculated cut that no marketed ampoule can match (for example
            8000 toward 6000) is replaced by the next lower attainable dose.
            """
            if has_weight:
                snapped = weight_based_eprex_adjust(
                    current_dose, weight, units_per_kg, direction
                )
            else:
                pct = units_per_kg / 100.0
                target = current_dose * (1 + pct) if direction == "up" else current_dose * (1 - pct)
                snapped = round_eprex_dose(max(target, 0.0), direction)
            if (
                direction == "down"
                and pd.notna(current_dose)
                and current_dose > 0
                and snapped < 0.75 * float(current_dose)
            ):
                milder = [
                    dose for dose in feasible_eprex_doses()
                    if dose < float(current_dose)
                ]
                if milder:
                    snapped = milder[-1]
            return snapped

        def basis(units_per_kg, direction):
            verb = "Increase" if direction == "up" else "Decrease"
            if has_weight:
                per_dose = units_per_kg * float(weight)
                return (
                    f"{verb} by {units_per_kg:.0f} U/kg/dose = {per_dose:.0f} IU/dose x "
                    f"{EPREX_SESSIONS_PER_WEEK} sessions/wk at {float(weight):.1f} kg"
                )
            return f"{verb} by {units_per_kg:.0f}% (dry weight missing)"

        if pd.isna(current_dose):
            low_kg, high_kg = EPREX_INITIAL_U_PER_KG_DOSE
            # KDIGO 2026 Rec 3.2.1 (2D): on dialysis, consider starting ESA
            # when Hb is about <=9.0-10.0, after correctable causes are addressed.
            # Do not propose a start when Hb is already above 10.
            if pd.notna(hb) and float(hb) > 10.0:
                iron_note = ""
                if iron_deficiency:
                    iron_note = (
                        " Iron studies still meet the G5HD iron-start threshold "
                        "(ferritin <=500 and TSAT <=30%); treat iron separately."
                    )
                return (
                    f"Do not start Erythropoetin: Hb {float(hb):.1f} g/dL is above 10.0 "
                    "(initiation is for Hb about <=9.0-10.0 "
                    "after correctable causes). No current ESA dose is documented."
                    + iron_note
                )
            if iron_deficiency:
                return (
                    "No current ESA dose documented and Hb is <=10.0. REPLETE IRON first "
                    f"(ferritin <=500 and TSAT <=30%) and then start Erythropoetin at "
                    f"{low_kg:.0f}-{high_kg:.0f} U/kg/dose {EPREX_SESSIONS_PER_WEEK} times weekly "
                )
            if has_weight:
                start = round_eprex_dose(
                    eprex_weekly_dose(float(weight), low_kg), "up"
                )
                return (
                    "Start Erythropoetin: "
                    f"{low_kg:.0f}-{high_kg:.0f} U/kg/dose {EPREX_SESSIONS_PER_WEEK} times weekly. "
                    f"Suggested starting dose at {float(weight):.1f} kg (low end): "
                    f"{describe_eprex_dose(start)}."
                )
            return (
                "No current ESA dose documented and dry weight missing, but Hb is <=10.0: "
                f"start {low_kg:.0f}-{high_kg:.0f} U/kg/dose {EPREX_SESSIONS_PER_WEEK} times weekly "
                "once weight is recorded)."
            )

        if hb > 13.0:
            return (
                "HOLD Erythropoetin immediately (Hb > 13.0 g/dL). "
                "Monitor weekly; re-evaluate when Hb < 11.5 at the next lower attainable dose "
                f"({describe_eprex_dose(round_eprex_dose(current_dose * 0.75, 'down'))})."
            )

        if pd.notna(delta) and delta > 2.0:
            new_dose = next_dose(EPREX_DECREASE_U_PER_KG_DOSE[0], "down")
            return (
                f"Reduce Erythropoetin: {basis(EPREX_DECREASE_U_PER_KG_DOSE[0], 'down')} "
                "(10-25 U/kg/dose permitted; using the lower step) "
                f"(rapid rise +{delta:.1f} g/dL in 4 wk, >2.0 g/dL). "
                f"New dose: {describe_eprex_dose(new_dose)}."
            )

        if pd.notna(delta) and delta < 1.0 and hb < 10.0:
            if iron_deficiency:
                return (
                    f"Maintain Erythropoetin ({describe_eprex_dose(current_dose)}) & REPLETE IRON first "
                    "(ferritin <=500 and TSAT <=30%). Poor Hb response "
                    f"({delta:+.1f} g/dL in 4 wk) is likely iron-related."
                )
            new_dose = next_dose(EPREX_INCREASE_U_PER_KG_DOSE, "up")
            return (
                f"Increase Erythropoetin: {basis(EPREX_INCREASE_U_PER_KG_DOSE, 'up')} "
                f"(Hb change {delta:+.1f} g/dL over 4 wk; rise <1.0 g/dL). "
                f"New dose: {describe_eprex_dose(new_dose)}."
            )

        # Table 7 does not increase the dose merely because Hb is still <10.
        # A step-up requires a documented 4-week rise of <1.0 g/dL (handled above).
        if hb < 10.0:
            iron_note = ""
            if iron_deficiency:
                iron_note = (
                    " Iron studies meet the G5HD start threshold (ferritin <=500 and "
                    "TSAT <=30%); replete iron separately."
                )
            if pd.isna(delta):
                return (
                    f"Maintain Erythropoetin ({describe_eprex_dose(current_dose)}). "
                    f"Hb {float(hb):.1f} g/dL is below 10.0, but the 4-week Hb change is not "
                    "documented. Table 7 increases epoetin by 25 U/kg/dose only if the rise "
                    "is <1.0 g/dL after 4 weeks; do not escalate on the Hb level alone."
                    + iron_note
                )
            return (
                f"Maintain Erythropoetin ({describe_eprex_dose(current_dose)}). "
                f"Hb {float(hb):.1f} g/dL is below 10.0, but the 4-week rise was "
                f"{delta:+.1f} g/dL (not <1.0). Table 7 does not increase the dose when "
                "the rise was adequate; being below the usual target is not itself a step-up."
                + iron_note
            )

        if 10.0 <= hb <= 11.5:
            text = (
                f"Maintain current Erythropoetin dose ({describe_eprex_dose(current_dose)}) - "
                "Target Hb 10.0-11.5 met."
            )
            if pd.notna(delta) and delta < 1.0:
                text += (
                    f" Hb change {delta:+.1f} g/dL over 4 wk (rise <1.0) while Hb is still "
                    "inside 10.0-11.5: do not increase the dose for a small rise inside the target."
                )
            return text

        if 11.5 < hb <= 13.0:
            new_dose = next_dose(EPREX_DECREASE_U_PER_KG_DOSE[0], "down")
            return (
                f"Reduce Erythropoetin: {basis(EPREX_DECREASE_U_PER_KG_DOSE[0], 'down')} "
                "(target exceeded, Hb > 11.5 g/dL). "
                f"New dose: {describe_eprex_dose(new_dose)}."
            )

        return f"Continue Erythropoetin {describe_eprex_dose(current_dose)}; monitor monthly Hb."

    def _mg_text(value):
        value = float(value)
        return str(int(value)) if value == int(value) else f"{value:g}"

    def _iron_note(spec):
        """Product-specific caution. Hypophosphatemia applies to the large-vial irons."""
        if spec is None:
            return "Name the iron product before choosing an interval."
        if spec["id"] in {"fcm", "derisomaltose"}:
            return (
                "May cause hypophosphatemia, especially in people with early CKD "
                "and kidney transplant recipients."
            )
        if spec["id"] == "dextran":
            return "Higher hypersensitivity risk. Give a test dose before the first full ampoule."
        if spec["id"] == "ferumoxytol":
            return "Observe for hypersensitivity. Can interfere with MRI for about 3 months."
        return "Hypophosphatemia is uncommon with this product."

    def _iron_regimen(name, spec, vial, kind):
        """Dose and interval from the sheet vial and the named product."""
        large = spec is not None and spec["id"] in {"fcm", "derisomaltose", "ferumoxytol"}
        large = large or vial >= 250
        if spec is not None and spec["id"] == "ferumoxytol" and kind == "repletion":
            return (
                f"{name}: 2 x {_mg_text(vial)} mg IV, 3 to 8 days apart, then recheck ferritin and TSAT."
            )
        if large:
            if kind == "repletion":
                n = max(1, int(np.ceil(IRON_REPLETION_COURSE_MG / vial)))
                total = n * vial
                if n == 1:
                    return (
                        f"{name}: 1 x {_mg_text(vial)} mg as a single IV infusion, "
                        "then recheck ferritin and TSAT."
                    )
                return (
                    f"{name}: {n} x {_mg_text(vial)} mg IV at least 7 days apart "
                    f"({_mg_text(total)} mg), then recheck ferritin and TSAT."
                )
            return (
                f"{name}: 1 x {_mg_text(vial)} mg IV once. "
                "Do not repeat at every dialysis. Recheck ferritin and TSAT before another dose."
            )
        if kind == "repletion":
            n = max(1, int(np.ceil(IRON_REPLETION_COURSE_MG / vial)))
            total = n * vial
            return (
                f"{name}: 1 x {_mg_text(vial)} mg IV each hemodialysis session "
                f"for {n} doses ({_mg_text(total)} mg), then recheck ferritin and TSAT."
            )
        return f"{name}: 1 x {_mg_text(vial)} mg IV once weekly, during hemodialysis."

    def _iron_line(row):
        """Product, sheet vial, interval when a dose is indicated, and the matching caution."""
        kind, _action, _target = iron_decision(row["Ferritin"], row["TSAT"])
        spec = match_iron_product(row.get("Iron_Product"))
        raw = row.get("Iron_Product")
        name = spec["label"] if spec else (
            str(raw).strip() if pd.notna(raw) and str(raw).strip() else "IV iron"
        )
        vial = row.get("Iron_Ampoule_mg")
        vial_txt = _mg_text(vial) + " mg" if pd.notna(vial) and float(vial) > 0 else "dose not on sheet"
        note = _iron_note(spec)
        if kind == "missing":
            return f"{name}, ampoule {vial_txt}. Iron studies incomplete. Do not give IV iron. {note}"
        if kind == "discordant":
            return f"{name}, ampoule {vial_txt}. Repeat ferritin and TSAT. Do not give IV iron. {note}"
        if kind in {"hold", "none"}:
            return f"{name}, ampoule {vial_txt}. No IV iron now. {note}"
        if pd.isna(vial) or float(vial) <= 0:
            return f"{name}: ampoule dose is blank. Do not convert to ampoules. {note}"
        regimen = _iron_regimen(name, spec, float(vial), kind)
        return f"{regimen} {note}"

    df["Eprex_Titration_Plan"] = df.apply(titrate_eprex, axis=1)
    iron_text = df.apply(_iron_line, axis=1)
    df["Iron_Ampoule_Plan"] = iron_text
    df["Iron_Management_Plan"] = iron_text
    df["Iron_Plan"] = iron_text

    def titrate_binders(row):
        p = row["Phosphate"]
        ca = row["Corrected_Ca"]
        caxp = row["Ca_x_P"]
        sev = int(row["Current_Sevelamer_Tabs"])
        ca_tabs = int(row["Current_Ca_Carbonate_Tabs"])
        al_days = int(row["Days_On_Aluminum"])
        elemental_ca = float(ca_tabs) * 200.0

        if pd.isna(p) or pd.isna(ca):
            return (
                "Phosphate or calcium is missing - no binder recommendation "
                "(a default phosphate or calcium must not be treated as a real lab)"
            )

        # Shared KDIGO 2017 (CKD-MBD) add-ons that apply whatever the serum
        # phosphate level is: calcium load, dialysate calcium and dietary
        # phosphate are handled in every branch.
        extra = []

        if ca > 10.2:
            extra.append(
                f"Hypercalcemia (Ca={ca:.1f}): avoid - reduce/"
                "stop calcium-based binder and Vitamin D; do not give additional "
                "calcium supplements, and consider a non-calcium-containing "
                "phosphate binder"
            )
        if elemental_ca > CA_CARBONATE_MAX_ELEMENTAL_MG_DAY:
            extra.append(
                f"Calcium-based binder load ~{elemental_ca:.0f} mg/d elemental Ca - restrict "
                "dose and prefer a non-calcium binder; keep total elemental calcium "
                f"(diet + binders) <= {TOTAL_ELEMENTAL_CA_MAX_MG_DAY} mg/day"
            )

        prev_p_al = row.get("Previous_Phosphate")
        if p > 7.0 and al_days < 28:
            persistent_very_high = (
                p > 9.0 and pd.notna(prev_p_al) and float(prev_p_al) > 7.5
            )
            binders_max, binder_gaps = maximal_phosphate_lowering(row)
            if persistent_very_high and binders_max:
                extra.append(
                    f"Persistent very high phosphate (now {p:.1f}, previous {float(prev_p_al):.1f}). "
                    "Maximal phosphate-lowering therapy is already in place. "
                    f"A short aluminum hydroxide course is a clinician-only rescue "
                    f"(day {al_days} of max 28)"
                )
            elif persistent_very_high:
                extra.append(
                    f"Persistent very high phosphate (now {p:.1f}, previous {float(prev_p_al):.1f}), "
                    "but maximal phosphate-lowering therapy is not reached ("
                    + "; ".join(binder_gaps)
                    + "). Do not start aluminum hydroxide until that ceiling is met"
                )
            else:
                extra.append(
                    "Do not start aluminum hydroxide from a single phosphate value; confirm it "
                    "stays very high and maximize a non-calcium binder first"
                )
        elif p > 7.0 and al_days >= 28:
            extra.append("Aluminum course already at the 28-day limit - do not extend it")

        suffix = (" " + "; ".join(extra) + ".") if extra else ""

        def sev_phrase(goal, label):
            if sev >= goal:
                return (
                    f"Sevelamer already {sev} tabs/d (at or above the {goal}-tab {label}); "
                    "do not restart a lower dose. Check adherence and diet; increase only "
                    f"toward {SEVELAMER_MAX_TABS} tabs/d if still uncontrolled"
                )
            if sev == 0:
                return f"Start sevelamer {goal} tabs/d with meals ({label})"
            return f"Increase sevelamer from {sev} to {goal} tabs/d with meals ({label})"

        def ca_phrase():
            """Ca-carbonate binds phosphate and can raise a low serum calcium.

            KDIGO 2017: avoid hypercalcemia and restrict the calcium-binder dose,
            but do not stop it when corrected calcium is below the normal range.
            Cap is 6 x 500 mg tablets/day (~1200 mg elemental), under 1500 mg.
            """
            if ca > 10.2:
                if ca_tabs:
                    return (
                        f"Stop or reduce Ca-carbonate (currently {ca_tabs} tabs/d): "
                        f"corrected Ca {ca:.1f} is above 10.2. Do not give additional "
                        "calcium supplements; consider a non-calcium-containing binder"
                    )
                return (
                    "Do not add Ca-carbonate (corrected Ca above 10.2); do not give "
                    "additional calcium supplements; use a non-calcium binder"
                )
            if ca_tabs >= CA_CARBONATE_MAX_TABS or elemental_ca >= CA_CARBONATE_MAX_ELEMENTAL_MG_DAY:
                return (
                    f"Ca-carbonate already {ca_tabs} tabs/d (~{elemental_ca:.0f} mg elemental). "
                    f"Do not exceed {CA_CARBONATE_MAX_TABS} tabs/d "
                    f"({CA_CARBONATE_MAX_TABS * CA_CARBONATE_TAB_MG} mg carbonate, "
                    f"{CA_CARBONATE_MAX_TABS * CA_CARBONATE_ELEMENTAL_MG_PER_TAB} mg elemental; "
                    f"label ceiling {CA_CARBONATE_LABEL_MAX_MG_DAY} mg carbonate / "
                    f"{CA_CARBONATE_MAX_ELEMENTAL_MG_DAY} mg elemental per day) and keep total "
                    f"elemental calcium from diet + binders <= {TOTAL_ELEMENTAL_CA_MAX_MG_DAY} mg/day. "
                    "Add sevelamer rather than more calcium"
                )
            if ca < 8.4 and p > PHOSPHATE_NORMAL_HIGH:
                start_note = (
                    f"start at 500 mg three times daily with meals "
                    f"({CA_CARBONATE_START_TABS} tabs/d)"
                    if ca_tabs < CA_CARBONATE_START_TABS
                    else f"increase Ca-carbonate from {ca_tabs} to up to "
                    f"{CA_CARBONATE_MAX_TABS} tabs/d with meals"
                )
                return (
                    f"Corrected Ca {ca:.1f} is below the normal range and phosphate is high: "
                    f"{start_note} (500 mg = about 200 mg elemental Ca each). Taken WITH MEALS "
                    "it acts as a phosphate binder and also supplies calcium. Titrate "
                    f"{CA_BINDER_TITRATION_INTERVAL} to the target phosphate; do not exceed "
                    f"{CA_CARBONATE_MAX_TABS} tabs/d "
                    f"({CA_CARBONATE_LABEL_MAX_MG_DAY} mg/day carbonate / "
                    f"{CA_CARBONATE_MAX_ELEMENTAL_MG_DAY} mg/day elemental is the label ceiling) "
                    f"and keep total elemental calcium from diet + binders <= "
                    f"{TOTAL_ELEMENTAL_CA_MAX_MG_DAY} mg/day. If calcium still needs to be "
                    "corrected, give additional calcium carbonate AWAY FROM MEALS as a supplement "
                    f"(OTC labeling {CA_SUPPLEMENT_MIN_MG_DAY} mg to {CA_SUPPLEMENT_MAX_MG_DAY} "
                    f"mg/day carbonate = {CA_SUPPLEMENT_MIN_ELEMENTAL_MG_DAY} mg to "
                    f"{CA_SUPPLEMENT_MAX_ELEMENTAL_MG_DAY} mg/day elemental Ca in "
                    f"{CA_SUPPLEMENT_DIVIDED_DOSES}), separate from the binder doses. "
                    + cinacalcet_low_calcium_action(row)
                )
            if ca >= 9.5:
                if ca_tabs:
                    return (
                        f"Ca {ca:.1f}: do not increase Ca-carbonate (currently {ca_tabs} tabs/d); "
                        "use sevelamer if more phosphate binding is needed"
                    )
                return (
                    f"Ca {ca:.1f}: do not start Ca-carbonate; use a non-calcium binder"
                )
            if ca_tabs >= CA_CARBONATE_START_TABS:
                return (
                    f"Ca-carbonate {ca_tabs} tabs/d can continue while Ca is {ca:.1f}. "
                    f"Titrate {CA_BINDER_TITRATION_INTERVAL}; do not exceed "
                    f"{CA_CARBONATE_MAX_TABS} tabs/d "
                    f"({CA_CARBONATE_MAX_ELEMENTAL_MG_DAY} mg/day elemental label ceiling) and keep "
                    f"total elemental calcium from diet + binders <= "
                    f"{TOTAL_ELEMENTAL_CA_MAX_MG_DAY} mg/day; add sevelamer rather than more calcium"
                )
            if ca_tabs == 0:
                return (
                    "May start Ca-carbonate 500 mg three times daily with meals "
                    f"({CA_CARBONATE_START_TABS} tabs/d, ~{CA_CARBONATE_START_TABS * CA_CARBONATE_ELEMENTAL_MG_PER_TAB} mg "
                    "elemental Ca/d), then titrate "
                    f"{CA_BINDER_TITRATION_INTERVAL} as needed; use sevelamer for any "
                    "further increase while calcium is in range. Keep total elemental "
                    f"calcium from diet + binders <= {TOTAL_ELEMENTAL_CA_MAX_MG_DAY} mg/day"
                )
            return (
                f"Ca-carbonate currently {ca_tabs} tabs/d; may increase toward "
                f"{CA_CARBONATE_START_TABS} tabs/d with meals while Ca is {ca:.1f}, "
                f"titrating {CA_BINDER_TITRATION_INTERVAL}. Further phosphate control "
                "should be with sevelamer. Keep total elemental calcium from diet + "
                f"binders <= {TOTAL_ELEMENTAL_CA_MAX_MG_DAY} mg/day"
            )

        total_ca_note = (
            f" Total elemental calcium from diet + binders must stay "
            f"<= {TOTAL_ELEMENTAL_CA_MAX_MG_DAY} mg/day (binder supplies "
            f"~{elemental_ca:.0f} mg/d)."
            if elemental_ca > 0
            else f" Keep total elemental calcium from diet + binders "
            f"<= {TOTAL_ELEMENTAL_CA_MAX_MG_DAY} mg/day."
        )

        if ca < 8.4:
            # Hypocalcemia: calcium carbonate is used as a calcium SUPPLEMENT, not
            # as a phosphate binder. Give it AWAY FROM MEALS (food reduces
            # absorption); OTC labeling is 500 mg-4 g/day carbonate (200 mg-1.6 g
            # elemental Ca) in 1-3 divided doses. The 3750 mg/day binder ceiling
            # does not apply here.
            supp_note = (
                f" Corrected Ca {ca:.1f} is below 8.4: treat as hypocalcemia with calcium "
                "carbonate taken AWAY FROM MEALS (food reduces absorption), not as a phosphate "
                f"binder. OTC supplementation labeling: {CA_SUPPLEMENT_MIN_MG_DAY} mg to "
                f"{CA_SUPPLEMENT_MAX_MG_DAY} mg/day carbonate "
                f"({CA_SUPPLEMENT_MIN_ELEMENTAL_MG_DAY} mg to "
                f"{CA_SUPPLEMENT_MAX_ELEMENTAL_MG_DAY} mg/day elemental Ca) in "
                f"{CA_SUPPLEMENT_DIVIDED_DOSES}; each 500 mg tablet supplies about 200 mg "
                "elemental Ca. The 3750 mg/day carbonate ceiling is for binder use with meals "
                "in hyperphosphatemia and does not apply to supplementation. "
                f"Recommended elemental calcium intake (diet + supplement if needed) is about "
                f"{CA_RDI_ELEMENTAL_MG_DAY} mg/day, preferably from dietary sources; higher "
                "intakes do not improve bone strength. Recheck calcium and phosphate."
            )
            if ca_tabs >= CA_CARBONATE_START_TABS:
                supp_note += (
                    f" Current Ca-carbonate {ca_tabs} tabs/d may be continued as supplementation "
                    "away from meals."
                )
            total_ca_note += supp_note + " " + cinacalcet_low_calcium_action(row) + "."

        if p < PHOSPHATE_HOLD_THRESHOLD:
            return (
                f"Reduce or HOLD phosphate binders (Phosphate < {PHOSPHATE_HOLD_THRESHOLD:.1f} "
                "mg/dL). Risk of hypophosphatemia. Do not restrict dietary phosphate at this "
                "level." + total_ca_note + suffix
            )

        prev_p = row.get("Previous_Phosphate")
        falling_low = (
            pd.notna(prev_p)
            and (p - prev_p) <= -0.5
            and p <= PHOSPHATE_TREND_HOLD
        )
        if falling_low:
            return (
                f"HOLD phosphate binders (Phosphate {p:.1f} mg/dL, falling from {prev_p:.1f}) - "
                "phosphate is now in the lower half of the normal range; monitor for "
                "hypophosphatemia and do not restrict dietary phosphate at this level "
                "." + suffix
            )

        if p <= PHOSPHATE_NORMAL_HIGH:
            if p > 4.5:
                return (
                    f"Phosphate within target range ({PHOSPHATE_NORMAL_LOW:.1f}-"
                    f"{PHOSPHATE_NORMAL_HIGH:.1f} mg/dL) but in its upper half (P {p:.1f}). "
                    "Reinforce dietary phosphate restriction, especially additives "
                    ", review binder adherence, and recheck monthly - escalate "
                    "binders only if phosphate is persistently >5.5 mg/dL."
                    + total_ca_note + suffix
                )
            return (
                f"Phosphate within target range ({PHOSPHATE_NORMAL_LOW:.1f}-"
                f"{PHOSPHATE_NORMAL_HIGH:.1f} mg/dL) - target for dialysis patients. "
                f"Maintain current regimen: Sevelamer {sev} tabs/d, Ca-Carbonate {ca_tabs} "
                "tabs/d. Continue serial Ca/phosphate/PTH assessment considered together "
                "." + total_ca_note + suffix
            )

        more_sessions = phosphate_session_increase(row)

        if p > 9.0:
            return (
                more_sessions
                + f"Severe hyperphosphatemia (P > 9.0, Ca={ca:.1f}). "
                f"{sev_phrase(9, 'maximum')}. {ca_phrase()}. "
                "Limit dietary phosphate and increase dialytic phosphate removal."
                + suffix
            )

        if p >= 7.5:
            return (
                more_sessions
                + f"High hyperphosphatemia (P >= 7.5, Ca={ca:.1f}). "
                f"{sev_phrase(6, 'high-phosphate goal')}. {ca_phrase()}. "
                "Dietary phosphate restriction."
                + suffix
            )

        if p > 7.0:
            return (
                more_sessions
                + f"High hyperphosphatemia (P > 7.0, Ca={ca:.1f}). "
                f"{sev_phrase(6, 'high-phosphate goal')}. {ca_phrase()}."
                + suffix
            )

        return (
            more_sessions
            + f"Moderate hyperphosphatemia (P > 5.5, Ca={ca:.1f}). "
            f"{sev_phrase(3, 'starting goal')}. {ca_phrase()}. "
            "Restrict dietary phosphate, especially additives."
            + suffix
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
        significant = pth_change_is_significant(prev, delta)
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
        if not pth_change_is_significant(prev, delta):
            _low_t, high_t = pth_target_bounds(row.get("PTH_ULN"))
            if curr > high_t:
                return (
                    f" PTH change {delta:+.0f} pg/mL from {prev:.0f} is not a rapid rise, "
                    f"but iPTH remains above target ({high_t:.0f}); do not call the current "
                    "regimen adequate."
                )
            return (
                f" PTH trend stable ({delta:+.0f} pg/mL from {prev:.0f}); "
                "continue current MBD regimen and recheck in 3 months."
            )
        low_t, high_t = pth_target_bounds(row.get("PTH_ULN"))
        if delta >= 0:
            if curr > high_t:
                ca = row["Corrected_Ca"]
                if pd.notna(ca) and ca < 8.4:
                    extra = cinacalcet_low_calcium_action(row) + "."
                else:
                    cina_status, _cina_dose = cinacalcet_prescription(row)
                    if cina_status == "on":
                        extra = (
                            "active vitamin D remains first-line; increase the recorded cinacalcet dose only if vitamin D "
                            "cannot control PTH without high calcium or phosphate."
                        )
                    elif cina_status == "off":
                        extra = (
                            "cinacalcet is not prescribed: add it only if active vitamin D cannot "
                            "control PTH without high calcium or phosphate."
                        )
                    else:
                        extra = (
                            "Current_Cinacalcet_mg_day is blank: do not add or increase cinacalcet until that dose is recorded."
                        )
                return (
                    f" PTH rising rapidly ({delta:+.0f} pg/mL from {prev:.0f}) - "
                    "review adherence and calcium/phosphate control; exclude tertiary hyperparathyroidism. "
                    + extra
                )
            return (
                f" PTH rising ({delta:+.0f} pg/mL from {prev:.0f}) - reassess Ca, phosphate "
                "and vitamin D dosing; recheck PTH in 4-8 weeks."
            )
        if curr < low_t:
            return (
                f" PTH falling below target ({delta:+.0f} pg/mL from {prev:.0f}) - "
                "use the calcitriol decision above (hold or reduce the recorded dose; do not invent one). "
                + (
                    f"Also hold or reduce the prescribed cinacalcet ({cinacalcet_prescription(row)[1]:.0f} mg/day). "
                    if cinacalcet_prescription(row)[0] == "on"
                    else "Cinacalcet is not prescribed; do not start it. "
                    if cinacalcet_prescription(row)[0] == "off"
                    else "Current_Cinacalcet_mg_day is blank, so a cinacalcet hold cannot be confirmed. "
                )
                + "Recheck in 4-8 weeks."
            )
        return (
            f" PTH falling ({delta:+.0f} pg/mL from {prev:.0f}) - continue current regimen "
            "and recheck in 3 months."
        )

    def evaluate_mbd(row):
        ipth = row["iPTH"]
        caxp = row["Ca_x_P"]
        ca = row["Corrected_Ca"]
        low_t, high_t = pth_target_bounds(row.get("PTH_ULN"))
        pthx = ""
        if ipth > PTH_PTHERECTOMY_THRESHOLD:
            pthx = (
                " Consider Nuclear Medicine Scan and parathyroidectomy referral if severe hyperparathyroidism fails "
                "medical therapy."
            )
        if ipth > high_t:
            phosphate = row["Phosphate"]
            severe_p = pd.notna(phosphate) and phosphate > 6.5
            high_p = pd.notna(phosphate) and phosphate > PHOSPHATE_NORMAL_HIGH
            binders_max, _binder_gaps = maximal_phosphate_lowering(row)
            vitd_action, _vitd_gate = active_vitamin_d_phosphate_action(row)
            vitd_txt = active_vitamin_d_recommendation(row, "raise")
            hyperca = ca > 10.2
            rising_ca = ca > 9.5
            severe_hypo = ca < 7.5
            hypo = ca < 8.4
            parts = []
            if hyperca:
                parts.append(
                    vitd_txt
                    + " It may be continued only if a reversible cause is clear (calcium-based binder"
                    + (
                        f", or a missed dose of the prescribed cinacalcet {cinacalcet_prescription(row)[1]:.0f} mg/day)."
                        if cinacalcet_prescription(row)[0] == "on"
                        else "). Cinacalcet is not prescribed, so a missed calcimimetic dose is not the cause."
                        if cinacalcet_prescription(row)[0] == "off"
                        else "). Current_Cinacalcet_mg_day is blank, so a missed cinacalcet dose cannot be confirmed."
                    )
                )
            else:
                parts.append(vitd_txt)
            if severe_hypo:
                parts.append(
                    f"Corrected Ca {ca:.1f} (<7.5), or if the patient is symptomatic: "
                    + (
                        f"cinacalcet is prescribed at {cinacalcet_prescription(row)[1]:.0f} mg/day — withhold it until corrected Ca is at least 8.0 and symptoms resolve, "
                        "then restart one step lower (daily steps 30, 60, 90, 180 mg). "
                        if cinacalcet_prescription(row)[0] == "on"
                        else "cinacalcet is not prescribed: do not start it. "
                        if cinacalcet_prescription(row)[0] == "off"
                        else "Current_Cinacalcet_mg_day is blank: do not start cinacalcet and do not assume a dose to withhold. "
                    )
                    + (
                        "Calcitriol follows the recorded-dose decision above; do not increase it while the calcium-phosphate gate blocks an increase."
                        if vitd_action != "increase"
                        else "Calcitriol may be increased only as stated above, and only while Ca x P stays <= 55."
                    )
                )
            elif hypo:
                parts.append(
                    f"Corrected Ca {ca:.1f} (<8.4): "
                    + cinacalcet_low_calcium_action(row)
                    + ". Asymptomatic hypocalcemia above 7.5 is not by itself a reason to escalate calcitriol"
                )
            elif hyperca or rising_ca or ((severe_p or high_p) and binders_max):
                for_phosphate = (severe_p or high_p) and binders_max and not (hyperca or rising_ca)
                parts.append(cinacalcet_titration_text(row, for_phosphate=for_phosphate))
            else:
                cina_status, cina_dose = cinacalcet_prescription(row)
                if cina_status == "on":
                    parts.append(
                        f"Cinacalcet is already prescribed at {cina_dose:.0f} mg/day. Do not start another course. "
                        "Active vitamin D stays first-line; raise the recorded cinacalcet dose only if calcitriol cannot control PTH "
                        "without raising calcium or phosphate, and only while corrected Ca stays ≥8.4"
                    )
                elif cina_status == "off":
                    parts.append(
                        "Cinacalcet is not prescribed. Do not start it first. Add it (30 mg once daily, then 60, 90, 180 mg daily at intervals of at least 4 weeks) "
                        "only if calcitriol cannot control PTH without raising calcium or phosphate, and only while corrected Ca stays ≥8.4"
                    )
                else:
                    parts.append(
                        "Current_Cinacalcet_mg_day is blank or missing: do not recommend starting cinacalcet until that dose is recorded. "
                        "Active vitamin D remains first-line"
                    )
            return " ".join(parts) + pthx
        if ipth < low_t:
            cina_status, cina_dose = cinacalcet_prescription(row)
            if cina_status == "on":
                cina_bit = f" Also hold or reduce the prescribed cinacalcet ({cina_dose:.0f} mg/day)."
            elif cina_status == "off":
                cina_bit = " Cinacalcet is not prescribed; do not start it."
            else:
                cina_bit = " Current_Cinacalcet_mg_day is blank, so do not assume a cinacalcet hold."
            return (
                active_vitamin_d_recommendation(row, "reduce")
                + " Risk is adynamic bone disease from oversuppression."
                + cina_bit
            )
        return (
            active_vitamin_d_recommendation(row, "maintain")
            + f" Target iPTH {low_t:.0f}-{high_t:.0f} pg/mL."
        )

    df["CKD_MBD_Recommendation"] = df.apply(evaluate_mbd, axis=1)
    df["CKD_MBD_Recommendation"] = df.apply(
        lambda r: r["CKD_MBD_Recommendation"] + pth_trend_addendum(r), axis=1
    )
    df["PTH_Target"] = df.apply(
        lambda r: "{}-{} pg/mL (~2-9x ULN {:.0f})".format(
            *[f"{v:.0f}" for v in pth_target_bounds(r.get("PTH_ULN"))],
            float(r.get("PTH_ULN") or PTH_ULN_DEFAULT),
        ),
        axis=1,
    )

    def evaluate_potassium(row):
        k = row["Potassium"]
        dig = row["Takes_Digoxin"]
        current = row.get("Dialysate_K")
        cur_txt = (
            f"current {float(current):.1f} mEq/L"
            if pd.notna(current)
            else "current not documented"
        )
        if pd.isna(k):
            return "Serum K not documented - do not assign a bath from a default"
        if k < 3.8:
            target_k = 3.0
            bath = "K-Bath 3.0 mEq/L"
        elif k <= 5.5:
            target_k = 2.0
            bath = "K-Bath 2.0 mEq/L"
        elif k <= 6.5:
            target_k = 1.0
            bath = "K-Bath 1.0 mEq/L"
        else:
            target_k = 1.0
            bath = "Urgent K-Bath 1.0 mEq/L + ECG Monitoring"
        if pd.notna(current):
            if abs(float(current) - target_k) < 0.05:
                bath = f"{bath} (continue {cur_txt})"
            else:
                bath = f"{bath} (change from {cur_txt})"
        if dig and target_k <= 1.0:
            if k > 6.5:
                bath += " [Digoxin: do NOT delay urgent K lowering; monitor ECG and recheck K closely]"
            else:
                bath += " [Caution: Digoxin interaction; prefer 2.0 with close ECG]"
        if row.get("Takes_RAAS") and k > 5.5:
            bath += (
                " [On a RAAS blocker: review or hold the drug and recheck K; "
                "a lower bath is not the whole plan]"
            )
        return bath

    df["Potassium_Bath_Rx"] = df.apply(evaluate_potassium, axis=1)

    def evaluate_adequacy(ktv, sessions):
        if pd.isna(ktv):
            return "Kt/V missing - do not judge adequacy"
        target, count = adequacy_target(sessions)
        frequency = f"{count:.0f}x/week"
        four_sessions = (
            f"spKt/V {ktv:.2f} is below {ADEQUACY_FOUR_SESSIONS_THRESHOLD}: "
            "escalate to 4 dialysis sessions per week"
        )
        if ktv < ADEQUACY_FOUR_SESSIONS_THRESHOLD:
            return (
                f"Critical ({four_sessions}; review vascular access, blood flow and dialyzer)"
            )
        if ktv >= target + 0.8:
            return (
                f"Excellent adequacy (spKt/V {ktv:.2f} vs target {target:.1f} for "
                f"{frequency}; assess fewer sessions)"
            )
        if ktv >= target:
            return f"Target met (spKt/V {ktv:.2f} >= {target:.1f} for {frequency})"
        if ktv >= target - 0.4:
            return (
                f"Suboptimal (spKt/V {ktv:.2f} below target {target:.1f} for {frequency}): "
                "increase blood flow (Qb) & check dialyzer"
            )
        return (
            f"Critical (spKt/V {ktv:.2f} far below target {target:.1f} for {frequency}): "
            "review vascular access & increase treatment frequency"
        )

    def _adequacy_for_row(row):
        _, sessions = weekly_dialysis_hours(row)
        return evaluate_adequacy(row.get("Kt_V"), sessions)

    df["Dialysis_Adequacy"] = df.apply(_adequacy_for_row, axis=1)

    # Derived adequacy indices (Daugirdas eKt/V and Leypoldt stdKt/V)
    _metrics = df.apply(adequacy_metrics, axis=1)
    df["eKt_V"] = [m[0] for m in _metrics]
    df["stdKt_V"] = [m[1] for m in _metrics]

    def evaluate_std_adequacy(std):
        if pd.isna(std):
            return "stdKt/V not calculated - session length or Kt/V missing"
        if std >= STDKTV_TARGET:
            return f"Target met (stdKt/V >= {STDKTV_TARGET})"
        if std >= 1.8:
            return f"Below target (stdKt/V < {STDKTV_TARGET}): increase session time or frequency"
        return "Critical (stdKt/V < 1.8): review access, session time and frequency"

    df["StdKt_V_Adequacy"] = df["stdKt_V"].apply(evaluate_std_adequacy)

    print("[*] Generating comprehensive narrative reports for each patient...")
    df["Comprehensive_Clinical_Note"] = df.apply(generate_narrative_report, axis=1)

    reports_df = df[["Patient_ID", "Patient_Name", "Comprehensive_Clinical_Note"]].copy()
    summary_df = treatment_summary_frame(df)

    print(f"[*] Formatting and saving Excel: {Path(output_path).resolve()}")

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="CDSS_Output", index=False)
        reports_df.to_excel(writer, sheet_name="Patient_Clinical_Reports", index=False)
        summary_df.to_excel(writer, sheet_name="Treatment_Summary", index=False)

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

    ws3 = workbook["Treatment_Summary"]
    for cell in ws3[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = centered
        cell.border = thin_border
    alt_fill = PatternFill(start_color="F2F7FB", end_color="F2F7FB", fill_type="solid")
    for r_idx, row in enumerate(ws3.iter_rows(min_row=2), start=2):
        for cell in row:
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = thin_border
            if r_idx % 2 == 0:
                cell.fill = alt_fill
        ws3.row_dimensions[r_idx].height = 96
    for col in ws3.columns:
        col_letter = get_column_letter(col[0].column)
        ws3.column_dimensions[col_letter].width = 28 if col[0].column > 1 else 22
    ws3.auto_filter.ref = ws3.dimensions
    ws3.freeze_panes = "B2"
    ws3.row_dimensions[1].height = 30

    workbook.save(output_path)
    summary_path = Path(output_path).resolve().with_name("Dialysis_Treatment_Summary.xlsx")
    summary_book = openpyxl.Workbook()
    summary_ws = summary_book.active
    summary_ws.title = "Treatment_Summary"
    for col_idx, column_name in enumerate(summary_df.columns, start=1):
        summary_ws.cell(1, col_idx, column_name)
    for r_idx, record in enumerate(summary_df.itertuples(index=False), start=2):
        for col_idx, value in enumerate(record, start=1):
            summary_ws.cell(r_idx, col_idx, value)
    for cell in summary_ws[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = centered
        cell.border = thin_border
    for r_idx, row in enumerate(summary_ws.iter_rows(min_row=2), start=2):
        for cell in row:
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = thin_border
            if r_idx % 2 == 0:
                cell.fill = alt_fill
        summary_ws.row_dimensions[r_idx].height = 96
    for col in summary_ws.columns:
        col_letter = get_column_letter(col[0].column)
        summary_ws.column_dimensions[col_letter].width = 28 if col[0].column > 1 else 22
    summary_ws.auto_filter.ref = summary_ws.dimensions
    summary_ws.freeze_panes = "B2"
    summary_ws.row_dimensions[1].height = 30
    note = summary_book.create_sheet("Note")
    note["A1"] = (
        "Decision aid, not an order. Labs are not repeated in this table. "
        "Dialysis column combines sodium, potassium bath, hours, sessions, and adequacy. "
        "Iron is the ampoule plan only. "
        "Calcitriol is mcg per hemodialysis session, not a daily total. "
        "iPTH target is about 2-9x the laboratory upper limit. "
        "Three 4-hour sessions remove about 900 mg of phosphorus; "
        "more sessions are preferred for high phosphate only when weekly time is under 12 hours."
    )
    note["A1"].alignment = Alignment(wrap_text=True, vertical="center")
    note.column_dimensions["A"].width = 120
    note.row_dimensions[1].height = 48
    summary_book.save(summary_path)
    summary_book.close()
    workbook.close()

    abs_excel = Path(output_path).resolve()
    print(f"[+] Excel workbook saved to: {abs_excel}")

    word_path = abs_excel.with_name("Dialysis_CDSS_Reports.docx")
    saved_word = export_clinical_reports_to_word(reports_df, word_path)
    if saved_word:
        print(f"[+] Word reports saved to: {saved_word}")
    else:
        print("[!] WARNING: Word report was NOT written (see message above).")
    return True


def find_input_file(candidate_names=None):
    """Smartly locate input files across common folders and user directory."""
    if candidate_names is None:
        candidate_names = [
            "Dialysis_CDSS_Input.xlsx",
            "CDSS_Input.xlsx",
            "Dialysis_CDSS.xlsx",
        ]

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
        print("    Please ensure 'Dialysis_CDSS_Input.xlsx' is in your Desktop, Downloads, or script folder.")
        sys.exit(1)
    else:
        output_excel = input_excel.with_name("Dialysis_CDSS_Output.xlsx")
        try:
            completed = run_dialysis_cdss(input_excel, output_excel)
            if not completed:
                sys.exit(1)
            print("\n[✓] Everything completed successfully!")
        except Exception as error:
            import traceback
            print(f"[!] Processing error: {error}")
            traceback.print_exc()
            sys.exit(1)
