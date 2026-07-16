"""
Batch health-index scorer for HRVBP-HyperNet participant responses.

Reads the Google Form export xlsx and computes, PER PARTICIPANT:
  - PSS-10 total (0-40), category, stress_index (0-100, higher=less stress)
  - PSQI global score (0-21), category, sleep_index (0-100, higher=better sleep)
  - Provisional nutrition_index (0-100) from whichever FFQ food columns are populated

Writes results to /mnt/user-data/outputs/participant_health_indices.xlsx
"""

from __future__ import annotations
import re
import openpyxl
from openpyxl.utils import get_column_letter

SRC = "/mnt/user-data/uploads/Participant_Questionnaire___HRVBP-HyperNet_Study__Responses___2_.xlsx"
OUT = "/mnt/user-data/outputs/participant_health_indices.xlsx"
SHEET = "Form responses 1"

# ---------------------------------------------------------------------------
# Column indices (0-based), taken directly from the sheet header row
# ---------------------------------------------------------------------------
COL_PID = 0
COL_PSS = list(range(17, 27))          # PSS Q1..Q10
PSS_REVERSE = {4, 5, 7, 8}             # 1-indexed item numbers that are reverse-scored

COL_PSQI_BEDTIME = 28
COL_PSQI_Q2_MIN = 29
COL_PSQI_WAKETIME = 31
COL_PSQI_Q4_HOURS = 33
COL_PSQI_Q5A = 35
COL_PSQI_Q5B = 39
COL_PSQI_Q5C = 41
COL_PSQI_Q5D = 43
COL_PSQI_Q5E = 45
COL_PSQI_Q5F = 47
COL_PSQI_Q5G = 49
COL_PSQI_Q5H = 50
COL_PSQI_Q5I = 52
COL_PSQI_Q5J = 55
COL_PSQI_Q6_QUALITY = 57
COL_PSQI_Q7_MED = 59
COL_PSQI_Q8_TROUBLE = 61
COL_PSQI_Q9_PROBLEM = 63

FOOD_COL_START = 69
FOOD_COL_END = 199  # exclusive

COL_HEIGHT_CM = 8
COL_WEIGHT_KG = 9


# ---------------------------------------------------------------------------
# 0. BMI
# ---------------------------------------------------------------------------
def score_bmi(height_cm, weight_kg):
    if height_cm is None or weight_kg is None:
        return None
    try:
        height_cm = float(height_cm)
        weight_kg = float(weight_kg)
    except (TypeError, ValueError):
        return None
    if height_cm <= 0 or weight_kg <= 0:
        return None
    height_m = height_cm / 100.0
    bmi = weight_kg / (height_m ** 2)
    if bmi < 18.5:
        category = "Underweight"
    elif bmi < 25:
        category = "Normal weight"
    elif bmi < 30:
        category = "Overweight"
    else:
        category = "Obese"
    return {"bmi": round(bmi, 1), "category": category}


# ---------------------------------------------------------------------------
# 1. PSS-10
# ---------------------------------------------------------------------------
def score_pss10(items: list):
    """items: list of 10 raw values (0-4), in question order Q1..Q10."""
    if any(v is None for v in items):
        return None
    total = 0
    for i, v in enumerate(items, start=1):
        v = int(v)
        if i in PSS_REVERSE:
            v = 4 - v
        total += v
    if total <= 13:
        category = "Low stress"
    elif total <= 26:
        category = "Moderate stress"
    else:
        category = "High stress"
    stress_index = round(100 - (total / 40) * 100, 1)
    return {"pss_total": total, "category": category, "stress_index": stress_index}


# ---------------------------------------------------------------------------
# 2. PSQI
# ---------------------------------------------------------------------------
FREQ_MAP = {
    "not during the past month": 0,
    "less than once a week": 1,
    "once or twice a week": 2,
    "three or more times a week": 3,
}
PROBLEM_MAP = {
    "no problem at all": 0,
    "only a very slight problem": 1,
    "somewhat of a problem": 2,
    "a very big problem": 3,
}
QUALITY_MAP = {
    "very good": 0,
    "fairly good": 1,
    "fairly bad": 2,
    "very bad": 3,
}


def _norm(s):
    return str(s).strip().lower() if s is not None else None


def _freq_score(v):
    n = _norm(v)
    return FREQ_MAP.get(n) if n else None


def parse_clock_to_24h(value, is_bedtime: bool):
    """
    Handles both string times ('11.30PM', '6:00 AM') and numeric H.MM-style
    entries (10.3 meaning 10:30, 2.0 meaning 2:00) as seen in this sheet.
    Returns hour-of-day as a float in [0, 24).
    """
    if value is None:
        return None

    s = str(value).strip().upper()
    ampm = None
    if "PM" in s:
        ampm = "PM"
        s = s.replace("PM", "").strip()
    elif "AM" in s:
        ampm = "AM"
        s = s.replace("AM", "").strip()
    s = s.replace(":", ".")

    if "." in s:
        h_str, m_str = s.split(".", 1)
        m_str = re.sub(r"[^0-9]", "", m_str)
        hour = int(h_str)
        minute = int(m_str.ljust(2, "0")[:2]) if m_str else 0
    else:
        hour = int(re.sub(r"[^0-9]", "", s) or 0)
        minute = 0

    if ampm is None:
        # infer from domain: bedtime hours 1-5 => after-midnight (AM); 6-12 => PM
        # waketime hours are always AM in this dataset (1-11); 12 => treat as PM (noon)
        if is_bedtime:
            ampm = "AM" if hour <= 5 else "PM"
        else:
            ampm = "PM" if hour == 12 else "AM"

    if ampm == "AM":
        hour24 = 0 if hour == 12 else hour
    else:
        hour24 = 12 if hour == 12 else hour + 12

    return hour24 + minute / 60.0


def score_psqi(row: dict):
    quality = QUALITY_MAP.get(_norm(row.get("quality")))
    q2_min = row.get("q2_min")
    hours_slept = row.get("hours_slept")
    bedtime = parse_clock_to_24h(row.get("bedtime"), is_bedtime=True)
    waketime = parse_clock_to_24h(row.get("waketime"), is_bedtime=False)
    q5a = _freq_score(row.get("q5a"))
    disturb_letters = ["q5b", "q5c", "q5d", "q5e", "q5f", "q5g", "q5h", "q5i", "q5j"]
    disturb_scores = [_freq_score(row.get(k)) for k in disturb_letters]
    med_use = _freq_score(row.get("med_use"))
    daytime_trouble = _freq_score(row.get("daytime_trouble"))
    daytime_problem = PROBLEM_MAP.get(_norm(row.get("daytime_problem")))

    required = [quality, q2_min, hours_slept, bedtime, waketime, q5a, med_use,
                daytime_trouble, daytime_problem]
    if any(v is None for v in required):
        return None
    # missing individual disturbance sub-items count as 0 (not reported)
    disturb_scores = [d if d is not None else 0 for d in disturb_scores]

    # C1
    c1 = quality

    # C2 - latency
    if q2_min <= 15:
        q2_band = 0
    elif q2_min <= 30:
        q2_band = 1
    elif q2_min <= 60:
        q2_band = 2
    else:
        q2_band = 3
    latency_sum = q2_band + q5a
    if latency_sum == 0:
        c2 = 0
    elif latency_sum <= 2:
        c2 = 1
    elif latency_sum <= 4:
        c2 = 2
    else:
        c2 = 3

    # C3 - duration
    if hours_slept > 7:
        c3 = 0
    elif hours_slept > 6:
        c3 = 1
    elif hours_slept > 5:
        c3 = 2
    else:
        c3 = 3

    # C4 - efficiency
    time_in_bed = (waketime - bedtime) % 24
    efficiency = (hours_slept / time_in_bed) * 100 if time_in_bed > 0 else 0
    if efficiency > 85:
        c4 = 0
    elif efficiency >= 75:
        c4 = 1
    elif efficiency >= 65:
        c4 = 2
    else:
        c4 = 3

    # C5 - disturbances
    disturb_sum = sum(disturb_scores)
    if disturb_sum == 0:
        c5 = 0
    elif disturb_sum <= 9:
        c5 = 1
    elif disturb_sum <= 18:
        c5 = 2
    else:
        c5 = 3

    # C6 - medication
    c6 = med_use

    # C7 - daytime dysfunction
    dd_sum = daytime_trouble + daytime_problem
    if dd_sum == 0:
        c7 = 0
    elif dd_sum <= 2:
        c7 = 1
    elif dd_sum <= 4:
        c7 = 2
    else:
        c7 = 3

    global_score = c1 + c2 + c3 + c4 + c5 + c6 + c7
    category = "Good sleeper" if global_score <= 5 else "Poor sleeper"
    sleep_index = round(100 - (global_score / 21) * 100, 1)

    return {
        "c1": c1, "c2": c2, "c3": c3, "c4": c4, "c5": c5, "c6": c6, "c7": c7,
        "time_in_bed_hours": round(time_in_bed, 2),
        "efficiency_pct": round(efficiency, 1),
        "global_score": global_score,
        "category": category,
        "sleep_index": sleep_index,
    }


# ---------------------------------------------------------------------------
# 3a. Food composition lookup (kcal and protein per FFQ standard serving)
# ---------------------------------------------------------------------------
# Values are approximate, based on standard UK food composition data
# (McCance & Widdowson-style averages) for the serving units defined in the
# FFQ ("medium serving", "one slice", "teaspoon", "cup", "glass", etc).
# Only items actually present as columns in your sheet need an entry here --
# anything not listed is simply skipped (not counted toward the total).
FOOD_NUTRITION = {
    # header substring (lowercase) -> (kcal_per_serving, protein_g_per_serving)
    "beef": (250, 26),
    "pork": (280, 25),
    "chicken": (200, 30),
    "ham": (120, 18),
    "sausages": (250, 12),
    "fish": (130, 25),
    "shellfish": (90, 18),
    "bread and rolls": (90, 3),
    "cream crackers": (30, 0.6),
    "breakfast cereal": (110, 3),
    "chips": (300, 4.5),
    "white rice": (230, 4.5),
    "brown rice": (215, 5),
    "pasta": (320, 11),
    "pizza": (375, 15),
    "low fat yogurt": (90, 5),
    "full fat or greek yogurt": (150, 6),
    "dairy desserts": (150, 4),
    "cheese": (120, 7.5),
    "eggs": (78, 6.3),
    "butter": (36, 0),
    "sweet biscuits, chocolate": (75, 1),
    "sweet biscuits, plain": (45, 0.7),
    "cakes": (250, 4),
    "buns, pastries": (230, 4),
    "ice cream": (110, 2),
    "chocolates": (105, 1.3),
    "sweets, toffees": (55, 0),
    "sugar added": (16, 0),
    "peanuts": (145, 6),
    "jam, marmalade": (19, 0),
    "tea": (5, 0.3),
    "coffee, instant": (10, 0.5),
    "horlicks, ovaltine": (130, 5),
    "wine": (85, 0.1),
    "beer, lager": (90, 0.9),
    "port, sherry": (75, 0.1),
    "spirits": (55, 0),
    "fizzy soft drinks": (105, 0),
    "pure fruit juice": (70, 0.8),
}


def _lookup_nutrition(header: str):
    h = header.lower()
    for key, val in FOOD_NUTRITION.items():
        if key in h:
            return val
    return None


def score_energy_protein(food_values: dict):
    """
    food_values: {column_header: band_string}. Returns estimated total daily
    kcal and protein (g) summed across every matched food column, using
    FREQ_TO_PER_DAY frequencies. Items with no nutrition-table match are
    skipped, so totals reflect ONLY the food groups present in your sheet
    (meat/fish/dairy/carbs/sweets/drinks) -- fruit and vegetables are
    excluded here since those pages were blank in this export.
    """
    total_kcal = 0.0
    total_protein = 0.0
    matched = 0
    for header, band in food_values.items():
        band_norm = str(band).strip().lower() if band is not None else None
        per_day = FREQ_TO_PER_DAY.get(band_norm)
        if per_day is None and band_norm is not None:
            per_day = FREQ_TO_PER_DAY.get(band_norm.replace("-", "–"))
        if per_day is None:
            continue
        nutrition = _lookup_nutrition(header)
        if nutrition is None:
            continue
        kcal_per_serving, protein_per_serving = nutrition
        total_kcal += per_day * kcal_per_serving
        total_protein += per_day * protein_per_serving
        matched += 1

    if matched == 0:
        return None
    return {
        "estimated_kcal_per_day": round(total_kcal, 0),
        "estimated_protein_g_per_day": round(total_protein, 1),
        "n_food_items_matched": matched,
    }


# ---------------------------------------------------------------------------
# 3. Provisional nutrition index (fruit/veg pages were blank in this export)
# ---------------------------------------------------------------------------
FREQ_TO_PER_DAY = {
    "never or less than once a month": 0.0,
    "1–3 per month": 2 / 30,
    "once a week": 1 / 7,
    "2–4 per week": 3 / 7,
    "5–6 per week": 5.5 / 7,
    "once a day": 1.0,
    "2–3 per day": 2.5,
    "4–5 per day": 4.5,
    "6+ per day": 6.5,
}

# Keyword-based classification of whichever food columns are actually populated
DISCRETIONARY_KEYWORDS = [
    "sweet", "cake", "biscuit", "chocolate", "ice cream", "crisps", "sugar",
    "fizzy", "pizza", "chips", "sausage", "bacon", "wine", "beer", "spirit",
    "port, sherry",
]
PROTEIN_QUALITY_KEYWORDS = [
    "fish", "chicken", "yogurt", "egg", "cheese", "shellfish",
]


def _clamp(v, lo=0.0, hi=100.0):
    return max(lo, min(hi, v))


def score_nutrition_provisional(food_values: dict):
    """
    food_values: {column_header: band_string} for every non-null FFQ column
    for this participant. Returns None if nothing was answered.
    """
    per_day = {}
    for header, band in food_values.items():
        band_norm = str(band).strip().lower() if band is not None else None
        if band_norm in FREQ_TO_PER_DAY:
            per_day[header] = FREQ_TO_PER_DAY[band_norm]
        elif band is not None:
            # normalize en-dash variants
            band_alt = band_norm.replace("-", "–")
            if band_alt in FREQ_TO_PER_DAY:
                per_day[header] = FREQ_TO_PER_DAY[band_alt]

    if not per_day:
        return None

    discretionary_total = 0.0
    quality_total = 0.0
    for header, freq in per_day.items():
        h_low = header.lower()
        if any(k in h_low for k in DISCRETIONARY_KEYWORDS):
            discretionary_total += freq
        elif any(k in h_low for k in PROTEIN_QUALITY_KEYWORDS):
            quality_total += freq

    # Heuristic scoring: penalize high discretionary-food frequency,
    # reward moderate presence of quality protein sources.
    # NOTE: provisional only -- replace with your paper's formula once available.
    discretionary_score = _clamp(100 - (discretionary_total / 3.0) * 100)
    quality_score = _clamp((quality_total / 2.0) * 100)

    nutrition_index = round(discretionary_score * 0.6 + quality_score * 0.4, 1)
    return {
        "discretionary_servings_per_day": round(discretionary_total, 2),
        "quality_protein_servings_per_day": round(quality_total, 2),
        "nutrition_index": nutrition_index,
        "n_items_answered": len(per_day),
    }


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main():
    wb = openpyxl.load_workbook(SRC, data_only=True)
    ws = wb[SHEET]
    headers = [c.value for c in ws[1]]

    out_wb = openpyxl.Workbook()
    out_ws = out_wb.active
    out_ws.title = "Indices"
    out_cols = [
        "Participant ID", "BMI", "BMI_category",
        "PSS_total", "PSS_category", "Stress_index",
        "PSQI_global", "PSQI_category", "Sleep_index",
        "Nutrition_index", "Nutrition_items_answered",
        "Estimated_kcal_per_day", "Estimated_protein_g_per_day",
        "Wellness_score", "Notes",
    ]
    out_ws.append(out_cols)

    n_pss_ok = n_psqi_ok = n_nutr_ok = 0
    n_rows = 0

    for r in range(2, ws.max_row + 1):
        row_vals = [c.value for c in ws[r]]
        pid = row_vals[COL_PID]
        if pid is None:
            continue
        n_rows += 1
        notes = []

        # --- BMI ---
        bmi_result = score_bmi(row_vals[COL_HEIGHT_CM], row_vals[COL_WEIGHT_KG])
        if not bmi_result:
            notes.append("Height/weight missing")

        # --- PSS-10 ---
        pss_items = [row_vals[c] for c in COL_PSS]
        pss_result = score_pss10(pss_items)
        if pss_result:
            n_pss_ok += 1
        else:
            notes.append("PSS incomplete")

        # --- PSQI ---
        psqi_input = {
            "quality": row_vals[COL_PSQI_Q6_QUALITY],
            "q2_min": row_vals[COL_PSQI_Q2_MIN],
            "hours_slept": row_vals[COL_PSQI_Q4_HOURS],
            "bedtime": row_vals[COL_PSQI_BEDTIME],
            "waketime": row_vals[COL_PSQI_WAKETIME],
            "q5a": row_vals[COL_PSQI_Q5A],
            "q5b": row_vals[COL_PSQI_Q5B], "q5c": row_vals[COL_PSQI_Q5C],
            "q5d": row_vals[COL_PSQI_Q5D], "q5e": row_vals[COL_PSQI_Q5E],
            "q5f": row_vals[COL_PSQI_Q5F], "q5g": row_vals[COL_PSQI_Q5G],
            "q5h": row_vals[COL_PSQI_Q5H], "q5i": row_vals[COL_PSQI_Q5I],
            "q5j": row_vals[COL_PSQI_Q5J],
            "med_use": row_vals[COL_PSQI_Q7_MED],
            "daytime_trouble": row_vals[COL_PSQI_Q8_TROUBLE],
            "daytime_problem": row_vals[COL_PSQI_Q9_PROBLEM],
        }
        psqi_result = score_psqi(psqi_input)
        if psqi_result:
            n_psqi_ok += 1
        else:
            notes.append("PSQI incomplete")

        # --- Nutrition (provisional) ---
        food_values = {
            headers[c]: row_vals[c]
            for c in range(FOOD_COL_START, FOOD_COL_END)
            if row_vals[c] is not None
        }
        nutr_result = score_nutrition_provisional(food_values)
        if nutr_result:
            n_nutr_ok += 1
        else:
            notes.append("FFQ not answered")

        energy_result = score_energy_protein(food_values)

        indices = [v for v in [
            pss_result["stress_index"] if pss_result else None,
            psqi_result["sleep_index"] if psqi_result else None,
            nutr_result["nutrition_index"] if nutr_result else None,
        ] if v is not None]
        wellness = round(sum(indices) / len(indices), 1) if indices else None

        out_ws.append([
            pid,
            bmi_result["bmi"] if bmi_result else None,
            bmi_result["category"] if bmi_result else None,
            pss_result["pss_total"] if pss_result else None,
            pss_result["category"] if pss_result else None,
            pss_result["stress_index"] if pss_result else None,
            psqi_result["global_score"] if psqi_result else None,
            psqi_result["category"] if psqi_result else None,
            psqi_result["sleep_index"] if psqi_result else None,
            nutr_result["nutrition_index"] if nutr_result else None,
            nutr_result["n_items_answered"] if nutr_result else 0,
            energy_result["estimated_kcal_per_day"] if energy_result else None,
            energy_result["estimated_protein_g_per_day"] if energy_result else None,
            wellness,
            "; ".join(notes),
        ])

    # widen columns a bit
    for i, col in enumerate(out_cols, start=1):
        out_ws.column_dimensions[get_column_letter(i)].width = max(14, len(col) + 2)

    out_wb.save(OUT)
    print(f"Rows processed: {n_rows}")
    print(f"PSS-10 complete: {n_pss_ok}/{n_rows}")
    print(f"PSQI complete:   {n_psqi_ok}/{n_rows}")
    print(f"FFQ answered:    {n_nutr_ok}/{n_rows}  (fruit/veg pages were blank -> provisional score only)")
    print(f"Saved -> {OUT}")


if __name__ == "__main__":
    main()
