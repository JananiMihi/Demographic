# Scoring conditions reference

## 1. Stress index — PSS-10 (Perceived Stress Scale)

Raw score range: 0–40 (10 items, each 0–4; items 4, 5, 7, 8 are reverse-scored).

| PSS total | Category |
|---|---|
| 0–13 | Low stress |
| 14–26 | Moderate stress |
| 27–40 | High stress |

`Stress_index = 100 - (PSS_total / 40) * 100` (0–100, higher = less stress)

## 2. Sleep index — PSQI (Pittsburgh Sleep Quality Index)

Global score range: 0–21 (7 components, each 0–3).

| Global score | Category |
|---|---|
| 0–5 | Good sleeper |
| 6–21 | Poor sleeper |

Component cutoffs:

| Component | Condition | Score |
|---|---|---|
| C2 Latency (Q2 min + Q5a) | 0 / 1–2 / 3–4 / 5–6 | 0 / 1 / 2 / 3 |
| C3 Duration (hours slept) | >7 / >6–7 / >5–6 / ≤5 | 0 / 1 / 2 / 3 |
| C4 Efficiency (%) | >85 / 75–85 / 65–74 / <65 | 0 / 1 / 2 / 3 |
| C5 Disturbances (sum of 9 items) | 0 / 1–9 / 10–18 / 19–27 | 0 / 1 / 2 / 3 |
| C7 Daytime dysfunction (Q8+Q9 sum) | 0 / 1–2 / 3–4 / 5–6 | 0 / 1 / 2 / 3 |

`Sleep_index = 100 - (PSQI_global / 21) * 100` (0–100, higher = better sleep)

**Note:** `PSQI_global` (0–21) and `Sleep_index` (0–100) are two different columns in the
output — not a conflict. A `Sleep_index` of 90.5 corresponds to `PSQI_global = 2`.

## 3. Nutrition index (provisional)

No fruit/vegetable data was available in the source sheet, so this is a placeholder
scoring built from whichever FFQ food columns are populated:

| Component | Formula |
|---|---|
| Discretionary score | `100 - (discretionary_servings_per_day / 3.0) * 100`, clamped 0–100 |
| Quality-protein score | `(quality_protein_servings_per_day / 2.0) * 100`, clamped 0–100 |
| **Nutrition_index** | `discretionary_score * 0.6 + quality_score * 0.4` |

Replace this with the actual research paper's formula once available.

## 4. BMI

Requires `Height (cm)` and `Weight (kg)` columns.

`BMI = weight_kg / (height_m)^2`

| BMI | Category |
|---|---|
| <18.5 | Underweight |
| 18.5–24.9 | Normal weight |
| 25–29.9 | Overweight |
| ≥30 | Obese |

## 5. Estimated daily calories and protein (provisional)

Not a direct measurement — estimated by multiplying each answered FFQ food item's
frequency-per-day (same `FREQ_TO_PER_DAY` mapping as the nutrition index) by an
approximate UK standard-portion **kcal-per-serving** and **protein-g-per-serving**
value, then summing across all matched items.

- Only food items with a defined lookup entry are counted (currently ~39 items,
  matching what's actually populated in the source sheet).
- **Fruit and vegetables are excluded** — those FFQ pages were blank in the
  source data — so totals will systematically undercount true daily intake.
- Treat these as rough relative estimates for comparing participants against
  each other, not as clinically accurate calorie/protein counts.

## Wellness score

Simple average of whichever of the three indices (stress, sleep, nutrition) are
available for that participant.
