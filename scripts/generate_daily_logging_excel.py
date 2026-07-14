from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

wb = Workbook()
wb.remove(wb.active)

# ── Colours ──────────────────────────────────────────────────────────────────
FOREST   = "0D3B2E"
GREEN    = "1B5E3B"
MID      = "2E7D52"
ACCENT   = "4CAF7D"
GOLD     = "C8952A"
GOLD_L   = "FDF3DC"
EMERALD  = "059669"
EMERALD_L= "ECFDF5"
RED      = "DC2626"
RED_L    = "FEF2F2"
AMBER_L  = "FFF8E7"
BLUE_L   = "EFF6FF"
BLUE     = "1E40AF"
PURPLE_L = "FAF5FF"
PURPLE   = "6B21A8"
WHITE    = "FFFFFF"
SURFACE  = "F9FAFB"
BORDER_C = "E5E7EB"
INK      = "0D2B1A"
MUTED    = "6B7280"
LIGHT    = "F3F4F6"

def fill(c):
    return PatternFill("solid", fgColor=c)

def bdr(color=BORDER_C, style="thin"):
    s = Side(style=style, color=color)
    return Border(left=s, right=s, top=s, bottom=s)

def bdr_top(color=FOREST):
    t = Side(style="medium", color=color)
    n = Side(style=None)
    return Border(top=t, left=n, right=n, bottom=n)

def font(sz=10, bold=False, color=INK, italic=False, name="Calibri"):
    return Font(name=name, size=sz, bold=bold, color=color, italic=italic)

def al(h="left", v="top", wrap=True, indent=0):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap, indent=indent)

def ac(wrap=True):
    return Alignment(horizontal="center", vertical="center", wrap_text=wrap)

def set_col_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

def add_title_block(ws, title, subtitle, start_row=1):
    ws.merge_cells(f"A{start_row}:H{start_row}")
    c = ws.cell(start_row, 1, title)
    c.font = font(16, bold=True, color=WHITE)
    c.fill = fill(FOREST)
    c.alignment = al("left", "center", False, indent=1)
    ws.row_dimensions[start_row].height = 36

    ws.merge_cells(f"A{start_row+1}:H{start_row+1}")
    c2 = ws.cell(start_row+1, 1, subtitle)
    c2.font = font(10, color=WHITE, italic=True)
    c2.fill = fill(GREEN)
    c2.alignment = al("left", "center", False, indent=1)
    ws.row_dimensions[start_row+1].height = 22
    return start_row + 2

def section_hdr(ws, row, label, col_span=8, bg=MID):
    ws.merge_cells(f"A{row}:{get_column_letter(col_span)}{row}")
    c = ws.cell(row, 1, label.upper())
    c.font = font(9, bold=True, color=WHITE)
    c.fill = fill(bg)
    c.alignment = al("left", "center", False, indent=1)
    ws.row_dimensions[row].height = 18
    return row + 1

def col_hdr(ws, row, labels, bgs=None, fgs=None, heights=20):
    bgs = bgs or [FOREST]*len(labels)
    fgs = fgs or [WHITE]*len(labels)
    for i, (lbl, bg, fg) in enumerate(zip(labels, bgs, fgs), 1):
        c = ws.cell(row, i, lbl)
        c.font = font(9, bold=True, color=fg)
        c.fill = fill(bg)
        c.alignment = ac()
        c.border = bdr()
    ws.row_dimensions[row].height = heights
    return row + 1

def data_row(ws, row, values, fills=None, heights=None, bold_cols=None, font_colors=None):
    fills = fills or [None]*len(values)
    bold_cols = bold_cols or []
    font_colors = font_colors or [INK]*len(values)
    for i, (val, f, fc) in enumerate(zip(values, fills, font_colors), 1):
        c = ws.cell(row, i, val)
        c.font = font(9, bold=(i in bold_cols), color=fc)
        if f:
            c.fill = fill(f)
        else:
            c.fill = fill(WHITE if row % 2 == 0 else SURFACE)
        c.alignment = al()
        c.border = bdr()
    if heights:
        ws.row_dimensions[row].height = heights
    return row + 1

def blank(ws, row, span=8, h=8):
    ws.row_dimensions[row].height = h
    return row + 1


# ════════════════════════════════════════════════════════════════════════════
# SHEET 1 — OVERVIEW
# ════════════════════════════════════════════════════════════════════════════
ws1 = wb.create_sheet("Overview")
set_col_widths(ws1, [22, 26, 26, 26, 20, 20, 20, 20])

r = add_title_block(ws1,
    "Dr. D — Daily Logging System",
    "How the daily loop captures data, drives AI adaptation, and computes the Daily Metabolic Score")

r = blank(ws1, r)

# Intro callout
ws1.merge_cells(f"A{r}:H{r}")
c = ws1.cell(r, 1, "Design principle: No manual calorie counting. No food weighing. "
             "Tap-based inputs and photo meal completion logs let the app estimate everything automatically. "
             "The AI makes small corrections across six signals — never a harsh cut the next day.")
c.font = font(9, italic=True, color=INK)
c.fill = fill(GOLD_L)
c.alignment = al(wrap=True, indent=1)
c.border = bdr(GOLD, "medium")
ws1.row_dimensions[r].height = 38
r += 1

r = blank(ws1, r)

# Two-loop summary
r = section_hdr(ws1, r, "The Two Daily Loops", bg=FOREST)
r = col_hdr(ws1, r, ["Loop", "When", "Duration", "Inputs Captured", "AI Output", "Stored In", "", ""])

loops = [
    ("Morning Check-in", "On waking", "~3 min",
     "Sleep hrs + quality, Weight, Energy level, Pain signal + location",
     "exercise_modified JSONB (rule-based swap) + templated insight_message. No AI call.",
     "daily_logs", "", ""),
    ("Evening Log", "After dinner", "~5 min",
     "Meal photo completions (×4 meals), Steps, Exercise done, Water, Hunger level, Mood, Stress",
     "metabolic_score (DMS formula) + plan_adjustments (rule engine) + templated insight_message. No AI call.",
     "daily_logs + meal_logs", "", ""),
]
for vals in loops:
    r = data_row(ws1, r, vals, heights=36, bold_cols=[1])

r = blank(ws1, r)

# Six-signal table
r = section_hdr(ws1, r, "Six Signals the AI Reads for Adaptive Adjustment", bg=GREEN)
r = col_hdr(ws1, r, ["Signal", "Captured In", "Why It Matters", "AI Uses It To", "", "", "", ""])

signals = [
    ("Calories vs target", "Meal photo completion rollup", "Over/under eating drives weight trend",
     "Decide if target needs a small upward or downward nudge tomorrow", "", "", "", ""),
    ("Protein intake", "Meal photo completion rollup", "Most Indian diets are protein-deficient; muscle preservation requires it",
     "Prioritise protein-dense meals tomorrow if deficit; never cut protein", "", "", "", ""),
    ("Step count", "Evening log manual / health sync", "NEAT (non-exercise activity) drives a large share of daily calorie burn",
     "Add a walk recommendation if steps were low; celebrate when target met", "", "", "", ""),
    ("Exercise completed", "Evening log Yes/No/Partial tap", "Skipped workouts accumulate and create plan drift",
     "Carry forward missed workout to tomorrow; never punish with calorie cut", "", "", "", ""),
    ("Sleep hours + quality", "Morning check-in", "Poor sleep raises ghrelin (hunger hormone) and impairs recovery",
     "Reduce workout intensity; flag hunger as sleep-driven, not appetite-driven", "", "", "", ""),
    ("Hunger level", "Evening log 1–5 tap", "High hunger at correct calories = targets may be too low",
     "Avoid calorie restriction when hunger is 4–5; re-evaluate target", "", "", "", ""),
]
for vals in signals:
    r = data_row(ws1, r, vals, heights=32, bold_cols=[1])

r = blank(ws1, r)

# DMS summary box
r = section_hdr(ws1, r, "Daily Metabolic Score (DMS) — at a glance", bg=FOREST)
r = col_hdr(ws1, r, ["Score Range", "Label", "What It Means", "Typical Action", "", "", "", ""])

dms_ranges = [
    ("85 – 100", "Excellent", "User hit most or all targets across all pillars", "Celebrate. Keep the plan unchanged.", "", "", "", ""),
    ("70 – 84", "Good", "Minor gaps in 1–2 signals", "Small nudge in 1 signal tomorrow. No drastic changes.", "", "", "", ""),
    ("55 – 69", "Moderate", "Consistent gap in 2–3 signals", "AI identifies the biggest lever (usually protein or sleep). Focus there.", "", "", "", ""),
    ("Below 55", "Needs attention", "Multiple signals missed", "AI flags the pattern and suggests the one change with the highest leverage.", "", "", "", ""),
]
range_fills = [EMERALD_L, EMERALD_L, AMBER_L, RED_L]
for vals, rf in zip(dms_ranges, range_fills):
    r = data_row(ws1, r, vals, fills=[rf, rf, rf, rf, rf, rf, rf, rf], heights=28, bold_cols=[1, 2])

r = blank(ws1, r)
ws1.cell(r, 1, "See sheet 'DMS Formula' for full scoring weights per signal.")
ws1.cell(r, 1).font = font(9, italic=True, color=MUTED)
r += 1


# ════════════════════════════════════════════════════════════════════════════
# SHEET 2 — MORNING CHECK-IN
# ════════════════════════════════════════════════════════════════════════════
ws2 = wb.create_sheet("Morning Check-in")
set_col_widths(ws2, [22, 20, 20, 28, 28, 20, 20, 20])

r = add_title_block(ws2,
    "Morning Check-in — Field Reference",
    "What is captured, how the user inputs it, and what the AI does with each field")
r = blank(ws2, r)

r = section_hdr(ws2, r, "Fields Captured — Morning", bg=FOREST)
r = col_hdr(ws2, r,
    ["Field", "Input Type", "Scale / Options", "Stored As", "AI Use Case", "Phase", "", ""])

morning_fields = [
    ("Sleep hours", "Number tap (0.5 step)",
     "3.0 – 10.0 hrs", "sleep_hrs (numeric)",
     "Drives exercise intensity. <6 hrs → reduce intensity. Also factored into DMS sleep signal.",
     "P2", "", ""),
    ("Sleep quality", "1–5 tap",
     "1=Very poor · 3=OK · 5=Excellent", "sleep_quality (int 1–5)",
     "Combined with sleep_hrs for DMS sleep sub-score. Poor quality at 7+ hrs still penalises score.",
     "P2", "", ""),
    ("Weight (optional)", "Decimal input (0.5 kg steps)",
     "35 – 150 kg", "weight_kg (numeric, nullable)",
     "AI uses 7-day rolling average — not single-day delta — to detect trend. Avoids overreaction to water weight.",
     "P2", "", ""),
    ("Energy level", "1–5 tap",
     "1=Exhausted · 3=Okay · 5=Energised", "energy_level (int 1–5)",
     "Energy 1–2 → reduce workout intensity in today's exercise plan. Energy 5 → may suggest adding cardio.",
     "P2", "", ""),
    ("Pain reported", "Yes / No tap",
     "Boolean", "pain_reported (boolean)",
     "If Yes: triggers pain_location selector. AI swaps painful exercises (e.g. knee pain → chair squats).",
     "P2", "", ""),
    ("Pain location", "Multi-select (if pain=Yes)",
     "Knee / Back / Shoulder / Hip / Other", "pain_location (text, nullable)",
     "AI uses location to select safe alternatives from exercise library. Logged for Dr. D review.",
     "P2", "", ""),
]
for vals in morning_fields:
    r = data_row(ws2, r, vals, heights=36, bold_cols=[1])

r = blank(ws2, r)

r = section_hdr(ws2, r, "Morning Post-Submit — What Fires (No AI)", bg=GREEN)
ws2.merge_cells(f"A{r}:H{r}")
c = ws2.cell(r, 1,
    "After morning check-in is submitted, three pure TypeScript functions fire server-side — no API call: "
    "(1) Exercise swap rules check pain_location + energy_level and write exercise_modified JSONB if needed. "
    "(2) generateInsightMessage() picks the highest-priority flagged signal and fills a template string. "
    "(3) Both are written to daily_logs. The modified exercise plan displays on the dashboard as 'Today's Movement Plan'. "
    "Total server time: <100ms.")
c.font = font(9, color=INK)
c.fill = fill(EMERALD_L)
c.alignment = al(wrap=True, indent=1)
ws2.row_dimensions[r].height = 56
r += 1

r = blank(ws2, r)

r = section_hdr(ws2, r, "Exercise Modification Scenarios", bg=FOREST)
r = col_hdr(ws2, r,
    ["Scenario", "Signal Combination", "Original Plan", "Modified Plan", "AI Reasoning", "", "", ""])

scenarios = [
    ("Knee pain reported", "pain_reported=true, pain_location=Knee",
     "Squats, Lunges, Leg press",
     "Chair squats, Seated leg raises, Upper body focus",
     "Knee-loading exercises replaced with low-impact alternatives. Workout still completed, just safely.",
     "", "", ""),
    ("Poor sleep (<5.5 hrs)", "sleep_hrs<5.5 OR sleep_quality=1",
     "45-min HIIT session",
     "20-min low-intensity walk or stretching",
     "High-intensity training after poor sleep increases cortisol and injury risk. Recovery prioritised.",
     "", "", ""),
    ("Low energy (1–2)", "energy_level<=2",
     "Resistance training + 8,000 steps",
     "Resistance training at 60% intensity + 5,000 steps",
     "Reduced intensity preserves adherence. Completing a lighter session beats skipping entirely.",
     "", "", ""),
    ("Back pain + poor sleep", "pain_location=Back + sleep_hrs<6",
     "Deadlifts, Bent-over rows",
     "Rest day. 15-min gentle walk + stretching.",
     "Back pain + fatigue = high injury risk. Full rest recommended. Tomorrow's plan unchanged.",
     "", "", ""),
    ("High energy (5)", "energy_level=5",
     "Standard resistance session",
     "Standard session + optional 15-min cardio add-on",
     "User flagged as high energy. Suggest bonus activity — not required.",
     "", "", ""),
]
for vals in scenarios:
    r = data_row(ws2, r, vals, heights=40, bold_cols=[1])


# ════════════════════════════════════════════════════════════════════════════
# SHEET 3 — MEAL LOGGING
# ════════════════════════════════════════════════════════════════════════════
ws3 = wb.create_sheet("Meal Photo Logging")
set_col_widths(ws3, [22, 20, 14, 16, 16, 22, 22, 16])

r = add_title_block(ws3,
    "Meal Photo Logging — Field Reference",
    "How completion-based meal logging works, estimation logic, and use cases")
r = blank(ws3, r)

r = section_hdr(ws3, r, "The Core Concept", bg=FOREST)
ws3.merge_cells(f"A{r}:H{r}")
c = ws3.cell(r, 1,
    "Each meal in the user's wellness plan has a planned plate photo and estimated macros "
    "(set during plan generation in Phase 1). At meal time, the user taps one of five completion levels. "
    "The app multiplies the planned kcal × completion factor to estimate what was consumed. "
    "No food weighing. No barcode scanning. No database lookup.")
c.font = font(9, color=INK)
c.fill = fill(EMERALD_L)
c.alignment = al(wrap=True, indent=1)
ws3.row_dimensions[r].height = 52
r += 1

r = blank(ws3, r)

r = section_hdr(ws3, r, "Completion Levels — The 5 Taps", bg=GREEN)
r = col_hdr(ws3, r, ["Tap", "Label", "Factor", "Kcal Example (400 kcal planned)",
                      "Protein Example (30 g planned)", "When to Use", "", ""])

taps = [
    ("✅", "Ate all", "1.00", "400 kcal", "30 g",
     "Finished the planned meal roughly as served. Minor variation is fine.", "", ""),
    ("🟡", "~75%", "0.75", "300 kcal", "22 g",
     "Left some food on the plate — roughly a quarter. Common at restaurants.", "", ""),
    ("🟠", "~50%", "0.50", "200 kcal", "15 g",
     "Ate about half. Feeling full earlier, or meal was shared.", "", ""),
    ("🔴", "Skipped", "0.00", "0 kcal", "0 g",
     "Meal not eaten at all. AI notes this and checks hunger level.", "", ""),
    ("➕", "Ate extra", "1.25", "500 kcal", "38 g",
     "Ate more than planned — second serving, snack added, larger portion.", "", ""),
]
tap_fills = [EMERALD_L, EMERALD_L, AMBER_L, RED_L, AMBER_L]
for vals, tf in zip(taps, tap_fills):
    r = data_row(ws3, r, vals, fills=[tf]*8, heights=32, bold_cols=[1, 2, 3])

r = blank(ws3, r)

r = section_hdr(ws3, r, "meal_logs Table — Full Schema", bg=FOREST)
r = col_hdr(ws3, r, ["Column", "Type", "Nullable", "Source", "Notes", "", "", ""])

schema = [
    ("user_id", "UUID (FK profiles)", "No", "Auth session", "Row-level security filters by this field.", "", "", ""),
    ("log_date", "date", "No", "System", "Date of the meal, not the log timestamp.", "", "", ""),
    ("meal_type", "enum", "No", "Meal slot UI", "breakfast / lunch / dinner / snack", "", "", ""),
    ("planned_meal_id", "text", "Yes", "Wellness plan", "References the meal item in plan_data JSONB. Null for unplanned snacks.", "", "", ""),
    ("photo_url", "text", "Yes", "Supabase Storage", "URL to planned plate photo. Null for snacks added outside plan.", "", "", ""),
    ("completion", "enum", "No", "User tap", "ate_all / pct75 / pct50 / skipped / extra", "", "", ""),
    ("estimated_kcal", "integer", "No", "Computed", "planned_kcal × completion_factor. Rounded to nearest 5.", "", "", ""),
    ("estimated_protein_g", "integer", "No", "Computed", "planned_protein_g × completion_factor. Rounded to nearest 1.", "", "", ""),
    ("logged_at", "timestamptz", "No", "System", "Used for meal timing signal in DMS (late-night eating detection).", "", "", ""),
]
for vals in schema:
    r = data_row(ws3, r, vals, heights=28, bold_cols=[1])

r = blank(ws3, r)

r = section_hdr(ws3, r, "Daily Rollup — How meal_logs feeds daily_logs", bg=GREEN)
ws3.merge_cells(f"A{r}:H{r}")
c = ws3.cell(r, 1,
    "After each evening meal tap is submitted (or at end-of-day if not fully completed), "
    "a server function sums all meal_logs for the day and writes: "
    "daily_logs.calories_estimated = SUM(estimated_kcal), "
    "daily_logs.protein_g_estimated = SUM(estimated_protein_g). "
    "These rolled-up values are what the AI reads for adaptive adjustment.")
c.font = font(9, color=INK)
c.fill = fill(GOLD_L)
c.alignment = al(wrap=True, indent=1)
ws3.row_dimensions[r].height = 48
r += 1

r = blank(ws3, r)

r = section_hdr(ws3, r, "Use Cases by Meal Completion Pattern", bg=FOREST)
r = col_hdr(ws3, r, ["Pattern", "What It Signals", "AI Response", "", "", "", "", ""])

patterns = [
    ("All meals = Ate all, hunger level 4–5",
     "Calorie target may be too low. User is eating everything and still hungry.",
     "AI suggests increasing target by 100–150 kcal. Does not cut tomorrow.",
     "", "", "", "", ""),
    ("Dinner = Skipped, hunger level 1–2",
     "Possible late intermittent fasting pattern or illness.",
     "AI notes the skip, checks if it's consistent. No alarm on single occurrence.",
     "", "", "", "", ""),
    ("Breakfast + lunch = Skipped, dinner = Ate extra",
     "Front-loaded restriction → back-loaded overeating. Common unhealthy pattern.",
     "AI flags pattern after 3 days. Recommends consistent meal timing. Sleep/hunger correlation surfaced.",
     "", "", "", "", ""),
    ("All = Skipped + hunger level 1",
     "User may be unwell or fasting intentionally.",
     "AI does not penalise DMS. Suggests gentle eating the next day.",
     "", "", "", "", ""),
    ("3/4 meals = Ate extra, steps low, exercise skipped",
     "High intake + low expenditure. Energy surplus day.",
     "AI notes the combination. Recommends adding movement tomorrow. Calories held flat — no sharp cut.",
     "", "", "", "", ""),
]
for vals in patterns:
    r = data_row(ws3, r, vals, heights=40, bold_cols=[1])


# ════════════════════════════════════════════════════════════════════════════
# SHEET 4 — DMS FORMULA
# ════════════════════════════════════════════════════════════════════════════
ws4 = wb.create_sheet("DMS Formula")
set_col_widths(ws4, [22, 10, 20, 28, 28, 20, 16, 16])

r = add_title_block(ws4,
    "Daily Metabolic Score (DMS) — Scoring Formula",
    "Weights, scoring logic per signal, and example calculation")
r = blank(ws4, r)

ws4.merge_cells(f"A{r}:H{r}")
c = ws4.cell(r, 1,
    "DMS = Σ (signal_score × weight). Computed by computeMetabolicScore(userId, date) "
    "server function after evening log is submitted. Stored in daily_logs.metabolic_score (0–100). "
    "If a signal has no data for the day (e.g. weight not logged), that signal scores 50 "
    "and data_completeness is reduced proportionally.")
c.font = font(9, color=INK)
c.fill = fill(BLUE_L)
c.alignment = al(wrap=True, indent=1)
ws4.row_dimensions[r].height = 48
r += 1
r = blank(ws4, r)

r = section_hdr(ws4, r, "Signal Weights and Scoring Rules", bg=FOREST)
r = col_hdr(ws4, r,
    ["Signal", "Weight", "Input Field(s)", "100-point Scoring Rule", "Penalty Logic", "No Data Default", "", ""])

dms_signals = [
    ("Calories vs target", "20%",
     "calories_estimated, plan calorie target",
     "Within ±10% of plan target",
     "Each 5% beyond ±10% deducts 10 pts. Max penalty 50 pts.",
     "50 pts", "", ""),
    ("Protein met", "20%",
     "protein_g_estimated, plan protein target",
     "≥90% of target = 100 pts",
     "Linear: score = (actual ÷ target) × 100. Capped at 100.",
     "50 pts", "", ""),
    ("Steps vs target", "15%",
     "steps, plan step target",
     "Met or exceeded target = 100 pts",
     "Linear: score = (actual ÷ target) × 100. Capped at 100.",
     "50 pts", "", ""),
    ("Exercise completed", "15%",
     "exercise_completed (bool), exercise_modified (JSONB)",
     "Full plan completed = 100. Modified plan + completed = 100.",
     "Partial = 60. Skipped = 0. Rest day (plan = rest) = 100.",
     "50 pts", "", ""),
    ("Sleep hrs + quality", "15%",
     "sleep_hrs, sleep_quality",
     "≥7 hrs AND quality ≥3 = 100 pts",
     "Sleep <6 hrs: deduct 20. Quality 1: deduct 15. Both: deduct 30.",
     "50 pts", "", ""),
    ("Meal timing", "5%",
     "meal_logs.logged_at timestamps",
     "No meal logged after 9:00 PM IST = 100",
     "Any meal after 9 PM = 50. After 11 PM = 0. Binary.",
     "100 pts (benefit of doubt)", "", ""),
    ("Water intake", "5%",
     "water_ml",
     "≥2,000 ml = 100 pts",
     "Linear: score = (water_ml ÷ 2000) × 100. Capped at 100.",
     "50 pts", "", ""),
    ("Mood / stress balance", "5%",
     "mood_score (1–5), stress_score (1–5)",
     "mood=5 + stress=1 = 100 pts",
     "Formula: ((mood_score × 10) + ((6 − stress_score) × 10)) ÷ 2",
     "50 pts", "", ""),
]
for vals in dms_signals:
    r = data_row(ws4, r, vals, heights=36, bold_cols=[1, 2])

r = blank(ws4, r)

r = section_hdr(ws4, r, "Example Calculation — Tuesday from the Tuesday/Wednesday scenario", bg=GREEN)
r = col_hdr(ws4, r,
    ["Signal", "Weight", "Actual", "Target / Threshold", "Sub-score (/100)", "Weighted Score", "", ""])

example_rows = [
    ("Calories", "20%", "1,850 kcal", "1,600 kcal (±10% = 1,440–1,760)", "50  (16% over → deduct 30)", "10.0", "", ""),
    ("Protein", "20%", "65 g", "100 g", "65  (65÷100×100)", "13.0", "", ""),
    ("Steps", "15%", "6,000", "8,000", "75  (6000÷8000×100)", "11.25", "", ""),
    ("Exercise", "15%", "Skipped", "Resistance session", "0", "0.0", "", ""),
    ("Sleep", "15%", "5.5 hrs, quality=2", "≥7 hrs, quality≥3", "35  (< 6 hrs: −20, quality<3: −15 on base 70)", "5.25", "", ""),
    ("Meal timing", "5%", "No late meals", "Before 9 PM", "100", "5.0", "", ""),
    ("Water", "5%", "1,600 ml", "2,000 ml", "80  (1600÷2000×100)", "4.0", "", ""),
    ("Mood/stress", "5%", "mood=3, stress=4", "mood=5, stress=1", "45  ((30+20)÷2)", "2.25", "", ""),
]
score_fills = [AMBER_L, AMBER_L, AMBER_L, RED_L, RED_L, WHITE, AMBER_L, AMBER_L]
for vals, sf in zip(example_rows, score_fills):
    r = data_row(ws4, r, vals, heights=30, fills=[sf]*8, bold_cols=[1])

# Total row
ws4.row_dimensions[r].height = 26
for col in range(1, 9):
    c = ws4.cell(r, col)
    c.fill = fill(FOREST)
    c.border = bdr()
ws4.cell(r, 1, "TOTAL DMS SCORE").font = font(10, bold=True, color=WHITE)
ws4.cell(r, 1).fill = fill(FOREST)
ws4.cell(r, 1).alignment = al()
ws4.cell(r, 1).border = bdr()
ws4.cell(r, 6, "50.75  →  DMS: 51").font = font(10, bold=True, color=GOLD_L)
ws4.cell(r, 6).fill = fill(FOREST)
ws4.cell(r, 6).alignment = al()
ws4.cell(r, 6).border = bdr()
ws4.merge_cells(f"A{r}:E{r}")
r += 1

r = blank(ws4, r)

ws4.merge_cells(f"A{r}:H{r}")
c = ws4.cell(r, 1,
    "Score of 51 → 'Needs attention' band. Dashboard shows: DMS 51 · Needs attention. "
    "AI evening message focuses on the two highest-leverage gaps: sleep and exercise.")
c.font = font(9, italic=True, color=INK)
c.fill = fill(AMBER_L)
c.alignment = al(wrap=True, indent=1)
ws4.row_dimensions[r].height = 30
r += 1


# ════════════════════════════════════════════════════════════════════════════
# SHEET 5 — ADAPTIVE ADJUSTMENT LOGIC
# ════════════════════════════════════════════════════════════════════════════
ws5 = wb.create_sheet("Adaptive Adjustment Logic")
set_col_widths(ws5, [22, 20, 20, 30, 30, 16, 16, 16])

r = add_title_block(ws5,
    "Multi-Signal Adaptive Adjustment — Rule Engine",
    "applyPlanAdjustments() in src/lib/planning/adjustments.ts — no AI, pure TypeScript rule table")
r = blank(ws5, r)

ws5.merge_cells(f"A{r}:H{r}")
c = ws5.cell(r, 1,
    "Hard constraints baked into the function: no single-day calorie cut of more than 150 kcal, "
    "no protein cut ever, no calorie restriction when hunger >= 4. "
    "Rules are priority-ordered — the first matching rule fires and subsequent rules are skipped "
    "unless they target a different signal. Output is a plain JSONB object written to plan_adjustments.")
c.font = font(9, color=INK)
c.fill = fill(GOLD_L)
c.alignment = al(wrap=True, indent=1)
ws5.row_dimensions[r].height = 44
r += 1
r = blank(ws5, r)

r = section_hdr(ws5, r, "plan_adjustments JSONB Structure", bg=FOREST)
r = col_hdr(ws5, r, ["Key", "Type", "Example Value", "What It Drives on the Dashboard", "", "", "", ""])

jsonb_fields = [
    ("calorie_target", "integer", "1600", "Tomorrow's calorie target shown in plan", "", "", "", ""),
    ("protein_target_g", "integer", "100", "Tomorrow's protein target shown in plan", "", "", "", ""),
    ("step_target", "integer", "8000", "Tomorrow's step goal shown in plan", "", "", "", ""),
    ("exercise_note", "text", "'Complete yesterday's missed resistance session'",
     "Shown as today's exercise focus note", "", "", "", ""),
    ("priority_action", "text", "'Prioritise protein at breakfast and lunch'",
     "Shown as #1 focus card on dashboard", "", "", "", ""),
    ("sleep_message", "text", "'Poor sleep is increasing your hunger — aim for 7 hrs tonight'",
     "Sleep pillar card note", "", "", "", ""),
    ("adjustment_rationale", "text", "'Calories held at target despite surplus because hunger was high'",
     "Shown in AI coaching message", "", "", "", ""),
]
for vals in jsonb_fields:
    r = data_row(ws5, r, vals, heights=30, bold_cols=[1])

r = blank(ws5, r)

r = section_hdr(ws5, r, "Signal-to-Adjustment Rules — applyPlanAdjustments() in adjustments.ts", bg=GREEN)
r = col_hdr(ws5, r,
    ["If Signal Shows", "Then Adjustment Rule", "Max Change", "Never Do", "", "", "", ""])

rules = [
    ("Calories 10–20% above target, hunger ≤2",
     "Reduce calorie target by 100–150 kcal tomorrow",
     "−150 kcal",
     "Don't cut if hunger ≥4. Don't cut protein.", "", "", "", ""),
    ("Calories 10–20% above target, hunger ≥4",
     "Hold calorie target unchanged. Flag hunger as primary issue.",
     "No change",
     "Don't restrict. Revisit target next week if pattern holds.", "", "", "", ""),
    ("Protein <70% of target",
     "Increase protein focus note. Suggest specific high-protein meal.",
     "No calorie change",
     "Never reduce protein target.", "", "", "", ""),
    ("Steps <75% of target",
     "Add 20-min walk recommendation to tomorrow's plan.",
     "No calorie change",
     "Don't increase calorie target based on step deficit alone.", "", "", "", ""),
    ("Exercise skipped (not pain-related)",
     "Carry forward the missed session to tomorrow as priority.",
     "No calorie change",
     "Don't cut calories to compensate for exercise missed.", "", "", "", ""),
    ("Sleep <6 hrs",
     "Reduce tomorrow's exercise intensity. Flag hunger as likely sleep-driven.",
     "Intensity only",
     "Don't punish with calorie cuts. Sleep is the lever, not food.", "", "", "", ""),
    ("Multiple signals missed (DMS <55)",
     "Pick the single highest-leverage change. Focus message on that one thing only.",
     "One change",
     "Don't overwhelm. One clear action beats five simultaneous corrections.", "", "", "", ""),
]
for vals in rules:
    r = data_row(ws5, r, vals, heights=36, bold_cols=[1])

r = blank(ws5, r)

r = section_hdr(ws5, r, "Full Tuesday → Wednesday Worked Example", bg=FOREST)
r = col_hdr(ws5, r, ["", "Target", "Tuesday Actual", "Gap", "Wednesday Adjustment", "", "", ""])

example = [
    ("Calories", "1,600 kcal", "1,850 kcal", "+250 kcal (+16%)", "Keep at 1,600 kcal — hunger was level 4", "", "", ""),
    ("Protein", "100 g", "65 g", "−35 g (−35%)", "Increase protein focus to 100 g. Suggest eggs at breakfast.", "", "", ""),
    ("Steps", "8,000", "6,000", "−2,000 (−25%)", "Add 20-min walk. Step target stays at 8,000.", "", "", ""),
    ("Exercise", "Resistance training", "Skipped", "Full miss", "Complete missed resistance workout — it's top priority.", "", "", ""),
    ("Sleep", "7 hrs", "5.5 hrs", "−1.5 hrs", "Prioritise sleep tonight. Reduce workout intensity slightly.", "", "", ""),
    ("Hunger", "—", "Level 4 (high)", "High", "Evidence against calorie cut. Calories held at plan target.", "", "", ""),
    ("DMS", "—", "51 (Needs attention)", "—", "3 actions to focus on: protein, exercise, sleep. Not all 6.", "", "", ""),
]
example_fills = [WHITE, WHITE, WHITE, WHITE, WHITE, AMBER_L, RED_L]
for vals, ef in zip(example, example_fills):
    r = data_row(ws5, r, vals, heights=32, fills=[ef]*8, bold_cols=[1])


# ════════════════════════════════════════════════════════════════════════════
# SHEET 6 — DATA SCHEMA
# ════════════════════════════════════════════════════════════════════════════
ws6 = wb.create_sheet("Data Schema")
set_col_widths(ws6, [26, 18, 10, 12, 10, 36, 12, 12])

r = add_title_block(ws6,
    "Data Schema — daily_logs & meal_logs",
    "Full column-level schema for both Phase 2 tables with types, nullability, and purpose")
r = blank(ws6, r)

r = section_hdr(ws6, r, "daily_logs — Extended v1.2 Schema", bg=FOREST)
r = col_hdr(ws6, r,
    ["Column", "Type", "Nullable", "Default", "Phase Added", "Purpose / Notes", "", ""])

daily_cols = [
    ("id", "UUID", "No", "gen_random_uuid()", "P2", "Primary key", "", ""),
    ("user_id", "UUID (FK profiles)", "No", "—", "P2", "Row-level security by user", "", ""),
    ("log_date", "date", "No", "—", "P2", "Date of the log entry, not the insert timestamp", "", ""),
    ("log_type", "enum", "No", "—", "P2", "morning | evening", "", ""),
    ("sleep_hrs", "numeric(3,1)", "Yes", "NULL", "P2", "Actual hours slept. Morning only.", "", ""),
    ("sleep_quality", "smallint (1–5)", "Yes", "NULL", "P2", "Self-reported quality. Morning only.", "", ""),
    ("weight_kg", "numeric(4,1)", "Yes", "NULL", "P2", "Optional. AI uses 7-day average, not single reading.", "", ""),
    ("energy_level", "smallint (1–5)", "Yes", "NULL", "P2", "Morning self-report. Drives exercise intensity.", "", ""),
    ("pain_reported", "boolean", "Yes", "NULL", "P2", "Morning only. Triggers exercise modification.", "", ""),
    ("pain_location", "text", "Yes", "NULL", "P2", "Comma-separated if multiple locations.", "", ""),
    ("exercise_modified", "JSONB", "Yes", "NULL", "P2", "AI-written exercise plan for today if pain/low energy. Morning insight output.", "", ""),
    ("steps", "integer", "Yes", "NULL", "P2", "Evening log. Health sync or manual entry.", "", ""),
    ("exercise_completed", "boolean", "Yes", "NULL", "P2", "Evening log. True if today's plan was completed.", "", ""),
    ("water_ml", "integer", "Yes", "NULL", "P2", "Evening log. Glass count × 250 ml.", "", ""),
    ("hunger_level", "smallint (1–5)", "Yes", "NULL", "P2", "Evening log. Key signal for calorie adjustment decisions.", "", ""),
    ("mood_score", "smallint (1–5)", "Yes", "NULL", "P2", "Evening log. Feeds DMS mood/stress signal.", "", ""),
    ("stress_score", "smallint (1–5)", "Yes", "NULL", "P2", "Evening log. Inverse: 5 = very stressed.", "", ""),
    ("calories_estimated", "integer", "Yes", "NULL", "P2", "Rolled up from meal_logs after evening completion.", "", ""),
    ("protein_g_estimated", "integer", "Yes", "NULL", "P2", "Rolled up from meal_logs after evening completion.", "", ""),
    ("metabolic_score", "smallint (0–100)", "Yes", "NULL", "P2", "Computed by computeMetabolicScore(). Stored after evening log.", "", ""),
    ("plan_adjustments", "JSONB", "Yes", "NULL", "P2", "Written by applyPlanAdjustments() rule engine. See Adaptive Adjustment Logic sheet. No AI.", "", ""),
    ("insight_message", "text", "Yes", "NULL", "P2", "Filled by generateInsightMessage() — templated string, no AI. One message per log.", "", ""),
    ("source", "enum", "No", "app", "P2", "app | whatsapp — how the log was submitted.", "", ""),
    ("created_at", "timestamptz", "No", "now()", "P2", "Insert timestamp.", "", ""),
]
for vals in daily_cols:
    r = data_row(ws6, r, vals, heights=24, bold_cols=[1])

r = blank(ws6, r)

r = section_hdr(ws6, r, "meal_logs — Full Schema", bg=GREEN)
r = col_hdr(ws6, r,
    ["Column", "Type", "Nullable", "Default", "Phase Added", "Purpose / Notes", "", ""])

meal_cols = [
    ("id", "UUID", "No", "gen_random_uuid()", "P2", "Primary key", "", ""),
    ("user_id", "UUID (FK profiles)", "No", "—", "P2", "Row-level security by user", "", ""),
    ("log_date", "date", "No", "—", "P2", "Date of the meal — not insert timestamp", "", ""),
    ("meal_type", "enum", "No", "—", "P2", "breakfast | lunch | dinner | snack", "", ""),
    ("planned_meal_id", "text", "Yes", "NULL", "P2", "References meal item in wellness_plans.plan_data JSONB. Null for unplanned snacks.", "", ""),
    ("photo_url", "text", "Yes", "NULL", "P2", "Supabase Storage URL for planned plate photo. Null for snacks.", "", ""),
    ("completion", "enum", "No", "—", "P2", "ate_all | pct75 | pct50 | skipped | extra", "", ""),
    ("estimated_kcal", "integer", "No", "—", "P2", "planned_kcal × factor. Computed on insert.", "", ""),
    ("estimated_protein_g", "integer", "No", "—", "P2", "planned_protein_g × factor. Computed on insert.", "", ""),
    ("logged_at", "timestamptz", "No", "now()", "P2", "Used for meal timing DMS signal (late-night eating detection).", "", ""),
]
for vals in meal_cols:
    r = data_row(ws6, r, vals, heights=28, bold_cols=[1])

r = blank(ws6, r)

r = section_hdr(ws6, r, "RLS Policies (both tables)", bg=FOREST)
ws6.merge_cells(f"A{r}:H{r}")
c = ws6.cell(r, 1,
    "SELECT: user_id = auth.uid()  |  "
    "INSERT: user_id = auth.uid()  |  "
    "UPDATE: user_id = auth.uid()  |  "
    "DELETE: disabled (logs are immutable — corrections via new log entry with source=correction)")
c.font = font(9, color=INK, name="Courier New")
c.fill = fill(SURFACE)
c.border = bdr(FOREST, "medium")
c.alignment = al(wrap=True, indent=1)
ws6.row_dimensions[r].height = 32
r += 1


# ════════════════════════════════════════════════════════════════════════════
# SHEET 7 — USE CASES
# ════════════════════════════════════════════════════════════════════════════
ws7 = wb.create_sheet("Use Cases")
set_col_widths(ws7, [22, 20, 22, 26, 26, 12, 12, 12])

r = add_title_block(ws7,
    "Daily Logging — Use Cases & Scenarios",
    "Realistic user journeys and how the system responds to each")
r = blank(ws7, r)

r = section_hdr(ws7, r, "User Archetypes", bg=FOREST)
r = col_hdr(ws7, r, ["User Type", "Typical Pattern", "Main Challenge", "How Logging Helps", "", "", "", ""])

archetypes = [
    ("Working professional, 30s",
     "Consistent morning check-in, inconsistent evening log",
     "Skips dinner due to late work. Eats junk late night.",
     "Meal timing DMS signal catches late-night eating pattern. AI suggests meal prep strategies.", "", "", "", ""),
    ("PCOS patient, weight management",
     "Diligent logger, frustrated by slow progress",
     "Under-eating protein despite following plan.",
     "Protein signal consistently flagged. AI surfaces gap week after week until addressed.", "", "", "", ""),
    ("Post-bariatric, Phase 4 user",
     "Small portion sizes, 5–6 meals a day",
     "Snack meals not in plan. Completion taps feel off.",
     "Snack meal_type allows unplanned additions. Planned_meal_id=null for snacks.", "", "", "", ""),
    ("Fitness-focused, Thrive tier",
     "Logs everything, checks DMS obsessively",
     "Over-training on high-stress days.",
     "DMS stress signal + energy level depress score on burnout days. AI recommends rest.", "", "", "", ""),
    ("Occasional user, Explore tier (free)",
     "Sporadic logging, long gaps",
     "Plan feels irrelevant after 2 weeks of no logging.",
     "WhatsApp nudge re-engages. data_completeness in pillar_scores tracks gaps — plan doesn't drift on partial data.", "", "", "", ""),
]
for vals in archetypes:
    r = data_row(ws7, r, vals, heights=40, bold_cols=[1])

r = blank(ws7, r)

r = section_hdr(ws7, r, "What a Perfect Week of Logging Looks Like", bg=GREEN)
r = col_hdr(ws7, r,
    ["Day", "Morning", "Evening Meals", "Steps / Exercise", "DMS", "System Response (rule-based)", "", ""])

week = [
    ("Monday", "Sleep 7.5, Energy 4, No pain",
     "All 4 meals = Ate all", "9,200 steps, Resistance ✓", "88",
     "Excellent. Keep the plan. One small protein boost for Tuesday.", "", ""),
    ("Tuesday", "Sleep 5.5, Energy 2, No pain",
     "Breakfast skip, Lunch ~75%, Dinner = Ate all",
     "5,000 steps, Strength skipped", "51",
     "Needs attention. Sleep drove today's gaps. Rest + 7hrs sleep tonight is the #1 action.", "", ""),
    ("Wednesday", "Sleep 7, Energy 3, Knee pain",
     "All meals ~75% (not hungry)", "7,500 steps, Chair workout ✓",
     "74",
     "Good. Exercise swap completed. Protein slightly low — focus tomorrow.", "", ""),
    ("Thursday", "Sleep 8, Energy 5, No pain",
     "All meals Ate all + one snack extra",
     "10,200 steps, Resistance ✓", "79",
     "Good. Strong day. Extra snack nudged calories slightly over. No action needed.", "", ""),
    ("Friday", "Sleep 6.5, Energy 3, No pain",
     "Lunch Skipped (meeting), Dinner Ate extra",
     "6,800 steps, Cardio ✓", "66",
     "Moderate. Front-skip / back-load pattern. Suggest lunch prep for next week.", "", ""),
    ("Saturday", "Sleep 7.5, Energy 4, No pain",
     "All meals = Ate all", "12,000 steps (walk), Rest day",
     "85",
     "Excellent rest day. Steps high. Recovery complete.", "", ""),
    ("Sunday", "Sleep 8, Energy 5, No pain",
     "All meals = Ate all", "8,500 steps, Yoga ✓",
     "90",
     "Excellent. Weekly average DMS: 76 — Good band. Weekly report generated.", "", ""),
]
dms_fills = [EMERALD_L, RED_L, AMBER_L, AMBER_L, AMBER_L, EMERALD_L, EMERALD_L]
for vals, wf in zip(week, dms_fills):
    r = data_row(ws7, r, vals, heights=36, fills=[wf]*8, bold_cols=[1, 5])

r = blank(ws7, r)

r = section_hdr(ws7, r, "Edge Cases & Handling", bg=FOREST)
r = col_hdr(ws7, r, ["Edge Case", "How Rule Engine Handles It", "", "", "", "", "", ""])

edges = [
    ("User doesn't log for 3 days",
     "data_completeness = 0 for those days. DMS not computed. WhatsApp nudge on Day 2. "
     "Plan_adjustments not written — plan stays at last known targets. No false score calculated.",
     "", "", "", "", "", ""),
    ("Weight spikes 2 kg overnight",
     "AI reads 7-day average, not single reading. Single spike ignored. "
     "If 7-day trend rises for 10+ days, AI surfaces it in weekly report.",
     "", "", "", "", "", ""),
    ("All meals logged as 'Skipped' but hunger is 1",
     "Possible illness or intentional fast. DMS not penalised for calories if hunger is 1. "
     "Flagged for Dr. D review if pattern repeats 3+ days.",
     "", "", "", "", "", ""),
    ("User logs the same meal multiple times",
     "UI prevents duplicate meal_type on same log_date. Second tap on same slot overwrites the first.",
     "", "", "", "", "", ""),
    ("Pain reported but exercise completed anyway",
     "pain_reported and exercise_completed can both be true. "
     "AI notes in weekly report: user completing exercise despite pain — flag for Dr. D.",
     "", "", "", "", "", ""),
]
for vals in edges:
    r = data_row(ws7, r, vals, heights=44, bold_cols=[1])


# ════════════════════════════════════════════════════════════════════════════
# SHEET 8 — INSIGHT MESSAGE TEMPLATES
# ════════════════════════════════════════════════════════════════════════════
ws8 = wb.create_sheet("Insight Message Templates")
set_col_widths(ws8, [20, 22, 36, 28, 20, 14, 14, 14])

r = add_title_block(ws8,
    "Insight Message Templates — generateInsightMessage()",
    "src/lib/insights/templates.ts — priority-ordered rules; highest-priority match wins; zero API cost")
r = blank(ws8, r)

ws8.merge_cells(f"A{r}:H{r}")
c = ws8.cell(r, 1,
    "generateInsightMessage(logEntry, planTargets) checks rules top-to-bottom. "
    "The first matching rule fills its template with actual values and returns. "
    "One message per log submission — not a list. "
    "Template variables in {curly braces} are substituted with real numbers before display. "
    "Morning and evening templates are separate priority lists.")
c.font = font(9, color=INK)
c.fill = fill(BLUE_L)
c.alignment = al(wrap=True, indent=1)
ws8.row_dimensions[r].height = 48
r += 1
r = blank(ws8, r)

r = section_hdr(ws8, r, "Morning Templates — Priority Order (first match wins)", bg=FOREST)
r = col_hdr(ws8, r,
    ["Priority", "Rule Condition", "Template String", "Example Output", "Tone", "", "", ""])

morning_templates = [
    ("1 — Highest", "pain_reported = true",
     "Pain noted in {pain_location}. We've swapped {original_exercise} for {modified_exercise} today — still a great session.",
     "Pain noted in knee. We've swapped squats for chair exercises today — still a great session.",
     "Supportive", "", "", ""),
    ("2", "sleep_hrs < 6 OR sleep_quality = 1",
     "Short night ({sleep_hrs} hrs). Today's workout is at reduced intensity — your body needs the recovery.",
     "Short night (5.5 hrs). Today's workout is at reduced intensity — your body needs the recovery.",
     "Reassuring", "", "", ""),
    ("3", "energy_level <= 2",
     "Energy is low today. We've eased the plan — completing a lighter session still counts.",
     "Energy is low today. We've eased the plan — completing a lighter session still counts.",
     "Encouraging", "", "", ""),
    ("4", "sleep_hrs >= 7 AND energy_level >= 4",
     "Good sleep and high energy — perfect day to push the {workout_name} session.",
     "Good sleep and high energy — perfect day to push the resistance session.",
     "Motivating", "", "", ""),
    ("5 — Default", "No condition matched",
     "Morning logged. Your plan is set — let's have a strong day.",
     "Morning logged. Your plan is set — let's have a strong day.",
     "Neutral", "", "", ""),
]
for vals in morning_templates:
    r = data_row(ws8, r, vals, heights=40, bold_cols=[1, 2])

r = blank(ws8, r)

r = section_hdr(ws8, r, "Evening Templates — Priority Order (first match wins)", bg=GREEN)
r = col_hdr(ws8, r,
    ["Priority", "Rule Condition", "Template String", "Example Output", "Tone", "", "", ""])

evening_templates = [
    ("1 — Highest", "exercise_completed = false AND pain_reported = false",
     "{workout_name} is carried forward to tomorrow — it's your #1 focus for the day.",
     "Resistance training is carried forward to tomorrow — it's your #1 focus for the day.",
     "Clear / direct", "", "", ""),
    ("2", "protein_g_estimated < planTargets.protein_g * 0.70",
     "Protein was low today ({actual_protein}g vs your {target_protein}g goal). "
     "Try adding eggs or paneer at breakfast tomorrow.",
     "Protein was low today (65g vs your 100g goal). Try adding eggs or paneer at breakfast tomorrow.",
     "Practical", "", "", ""),
    ("3", "sleep_hrs < 6 AND hunger_level >= 4",
     "High hunger today is likely sleep-driven, not appetite. Aim for {target_sleep} hrs tonight "
     "and it should ease tomorrow.",
     "High hunger today is likely sleep-driven, not appetite. Aim for 7 hrs tonight and it should ease tomorrow.",
     "Educational", "", "", ""),
    ("4", "calories_estimated > planTargets.calories * 1.15 AND hunger_level <= 2",
     "Calories were a bit high today ({actual_cal} vs {target_cal} kcal). "
     "Tomorrow's target stays the same — no need to compensate.",
     "Calories were a bit high today (1,850 vs 1,600 kcal). "
     "Tomorrow's target stays the same — no need to compensate.",
     "Calm / no alarm", "", "", ""),
    ("5", "calories_estimated > planTargets.calories * 1.15 AND hunger_level >= 4",
     "You went over on calories today, but hunger was high — that's a signal, not a failure. "
     "Calories stay at {target_cal} kcal tomorrow.",
     "You went over on calories today, but hunger was high — that's a signal, not a failure. "
     "Calories stay at 1,600 kcal tomorrow.",
     "Non-judgmental", "", "", ""),
    ("6", "steps < planTargets.steps * 0.75",
     "Steps were low today ({actual_steps} vs {target_steps}). "
     "A 20-min walk tomorrow will close that gap — it's added to the plan.",
     "Steps were low today (6,000 vs 8,000). "
     "A 20-min walk tomorrow will close that gap — it's added to the plan.",
     "Action-oriented", "", "", ""),
    ("7", "metabolic_score >= 85",
     "Excellent day — DMS {score}. Everything on track. Keep it up.",
     "Excellent day — DMS 88. Everything on track. Keep it up.",
     "Celebratory", "", "", ""),
    ("8 — Default", "No condition matched",
     "Day logged. DMS: {score}. Check tomorrow's plan on the dashboard.",
     "Day logged. DMS: 74. Check tomorrow's plan on the dashboard.",
     "Neutral", "", "", ""),
]
for vals in evening_templates:
    r = data_row(ws8, r, vals, heights=44, bold_cols=[1, 2])

r = blank(ws8, r)

r = section_hdr(ws8, r, "Implementation Notes", bg=FOREST)
ws8.merge_cells(f"A{r}:H{r}")
c = ws8.cell(r, 1,
    "File: src/lib/insights/templates.ts  |  "
    "Export: generateInsightMessage(log: DailyLog, targets: PlanTargets): string  |  "
    "No async, no API call, pure function — testable with Jest.  |  "
    "Template variables use simple string replacement: template.replace('{actual_protein}', log.protein_g_estimated.toString()).  |  "
    "Add new templates by inserting a new priority block — existing priority numbers don't need to change.  |  "
    "Dr. D can review and adjust all template strings without touching logic.")
c.font = font(9, color=INK, name="Courier New")
c.fill = fill(SURFACE)
c.border = bdr(FOREST, "medium")
c.alignment = al(wrap=True, indent=1)
ws8.row_dimensions[r].height = 52
r += 1


# ════════════════════════════════════════════════════════════════════════════
# Save
# ════════════════════════════════════════════════════════════════════════════
out = r"D:\Projects\satva\docs\DrD_DailyLogging.xlsx"
wb.save(out)
print(f"Saved: {out}")
