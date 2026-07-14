from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

wb = Workbook()
wb.remove(wb.active)

# ── Colours ─────────────────────────────────────────────────────────────────────
NAVY      = "1A2E6E"
TEAL      = "00B8A0"
LT_TEAL   = "E8FAF7"
LT_NAVY   = "EEF2FF"
WHITE     = "FFFFFF"
LIGHT     = "F8FAFD"
MID       = "E8EEF8"
WARN_BG   = "FFF8E7"
WARN_FG   = "78580F"
RED_BG    = "FEF2F2"
RED_FG    = "991B1B"
GREEN_BG  = "F0FDF4"
GREEN_FG  = "166534"
PURPLE_BG = "FAF5FF"
PURPLE_FG = "6B21A8"
MUTED     = "9BA8CC"
DARK      = "1A1A3A"

def fill(c):  return PatternFill("solid", fgColor=c)
def bdr():
    s = Side(style="thin", color="D0D8EE")
    return Border(left=s, right=s, top=s, bottom=s)
def bdr_med():
    s = Side(style="medium", color="1A2E6E")
    return Border(left=s, right=s, top=s, bottom=s)
def font(sz=10, bold=False, color=DARK, italic=False):
    return Font(name="Calibri", size=sz, bold=bold, color=color, italic=italic)
def al(h="left", v="top", wrap=True, indent=0):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap, indent=indent)
def ac(): return Alignment(horizontal="center", vertical="center", wrap_text=True)

def hdr_row(ws, row, labels_widths, fill_color=NAVY, font_color=WHITE, height=22):
    ws.row_dimensions[row].height = height
    for i, (label, _) in enumerate(labels_widths, start=1):
        c = ws.cell(row=row, column=i, value=label)
        c.font      = font(10, True, font_color)
        c.fill      = fill(fill_color)
        c.alignment = ac()
        c.border    = bdr()

def title_block(ws, title, subtitle, last_col_letter, row_start=1):
    ws.row_dimensions[row_start].height = 6
    ws.row_dimensions[row_start+1].height = 30
    ws.row_dimensions[row_start+2].height = 16
    ws.row_dimensions[row_start+3].height = 8

    ws.merge_cells(f"A{row_start+1}:{last_col_letter}{row_start+1}")
    t = ws[f"A{row_start+1}"]
    t.value = title
    t.font  = font(16, True, WHITE)
    t.fill  = fill(NAVY)
    t.alignment = al("left", "center", False, 2)

    ws.merge_cells(f"A{row_start+2}:{last_col_letter}{row_start+2}")
    s = ws[f"A{row_start+2}"]
    s.value = subtitle
    s.font  = font(9, False, "C8D4F0")
    s.fill  = fill("162256")
    s.alignment = al("left", "center", False, 2)


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 1 — How It Works (Overview Flow)
# ═══════════════════════════════════════════════════════════════════════════════
ws1 = wb.create_sheet("1 — How It Works")
ws1.sheet_view.showGridLines = False

cols1 = [("A", 5), ("B", 26), ("C", 4), ("D", 38), ("E", 4), ("F", 38), ("G", 4), ("H", 26)]
for col, width in cols1:
    ws1.column_dimensions[col].width = width

title_block(ws1, "Dr. D — How the Assessment Works",
    "A plain-language walkthrough for Dr. Deshmukh · July 2026", "H")

# Section heading helper
def section_heading(ws, row, text, col_span_end, color=NAVY, height=20):
    ws.row_dimensions[row].height = height
    ws.merge_cells(f"A{row}:{col_span_end}{row}")
    c = ws[f"A{row}"]
    c.value     = text
    c.font      = font(11, True, WHITE)
    c.fill      = fill(color)
    c.alignment = al("left", "center", False, 2)

def body_cell(ws, row, col, text, bg=WHITE, fg=DARK, sz=10, bold=False,
              italic=False, h="left", v="top", colspan=None, end_col=None):
    if colspan and end_col:
        ws.merge_cells(f"{get_column_letter(col)}{row}:{end_col}{row}")
    c = ws.cell(row=row, column=col, value=text)
    c.font      = font(sz, bold, fg, italic)
    c.fill      = fill(bg)
    c.alignment = al(h, v, True, 1)
    c.border    = bdr()
    return c

# ── Step boxes ──────────────────────────────────────────────────────────────────
r = 5
ws1.row_dimensions[r].height = 8

steps = [
    ("STEP 1", "User completes the 8-module assessment\n(~15–20 minutes, once at sign-up)",
     "ARROW", "",
     "STEP 2", "System checks for Clinical Flags\n(OSA risk, PHQ-2, pregnancy, post-bariatric, etc.)",
     "ARROW", ""),
    ("", "70 questions across: About You · Weight History · Medical Background · Nutrition · Movement · Sleep & Stress · Mind & Mood · Goals",
     "", "",
     "", "If a flag is triggered → a clinical note is shown to the user before the plan is generated. Certain flags modify the plan significantly (e.g. pregnancy removes caloric deficit entirely).",
     "", ""),
]

step_colors = [NAVY, TEAL, NAVY, TEAL]
arrow_color = MID

r = 6
for row_data in steps:
    ws1.row_dimensions[r].height = 56 if r == 6 else 52
    s1_lbl, s1_body, arr1, _, s2_lbl, s2_body, arr2, _ = row_data

    # Step 1
    c = ws1.cell(row=r, column=2, value=s1_lbl if s1_lbl else s1_body)
    c.font = font(10, True if s1_lbl else False, WHITE if s1_lbl else DARK,
                  False)
    c.fill = fill(NAVY if s1_lbl else LT_NAVY)
    c.font = font(10, bool(s1_lbl), WHITE if s1_lbl else NAVY)
    c.alignment = al("center" if s1_lbl else "left", "center", True, 1)
    c.border = bdr()

    # Arrow col C
    a1 = ws1.cell(row=r, column=3, value="→" if arr1 else "")
    a1.font = font(14, True, TEAL)
    a1.fill = fill(WHITE)
    a1.alignment = ac()

    # Step 2
    c2 = ws1.cell(row=r, column=4, value=s2_lbl if s2_lbl else s2_body)
    c2.font = font(10, bool(s2_lbl), WHITE if s2_lbl else TEAL)
    c2.fill = fill(TEAL if s2_lbl else LT_TEAL)
    c2.alignment = al("center" if s2_lbl else "left", "center", True, 1)
    c2.border = bdr()

    # Arrow col E
    a2 = ws1.cell(row=r, column=5, value="→" if arr2 else "")
    a2.font = font(14, True, NAVY)
    a2.fill = fill(WHITE)
    a2.alignment = ac()

    # Step 3 col F
    c3 = ws1.cell(row=r, column=6, value=s2_lbl.replace("STEP 2","STEP 3") if s2_lbl else "")
    if r == 6:
        c3.value = "STEP 3"
        c3.font  = font(10, True, WHITE)
        c3.fill  = fill(NAVY)
    else:
        c3.value = "Plan Rules run against all answers and generate 3 priority actions per pillar. Fully deterministic — no AI guessing. Built from Dr. D's clinical protocols."
        c3.font  = font(10, False, NAVY)
        c3.fill  = fill(LT_NAVY)
    c3.alignment = al("center" if r==6 else "left", "center", True, 1)
    c3.border = bdr()

    a3 = ws1.cell(row=r, column=7, value="→" if r==6 else "")
    a3.font = font(14, True, TEAL)
    a3.fill = fill(WHITE)
    a3.alignment = ac()

    c4 = ws1.cell(row=r, column=8, value="STEP 4" if r==6 else "Baseline scores (0–100) are set for each of the 5 pillars. Daily check-in logs then update these scores every day.")
    c4.font = font(10, r==6, WHITE if r==6 else TEAL)
    c4.fill = fill(TEAL if r==6 else LT_TEAL)
    c4.alignment = al("center" if r==6 else "left", "center", True, 1)
    c4.border = bdr()

    r += 1

ws1.row_dimensions[r].height = 8
r += 1

# ── What happens with the data table ────────────────────────────────────────────
section_heading(ws1, r, "What happens with each answer", "H", NAVY)
r += 1

ws1.row_dimensions[r].height = 20
hdr_row(ws1, r, [("", 5), ("Module / Answer", 26), ("", 4), ("Feeds into", 38),
                 ("", 4), ("Produces", 38), ("", 4), ("Example", 26)], TEAL, WHITE)
r += 1

flow_rows = [
    ("M1 Q3 — Height & Weight",
     "BMI calculation (instant)",
     "Risk tier · Weight pillar baseline · GLP-1 eligibility check",
     "BMI 31.2 → Overweight Class 1 → moderate caloric deficit plan"),

    ("M3 Q1 — Comorbidities",
     "Clinical flag check + plan modification",
     "PCOS track / diabetes track / thyroid note / OSA flag",
     "PCOS selected → breakfast timing + low-GI diet becomes top Nutrition priority"),

    ("M4 Q2 — First meal time\nM4 Q14 — Breakfast frequency",
     "Nutrition plan rules",
     "Breakfast priority action in the plan",
     "Skips breakfast + PCOS → 'Eat high-protein breakfast within 1 hour of waking'"),

    ("M6 Q4 — Snoring / breathing",
     "OSA clinical flag",
     "Referral note shown before plan · Exercise intensity moderated",
     "'Stop breathing' selected → flag shown, specialist referral suggested"),

    ("M7 Q1 + Q2 — PHQ-2 items",
     "Depression screen",
     "PHQ-2 score ≥3 → clinical note + gentler plan start",
     "Score 3 → 'We noticed you may be going through a difficult time…'"),

    ("M7 Q4 — Confidence score\nM8 Q4 — Readiness score",
     "Plan complexity setting",
     "Low scores → simpler plan, smaller milestones, more encouragement",
     "Confidence 3/10 → plan starts with 1 habit change, not 5"),

    ("M8 Q5 — Success in 3 months\nM1 Q8 — Motivation",
     "AI coaching context (buildUserContext)",
     "Injected into every AI coaching message",
     "'Wedding in 4 months' → AI references this milestone in nudges"),
]

alt = True
for (mod, feeds, produces, example) in flow_rows:
    ws1.row_dimensions[r].height = 52
    bg = WHITE if alt else LIGHT
    for col, (val, col_bg) in enumerate([
        (mod, LT_NAVY), ("→", WHITE), (feeds, LT_TEAL),
        ("→", WHITE), (produces, bg), ("→", WHITE), (example, bg)
    ], start=2):
        c = ws1.cell(row=r, column=col, value=val)
        c.font = font(9, False, NAVY if col_bg in (LT_NAVY, LT_TEAL) else DARK,
                      col == 3 or col == 5 or col == 7)
        c.fill = fill(col_bg if col_bg != WHITE else bg)
        if val == "→":
            c.font = font(14, True, TEAL)
            c.fill = fill(WHITE)
            c.alignment = ac()
        else:
            c.alignment = al("left", "top", True, 1)
        c.border = bdr()
    alt = not alt
    r += 1

ws1.row_dimensions[r].height = 8
r += 1

# ── Daily loop section ──────────────────────────────────────────────────────────
section_heading(ws1, r, "After the assessment — the daily loop", "H", TEAL)
r += 1

ws1.row_dimensions[r].height = 66
ws1.merge_cells(f"B{r}:H{r}")
loop_text = (
    "Every day after the assessment, the user completes two short check-ins:\n\n"
    "MORNING (3 taps, ~30 seconds):  Sleep quality (1–5)  ·  Weight (optional kg entry)  ·  Energy level (1–5)\n\n"
    "EVENING (4 taps, ~30 seconds):  Eating quality (1–5)  ·  Movement (1–5)  ·  Mood (1–5)  ·  Stress (1–5)\n\n"
    "These inputs update the 5 pillar scores daily. The AI uses both the assessment baseline AND the last 7 days of "
    "check-in logs to generate each morning insight and coaching message. The plan is reviewed at the end of each month "
    "via a 20-question re-assessment that refreshes the baseline."
)
c = ws1.cell(row=r, column=2, value=loop_text)
c.font = font(10, False, DARK)
c.fill = fill(LIGHT)
c.alignment = al("left", "top", True, 1)
c.border = bdr_med()
r += 1

ws1.row_dimensions[r].height = 8
r += 1
ws1.merge_cells(f"B{r}:H{r}")
note = ws1[f"B{r}"]
note.value = "Dr. D: Does this flow match your clinical intent? Any step you'd add or change? Please annotate below or in Sheet 2."
note.font  = font(9, True, WARN_FG, True)
note.fill  = fill(WARN_BG)
note.alignment = al("left", "center", False, 2)
note.border = bdr()
ws1.row_dimensions[r].height = 18

r += 1
ws1.row_dimensions[r].height = 52
ws1.merge_cells(f"B{r}:H{r}")
ans = ws1[f"B{r}"]
ans.value = ""
ans.fill  = fill(WARN_BG)
ans.border = bdr()


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 2 — Pillar Score Logic
# ═══════════════════════════════════════════════════════════════════════════════
ws2 = wb.create_sheet("2 — Pillar Score Logic")
ws2.sheet_view.showGridLines = False

col_defs2 = [6, 20, 30, 24, 24, 28]
col_hdrs2 = ["Pillar", "Day 0 baseline\n(from assessment)",
             "Daily inputs that update the score",
             "Proposed weighting",
             "Score range meaning",
             "Dr. D: Confirm weighting / edit"]
for i, w in enumerate(col_defs2, start=1):
    ws2.column_dimensions[get_column_letter(i)].width = w

title_block(ws2, "Pillar Score Logic — How 0–100 scores are calculated",
    "Assessment sets Day 0. Daily check-in updates scores every day. Dr. D to confirm weightings.", "F")

ws2.row_dimensions[5].height = 8
hdr_row(ws2, 6, list(zip(col_hdrs2, col_defs2)), NAVY, WHITE, 36)
ws2.freeze_panes = "A7"

pillar_data = [
    ("⚖️ Weight", "NAVY",
     "BMI vs healthy range\nGoal weight gap\nWeight history pattern (yo-yo / stable / rising)",
     "Morning weight log vs 7-day trend",
     "Weight trend 50%\nEating quality 30%\nMovement 20%",
     "0–39: Significant concern\n40–59: Needs focus\n60–79: On track\n80–100: Performing well"),

    ("🍽️ Nutrition", "TEAL",
     "Diet quality self-rating (M4 Q5)\nMeal timing score\nEmotional eating score\nBreakfast frequency",
     "Evening eating quality tap (1–5)",
     "Eating quality 70%\nAssessment baseline 30%\n(scales down over 90 days)",
     "0–39: High risk — plan intervention needed\n40–59: Moderate — active coaching\n60–79: Good habits forming\n80–100: Consistent"),

    ("🏃 Movement", "NAVY",
     "Activity level (M5 Q1)\nExercise days per week (M5 Q4)\nStep count estimate (M5 Q7)\nJoint limitations",
     "Evening movement tap (1–5)",
     "Movement tap 60%\nStep goal adherence 40%\n(if steps tracked)",
     "0–39: Sedentary — priority action\n40–59: Light activity\n60–79: Meeting targets\n80–100: Active lifestyle"),

    ("😴 Sleep", "TEAL",
     "Sleep hours (M6 Q1)\nSleep quality rating (M6 Q2)\nOSA risk flag (M6 Q4)\nResting vs exhausted",
     "Morning sleep quality tap (1–5)\nMorning energy tap (1–5)",
     "Sleep quality tap 70%\nEnergy tap 30%",
     "0–39: Clinically concerning\n40–59: Poor — active coaching\n60–79: Acceptable\n80–100: Restorative sleep"),

    ("🧠 Mind", "NAVY",
     "Stress score (M6 Q6)\nPHQ-2 result (M7 Q1+Q2)\nEmotional eating (M7 Q3)\nSelf-efficacy (M7 Q4)",
     "Evening mood tap (1–5)\nEvening stress tap (1–5, inverted — 5 = calm)",
     "Mood 50%\nStress (inverted) 50%",
     "0–39: High distress — flag\n40–59: Struggling\n60–79: Stable\n80–100: Thriving"),
]

r = 7
alt = True
for (pillar, color, baseline, daily, weighting, meaning) in pillar_data:
    ws2.row_dimensions[r].height = 80
    bg    = LT_NAVY if color == "NAVY" else LT_TEAL
    hd_bg = NAVY   if color == "NAVY" else TEAL
    row_bg = WHITE if alt else LIGHT

    vals = [pillar, baseline, daily, weighting, meaning, ""]
    for col, val in enumerate(vals, start=1):
        c = ws2.cell(row=r, column=col, value=val)
        c.border = bdr()
        if col == 1:
            c.font      = font(11, True, WHITE)
            c.fill      = fill(hd_bg)
            c.alignment = ac()
        elif col in (2, 3, 4, 5):
            c.font      = font(9, False, DARK if col != 4 else NAVY)
            c.fill      = fill(bg if col in (2,4) else row_bg)
            c.alignment = al("left", "top", True, 1)
        elif col == 6:
            c.fill      = fill(WARN_BG)
            c.font      = font(10, False, WARN_FG)
            c.alignment = al("left", "top", True, 1)
    alt = not alt
    r += 1

ws2.row_dimensions[r].height = 8
r += 1
section_heading(ws2, r, "Key questions for Dr. D", "F", TEAL)
r += 1

questions_dr_d = [
    "Should any pillar start at a modified baseline if a clinical flag is present? (e.g. OSA flag → Sleep starts at 20/100 regardless of self-rating?)",
    "Should pillar scores be visible to the user as a number, or only as a trend direction (↑ ↓ →)?",
    "Is a 0–100 scale right, or would you prefer a simpler 1–5 star or Red / Amber / Green indicator?",
    "Should all 5 pillars carry equal weight in an overall 'Wellness Score', or should some pillars weigh more (e.g. Weight pillar gets higher weight for a weight-loss-goal user)?",
]
for q in questions_dr_d:
    ws2.row_dimensions[r].height = 18
    ws2.merge_cells(f"A{r}:D{r}")
    c = ws2.cell(row=r, column=1, value=f"▸  {q}")
    c.font = font(9, False, NAVY, True)
    c.fill = fill(LT_NAVY)
    c.alignment = al("left", "center", True, 1)
    c.border = bdr()
    ws2.merge_cells(f"E{r}:F{r}")
    ans = ws2.cell(row=r, column=5, value="")
    ans.fill = fill(WARN_BG)
    ans.border = bdr()
    r += 1


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 3 — Clinical Flags
# ═══════════════════════════════════════════════════════════════════════════════
ws3 = wb.create_sheet("3 — Clinical Flags")
ws3.sheet_view.showGridLines = False

col_defs3 = [18, 24, 22, 34, 20, 28]
col_hdrs3 = ["Flag name", "Trigger condition\n(assessment answer)",
             "Questions that trigger it",
             "Proposed in-app action",
             "Plan modification",
             "Dr. D: Confirm / edit action"]
for i, w in enumerate(col_defs3, start=1):
    ws3.column_dimensions[get_column_letter(i)].width = w

title_block(ws3, "Clinical Flags — When the app must act before showing a plan",
    "Dr. D to confirm: trigger conditions, what message is shown, and how the plan changes.", "F")

ws3.row_dimensions[5].height = 8
hdr_row(ws3, 6, list(zip(col_hdrs3, col_defs3)), NAVY, WHITE, 36)
ws3.freeze_panes = "A7"

flags = [
    ("OSA Risk", RED_BG, RED_FG,
     "Told they stop breathing in sleep AND BMI > 30",
     "M6 Q4 + M1 Q3",
     "'Based on your answers, you may be at risk for sleep apnoea. We recommend discussing this with your doctor before starting an intensive exercise programme.'",
     "Exercise intensity capped at moderate. No HIIT or high-strain workouts in plan."),

    ("PHQ-2 Positive", RED_BG, RED_FG,
     "M7 Q1 + Q2 combined score ≥ 3",
     "M7 Q1 + M7 Q2",
     "'We noticed you may be going through a difficult time emotionally. Your plan will be gentler to start. We recommend speaking with a mental health professional.'",
     "Plan is simplified. Emotional eating coaching prioritised. Progress expectations reduced."),

    ("Pregnancy / Breastfeeding", RED_BG, RED_FG,
     "Currently pregnant OR breastfeeding selected",
     "M3 Q7",
     "'Your plan is adapted for your current stage. Please consult your OB/GYN before starting any new exercise.'",
     "Caloric deficit REMOVED. Exercise restricted to walking and low-impact only. No weight-loss framing."),

    ("Post-bariatric Surgery", PURPLE_BG, PURPLE_FG,
     "Any bariatric surgery type selected",
     "M3 Q5",
     "No specific flag message — plan silently switches to post-bariatric protocol.",
     "Nutrition plan uses post-bariatric macros (high protein, small frequent meals). Supplement recommendations adjusted."),

    ("Unrealistic Weight Goal", WARN_BG, WARN_FG,
     "Target weight would result in BMI < 18.5",
     "M8 Q1 + M1 Q3",
     "'Your target weight is below the healthy range for your height. We've set an initial milestone of [X kg]. We can revisit as you progress.'",
     "Target weight adjusted to lowest healthy BMI equivalent. Plan milestones recalculated."),

    ("BMI > 40 (Obese Class 3)", WARN_BG, WARN_FG,
     "Calculated BMI exceeds 40 from height/weight inputs",
     "M1 Q3",
     "GLP-1 eligibility check surfaced early. Dr. D specialist referral prompt shown.",
     "Plan is conservative on exercise intensity. GLP-1 module unlocked. Medical supervision note added."),

    ("Type 2 Diabetes on Insulin", WARN_BG, WARN_FG,
     "Type 2 diabetes selected AND insulin listed in medications",
     "M3 Q1 + M3 Q2",
     "'Since you're on insulin, monitor blood glucose before and after exercise. Discuss any new plan with your endocrinologist.'",
     "Exercise plan adds glucose monitoring note. Aggressive caloric deficit avoided."),

    ("PCOS Diagnosed", GREEN_BG, GREEN_FG,
     "PCOS diagnosed selected",
     "M3 Q1 or M3 Q8",
     "No specific flag message — PCOS coaching track activated silently.",
     "Nutrition: breakfast timing + low-GI diet elevated to top priority. Movement: resistance training prioritised. Content feed shows PCOS-specific articles."),

    ("Very Low Readiness", GREEN_BG, GREEN_FG,
     "Readiness score ≤ 4 (just exploring)",
     "M8 Q4",
     "'It looks like you're still exploring. That's completely okay. We'll start gently — no pressure, just small steps.'",
     "Plan simplified to 1–2 changes max. Prescriptive rules replaced with educational content. Re-assessed after 2 weeks."),
]

r = 7
for (flag_name, bg, fg, trigger, questions, action, plan_mod) in flags:
    ws3.row_dimensions[r].height = 72
    vals = [flag_name, trigger, questions, action, plan_mod, ""]
    for col, val in enumerate(vals, start=1):
        c = ws3.cell(row=r, column=col, value=val)
        c.border = bdr()
        if col == 1:
            c.font = font(10, True, fg)
            c.fill = fill(bg)
            c.alignment = al("left", "center", True, 1)
        elif col == 6:
            c.fill = fill(WARN_BG)
            c.font = font(10, False, WARN_FG)
            c.alignment = al("left", "top", True, 1)
        else:
            c.font = font(9, False, DARK)
            c.fill = fill(LIGHT if r % 2 == 1 else WHITE)
            c.alignment = al("left", "top", True, 1)
    r += 1

ws3.row_dimensions[r].height = 8
r += 1
section_heading(ws3, r, "Dr. D: Are there additional flags we've missed?", "F", TEAL)
r += 1
for _ in range(3):
    ws3.row_dimensions[r].height = 52
    ws3.merge_cells(f"A{r}:E{r}")
    ph = ws3[f"A{r}"]
    ph.value = "Add flag name and trigger condition here →"
    ph.font  = font(9, False, MUTED, True)
    ph.fill  = fill(LIGHT)
    ph.border = bdr()
    ph.alignment = al("left", "top", True, 1)
    c6 = ws3.cell(row=r, column=6, value="")
    c6.fill = fill(WARN_BG)
    c6.border = bdr()
    r += 1


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 4 — Plan Rules Framework
# ═══════════════════════════════════════════════════════════════════════════════
ws4 = wb.create_sheet("4 — Plan Rules Framework")
ws4.sheet_view.showGridLines = False

col_defs4 = [16, 30, 26, 36, 20]
col_hdrs4 = ["Pillar", "If this is true\n(assessment signal)",
             "Questions involved",
             "Then this priority action goes into the plan\n(Dr. D to write the exact text)",
             "Dr. D: Confirm / edit"]
for i, w in enumerate(col_defs4, start=1):
    ws4.column_dimensions[get_column_letter(i)].width = w

title_block(ws4, "Plan Rules Framework — The IF/THEN logic Dr. D must define",
    "These rules generate the personalised plan. Each rule produces ONE priority action sentence shown to the user. Dr. D writes the action text.", "E")

ws4.row_dimensions[5].height = 8

# Instruction box
ws4.row_dimensions[6].height = 52
ws4.merge_cells("A6:E6")
instr = ws4["A6"]
instr.value = (
    "HOW THIS WORKS:  Each row is one rule.  When a user's assessment answers match the 'If this is true' column, "
    "the app adds that rule's priority action to their wellness plan.  Each pillar gets its top 3 matching rules shown "
    "to the user.  The action text must be specific and actionable — not generic advice.  "
    "Example of a BAD action: 'Eat healthily.'  "
    "Example of a GOOD action: 'Eat a high-protein breakfast (eggs, paneer, or dal) within 1 hour of waking.'"
)
instr.font = font(9, False, WARN_FG, True)
instr.fill = fill(WARN_BG)
instr.alignment = al("left", "center", True, 2)
instr.border = bdr_med()

ws4.row_dimensions[7].height = 8
hdr_row(ws4, 8, list(zip(col_hdrs4, col_defs4)), NAVY, WHITE, 40)
ws4.freeze_panes = "A9"

plan_rules = [
    # (pillar, pillar_color, signal, questions, draft_action)
    ("⚖️ Weight", NAVY, "BMI 25–30, goal = weight loss", "M1 Q3 + M1 Q5", ""),
    ("⚖️ Weight", NAVY, "BMI 30–35, goal = weight loss", "M1 Q3 + M1 Q5", ""),
    ("⚖️ Weight", NAVY, "BMI > 35", "M1 Q3", ""),
    ("⚖️ Weight", NAVY, "Yo-yo weight pattern", "M2 Q2", ""),
    ("⚖️ Weight", NAVY, "Post-bariatric surgery", "M3 Q5", ""),
    ("⚖️ Weight", NAVY, "Goal = manage a health condition (not weight loss)", "M1 Q5", ""),

    ("🍽️ Nutrition", TEAL, "Skips breakfast most days", "M4 Q2 + M4 Q14", ""),
    ("🍽️ Nutrition", TEAL, "Skips breakfast + PCOS diagnosed", "M4 Q14 + M3 Q1/Q8", ""),
    ("🍽️ Nutrition", TEAL, "Eats after 9 PM most nights", "M4 Q3", ""),
    ("🍽️ Nutrition", TEAL, "Diet quality score 1–2 (very poor)", "M4 Q5", ""),
    ("🍽️ Nutrition", TEAL, "Emotional eating score ≥ 4", "M4 Q8", ""),
    ("🍽️ Nutrition", TEAL, "Sugar cravings + low breakfast frequency", "M4 Q7 + M4 Q14", ""),
    ("🍽️ Nutrition", TEAL, "Drinks sugary beverages daily", "M4 Q11", ""),
    ("🍽️ Nutrition", TEAL, "Drinks fewer than 4 glasses of water per day", "M4 Q10", ""),

    ("🏃 Movement", NAVY, "Sedentary + no exercise routine", "M5 Q1 + M5 Q2", ""),
    ("🏃 Movement", NAVY, "Knee or hip pain flagged", "M3 Q3 + M5 Q6", ""),
    ("🏃 Movement", NAVY, "Steps < 3,000 per day", "M5 Q7", ""),
    ("🏃 Movement", NAVY, "Sitting > 8 hours per day", "M5 Q8", ""),
    ("🏃 Movement", NAVY, "Already exercises 3+ days per week (advanced)", "M5 Q4", ""),
    ("🏃 Movement", NAVY, "BMI > 35 + no joint pain", "M1 Q3 + M5 Q6", ""),

    ("😴 Sleep", TEAL, "Sleep < 6 hours most nights", "M6 Q1", ""),
    ("😴 Sleep", TEAL, "Sleep quality score 1–2 + doesn't feel rested", "M6 Q2 + M6 Q5", ""),
    ("😴 Sleep", TEAL, "OSA risk flagged (clinical flag also triggered)", "M6 Q4", ""),
    ("😴 Sleep", TEAL, "Eats after 9 PM + poor sleep quality", "M4 Q3 + M6 Q2", ""),
    ("😴 Sleep", TEAL, "High stress + trouble falling asleep", "M6 Q3 + M6 Q6", ""),

    ("🧠 Mind", NAVY, "Stress score ≥ 7", "M6 Q6", ""),
    ("🧠 Mind", NAVY, "Emotional eating score ≥ 4 (Mind angle)", "M7 Q3", ""),
    ("🧠 Mind", NAVY, "PHQ-2 ≥ 3 (mild depression risk)", "M7 Q1 + M7 Q2", ""),
    ("🧠 Mind", NAVY, "Self-efficacy ≤ 4 (low confidence)", "M7 Q4", ""),
    ("🧠 Mind", NAVY, "Motivation score ≤ 5", "M7 Q8", ""),
    ("🧠 Mind", NAVY, "Gives up easily on setbacks", "M7 Q5", ""),
    ("🧠 Mind", NAVY, "No social support + high stress", "M7 Q6 + M6 Q6", ""),
]

r = 9
prev_pillar = ""
for (pillar, p_color, signal, questions, action) in plan_rules:
    ws4.row_dimensions[r].height = 44
    bg = LT_NAVY if p_color == NAVY else LT_TEAL
    row_bg = WHITE if r % 2 == 1 else LIGHT

    vals = [pillar, signal, questions, action, ""]
    for col, val in enumerate(vals, start=1):
        c = ws4.cell(row=r, column=col, value=val)
        c.border = bdr()
        if col == 1:
            show = pillar if pillar != prev_pillar else ""
            c.value     = show
            c.font      = font(10, True, WHITE)
            c.fill      = fill(p_color)
            c.alignment = ac()
        elif col == 2:
            c.font = font(9, False, DARK)
            c.fill = fill(bg)
            c.alignment = al("left", "top", True, 1)
        elif col == 3:
            c.font = font(9, True, p_color)
            c.fill = fill(row_bg)
            c.alignment = al("left", "top", True, 1)
        elif col == 4:
            c.value = "← Dr. D to write the specific priority action text here"
            c.font  = font(9, False, MUTED, True)
            c.fill  = fill(WARN_BG)
            c.alignment = al("left", "top", True, 1)
        elif col == 5:
            c.fill = fill(WARN_BG)
            c.font = font(9, False, WARN_FG)
            c.alignment = al("left", "top", True, 1)
    prev_pillar = pillar
    r += 1


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 5 — AI Context (buildUserContext)
# ═══════════════════════════════════════════════════════════════════════════════
ws5 = wb.create_sheet("5 — AI Coaching Context")
ws5.sheet_view.showGridLines = False

ws5.column_dimensions["A"].width = 22
ws5.column_dimensions["B"].width = 50
ws5.column_dimensions["C"].width = 50

title_block(ws5, "AI Coaching Context — What the AI knows about every user",
    "Every AI message (morning insight, coaching chat, evening nudge) is personalised using this compressed user profile.", "C")

ws5.row_dimensions[5].height = 8
ws5.row_dimensions[6].height = 22

for i, h in enumerate(["Data Category", "What's included", "Example value"], start=1):
    c = ws5.cell(row=6, column=i, value=h)
    c.font = font(10, True, WHITE)
    c.fill = fill(NAVY)
    c.alignment = ac()
    c.border = bdr()
ws5.freeze_panes = "A7"

context_rows = [
    ("Demographics",
     "Age, biological sex, city, occupation type",
     "Female, 34, Delhi, desk job"),
    ("Body metrics",
     "Current weight, height, BMI, goal weight, weight gap",
     "Weight 82kg, height 163cm, BMI 30.8, goal 68kg (−14kg)"),
    ("Primary goal",
     "Main health goal + time in goal + motivation text",
     "Goal: weight loss · 2 years struggling · 'Wedding in 4 months'"),
    ("Medical background",
     "Active comorbidities, medications, joint limitations, post-bariatric status",
     "PCOS diagnosed · Metformin · No joint issues"),
    ("Nutrition profile",
     "Diet quality score, meal timing, eating behaviours, dietary type, cravings",
     "Diet quality 2/5 · Skips breakfast · Emotional eating 4/5 · Vegetarian"),
    ("Movement profile",
     "Activity level, exercise days, step count, joint flags, access",
     "Lightly active · 1–2 days/week · ~4,000 steps · Park nearby"),
    ("Sleep profile",
     "Sleep hours, quality score, OSA flag, rested score",
     "5.5 hours avg · Quality 2/5 · No OSA flag · Rarely feels rested"),
    ("Mind profile",
     "Stress score, PHQ-2 result, self-efficacy, motivation, support",
     "Stress 7/10 · PHQ-2: 1 (negative) · Confidence 4/10 · Some support"),
    ("Plan priorities",
     "Top 3 actions per pillar generated by plan rules",
     "Nutrition: Eat breakfast within 1hr of waking · Sleep: Stop screens by 10 PM · …"),
    ("Active clinical flags",
     "Flags triggered from assessment",
     "PCOS track active · Low readiness mode"),
    ("Last 7 days of logs",
     "Daily check-in scores for each pillar over the past week",
     "Sleep avg 2.8 · Nutrition avg 3.1 · Movement avg 3.8 · Mood avg 3.0 · Stress avg 3.5"),
    ("Readiness + motivation",
     "Readiness score, motivation score, how they handle setbacks",
     "Readiness 6/10 · Motivation 7/10 · Struggles but tries again"),
    ("Success definition",
     "User's own 3-month success statement",
     "'Feel comfortable in my wedding outfit and have more energy'"),
]

r = 7
alt = True
for (cat, what, example) in context_rows:
    ws5.row_dimensions[r].height = 44
    bg = WHITE if alt else LIGHT
    for col, (val, col_bg, col_fg) in enumerate([
        (cat,     LT_NAVY, NAVY),
        (what,    bg,      DARK),
        (example, LT_TEAL, "005A4E"),
    ], start=1):
        c = ws5.cell(row=r, column=col, value=val)
        c.font      = font(9, col==1, col_fg)
        c.fill      = fill(col_bg)
        c.alignment = al("left", "top", True, 1)
        c.border    = bdr()
    alt = not alt
    r += 1

ws5.row_dimensions[r].height = 8
r += 1
section_heading(ws5, r, "What this means in practice", "C", TEAL)
r += 1
ws5.row_dimensions[r].height = 80
ws5.merge_cells(f"A{r}:C{r}")
ex = ws5[f"A{r}"]
ex.value = (
    "EXAMPLE — How the AI uses this context:\n\n"
    "Same question, two users: 'I ate badly last night, what should I do today?'\n\n"
    "User A (high stress, PCOS, skips breakfast, wedding goal):\n"
    "'One bad evening doesn't change the plan. For PCOS especially, this morning matters more than last night — "
    "eat a protein-rich breakfast within the hour. Given your wedding is 4 months away, consistency over perfection is what moves the needle.'\n\n"
    "User B (post-bariatric, low readiness, joint pain):\n"
    "'That's completely fine — one meal doesn't undo your progress. Just focus on your next small meal and keep portions "
    "manageable. With your surgery history, regular small meals beat any restriction mindset.'"
)
ex.font = font(9, False, DARK)
ex.fill = fill(LIGHT)
ex.alignment = al("left", "top", True, 1)
ex.border = bdr_med()
r += 1

ws5.row_dimensions[r].height = 8
r += 1
ws5.merge_cells(f"A{r}:C{r}")
note5 = ws5[f"A{r}"]
note5.value = "Dr. D: Is there any data point from the assessment that you feel MUST be in every AI response? Any context you'd add or remove from this profile?"
note5.font  = font(9, True, WARN_FG, True)
note5.fill  = fill(WARN_BG)
note5.alignment = al("left", "center", True, 2)
note5.border = bdr()
ws5.row_dimensions[r].height = 18
r += 1
ws5.row_dimensions[r].height = 52
ws5.merge_cells(f"A{r}:C{r}")
ans5 = ws5[f"A{r}"]
ans5.fill = fill(WARN_BG)
ans5.border = bdr()


# ── Save ─────────────────────────────────────────────────────────────────────────
output_path = r"D:\Projects\satva\docs\DrD_Assessment_Logic.xlsx"
wb.save(output_path)
print(f"Saved: {output_path}")
