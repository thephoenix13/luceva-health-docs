from openpyxl import Workbook
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side, GradientFill
)
from openpyxl.utils import get_column_letter

wb = Workbook()
wb.remove(wb.active)  # remove default sheet

# ── Brand colours ──────────────────────────────────────────────────────────────
NAVY       = "1A2E6E"
TEAL       = "00B8A0"
LIGHT_TEAL = "E8FAF7"
WHITE      = "FFFFFF"
LIGHT_GREY = "F8FAFD"
MID_GREY   = "E8EEF8"
DARK_GREY  = "4A5880"
TEXT       = "1A2E6E"
MUTED      = "9BA8CC"
WARN_BG    = "FFF8E7"
WARN_FG    = "78580F"

def navy_fill():   return PatternFill("solid", fgColor=NAVY)
def teal_fill():   return PatternFill("solid", fgColor=TEAL)
def light_fill():  return PatternFill("solid", fgColor=LIGHT_GREY)
def mid_fill():    return PatternFill("solid", fgColor=MID_GREY)
def white_fill():  return PatternFill("solid", fgColor=WHITE)
def warn_fill():   return PatternFill("solid", fgColor=WARN_BG)
def lteal_fill():  return PatternFill("solid", fgColor=LIGHT_TEAL)

def hdr_font(sz=10, bold=True, color=WHITE):
    return Font(name="Calibri", size=sz, bold=bold, color=color)

def body_font(sz=10, bold=False, color=TEXT):
    return Font(name="Calibri", size=sz, bold=bold, color=color)

def muted_font(sz=9, italic=True):
    return Font(name="Calibri", size=sz, italic=italic, color=MUTED)

def thin_border():
    s = Side(style="thin", color="D0D8EE")
    return Border(left=s, right=s, top=s, bottom=s)

def wrap_align(h="left", v="top"):
    return Alignment(horizontal=h, vertical=v, wrap_text=True)

def center_align():
    return Alignment(horizontal="center", vertical="center", wrap_text=True)

# ── Column definitions ──────────────────────────────────────────────────────────
COLUMNS = [
    ("Q #",          5),
    ("Question Text", 52),
    ("Input Type",   14),
    ("Answer Options / Scale", 42),
    ("Clinical Note", 38),
    ("Dr. D: Confirm / Edit",  32),
    ("Status",       14),
]

STATUS_OPTIONS = ["✓ Confirmed", "✎ Edit needed", "? Needs discussion", ""]

# ── Module data ─────────────────────────────────────────────────────────────────
modules = []

# ── M1 About You ───────────────────────────────────────────────────────────────
modules.append({
    "sheet":   "M1 — About You",
    "title":   "Module 1: About You",
    "desc":    "8 questions · ~2 min · Captures: demographics, primary goal, motivation",
    "count":   "8 questions",
    "pillar":  "All pillars",
    "questions": [
        (1, "What is your date of birth?",
            "Date picker",
            "DD/MM/YYYY",
            "Used to calculate age for BMI interpretation and age-specific risk thresholds."),
        (2, "What is your biological sex?",
            "Single choice",
            "Male / Female / Prefer not to say",
            "Used for BMI norms, caloric targets, and hormonal context. Show reassurance: 'Used only for health calculations.'"),
        (3, "What is your current height and weight?",
            "Numeric (two fields)",
            "Height: cm or ft-in toggle\nWeight: kg or lbs toggle",
            "BMI displayed instantly as a micro-insight after this answer. Foundation for all weight-related plan rules."),
        (4, "What is your occupation type?",
            "Single choice",
            "Desk job / Field or on-feet work / Irregular hours / Homemaker / Student / Retired",
            "Affects caloric expenditure estimate and movement plan recommendations."),
        (5, "What is your main health goal?",
            "Single choice",
            "Lose weight / Manage a health condition / Build fitness / Sleep better / Reduce stress / Feel more energetic / Overall wellbeing",
            "Primary goal determines which pillar the plan prioritises. Affects coaching tone throughout."),
        (6, "How long have you been working on this goal?",
            "Single choice",
            "Just starting / A few months / 1–2 years / More than 2 years",
            "Helps calibrate the plan — long-term strugglers need a different approach than first-timers."),
        (7, "Where are you based? (City)",
            "Text input",
            "Free text — city name",
            "Used for localised meal suggestions and seasonal content relevance."),
        (8, "What is motivating you to start now?",
            "Text input (optional)",
            "Free text, max 200 characters",
            "Open-ended. Used to personalise early AI coaching messages. E.g. 'wedding in 3 months' → coach references this milestone."),
    ]
})

# ── M2 Weight History ───────────────────────────────────────────────────────────
modules.append({
    "sheet":   "M2 — Weight History",
    "title":   "Module 2: Weight History",
    "desc":    "6 questions · ~2 min · Captures: weight pattern, past triggers, prior attempts",
    "count":   "6 questions",
    "pillar":  "Weight",
    "questions": [
        (1, "What is the highest weight you have reached as an adult?",
            "Numeric",
            "kg or lbs toggle",
            "Sets context for the weight loss journey. Helps establish realistic milestones."),
        (2, "How would you describe your weight pattern over the past 3 years?",
            "Single choice",
            "Gradually increasing / Yo-yo (up and down) / Fairly stable / Gradually decreasing",
            "Yo-yo pattern triggers a plan that prioritises consistency over speed. Key behavioural signal."),
        (3, "When do you tend to gain weight most? (Select all that apply)",
            "Multi-select",
            "During stress / During festivals or holidays / After illness / After stopping exercise / When working long hours / No clear pattern",
            "Identifies environmental triggers. Informs contextual coaching and seasonal nudges."),
        (4, "Have you tried any weight management programme before?",
            "Yes / No + follow-up",
            "Yes → Which ones? (Diet plan / Gym / App / Doctor-supervised / Surgery)\nNo → skip",
            "Past attempts inform what hasn't worked. Prevents repeating failed approaches in the plan."),
        (5, "What typically got in the way of sticking to past efforts?",
            "Multi-select",
            "Too restrictive / Didn't see results / Life got in the way / Too expensive / Lack of support / Never tried before / Other",
            "Directly informs plan design — if 'too restrictive' is selected, plan avoids aggressive caloric deficits."),
        (6, "At what weight do you feel your best?",
            "Numeric (optional)",
            "kg or lbs toggle",
            "Used as the initial goal weight if user hasn't set one explicitly. Anchors the plan target."),
    ]
})

# ── M3 Medical Background ───────────────────────────────────────────────────────
modules.append({
    "sheet":   "M3 — Medical Background",
    "title":   "Module 3: Medical Background",
    "desc":    "10 questions · ~3 min · Captures: comorbidities, medications, family history, reproductive health",
    "count":   "10 questions",
    "pillar":  "All pillars — clinical flags",
    "questions": [
        (1, "Do you currently have any of the following conditions? (Select all that apply)",
            "Multi-select",
            "Type 2 diabetes / Pre-diabetes / Hypertension / PCOS / Thyroid disorder (hypo or hyper) / High cholesterol / Fatty liver / Sleep apnoea / None of the above",
            "Core comorbidity screen. Each condition triggers specific plan modifications and clinical flags."),
        (2, "Are you currently taking any medications or supplements regularly?",
            "Yes / No + text",
            "Yes → text field for medication names\nNo → skip",
            "Used to flag potential drug-diet interactions and adjust coaching. E.g. insulin → exercise glucose monitoring note."),
        (3, "Do you have any joint pain, injury, or physical condition that limits your movement?",
            "Yes / No + follow-up",
            "Yes → which areas? Knee / Hip / Lower back / Shoulder / Other\nNo → skip",
            "Triggers joint-safe exercise modifications in the movement plan. Critical for high-BMI users."),
        (4, "Do you have any known food allergies or intolerances?",
            "Multi-select",
            "Lactose / Gluten / Nuts / Eggs / Soy / None / Other (text)",
            "Filters meal suggestions and nutrition coaching. Prevents unsafe recommendations."),
        (5, "Have you had any bariatric or weight-related surgery?",
            "Single choice",
            "No / Sleeve gastrectomy / Gastric bypass / Lap band / Other",
            "Post-bariatric users need a completely different nutrition protocol. Triggers specialist plan track."),
        (6, "Is there a family history of any of the following? (Select all that apply)",
            "Multi-select",
            "Type 2 diabetes / Heart disease / Obesity / Hypertension / Cancer / None / Not sure",
            "Used for long-term risk profiling. Elevates urgency of certain pillar recommendations."),
        (7, "(For women only) Are you currently pregnant, breastfeeding, or trying to conceive?",
            "Single choice",
            "Yes, pregnant / Yes, breastfeeding / Trying to conceive / No / Not applicable",
            "CRITICAL FLAG — caloric deficit is contraindicated. Exercise restricted to low-impact. Plan adapts fully."),
        (8, "(For women only) Do you have irregular periods or have you been diagnosed with PCOS?",
            "Single choice",
            "Yes, diagnosed PCOS / Irregular periods, undiagnosed / Regular periods / Not applicable",
            "Triggers PCOS-specific coaching track — breakfast timing, low-GI diet, insulin resistance focus."),
        (9, "Do you smoke or use tobacco?",
            "Single choice",
            "No / Occasionally / Daily (fewer than 10/day) / Daily (10 or more/day) / Used to, quit",
            "Affects cardiovascular risk stratification and exercise recommendations."),
        (10, "How much alcohol do you consume in a typical week?",
            "Single choice",
            "None / 1–2 drinks / 3–7 drinks / 8–14 drinks / More than 14 drinks",
            "Excess alcohol affects weight, sleep, and liver health. Informs nutrition and sleep plan."),
    ]
})

# ── M4 Nutrition & Eating ───────────────────────────────────────────────────────
modules.append({
    "sheet":   "M4 — Nutrition & Eating",
    "title":   "Module 4: Nutrition & Eating",
    "desc":    "14 questions · ~4 min · Captures: meal patterns, food quality, eating behaviours, cravings",
    "count":   "14 questions",
    "pillar":  "Nutrition",
    "questions": [
        (1, "How many meals do you eat per day (including snacks)?",
            "Single choice",
            "1 / 2 / 3 / 4 or more / Varies a lot",
            "Meal frequency informs caloric distribution and intermittent fasting suitability."),
        (2, "What time do you typically have your first meal of the day?",
            "Single choice",
            "Before 8 AM / 8–10 AM / 10 AM–12 PM / After 12 PM / I skip breakfast most days",
            "Breakfast timing is clinically linked to metabolic health and PCOS outcomes."),
        (3, "What time do you typically have your last meal?",
            "Single choice",
            "Before 7 PM / 7–8 PM / 8–9 PM / After 9 PM / Very inconsistent",
            "Late-night eating affects sleep quality and metabolic health. Informs eating window recommendations."),
        (4, "How often do you eat outside or order in?",
            "Single choice",
            "Rarely (1–2x per week) / Occasionally (3–4x per week) / Most meals / Almost all meals",
            "High outside eating frequency changes the nutrition approach — meal planning vs restaurant guidance."),
        (5, "How would you describe your overall diet quality?",
            "Scale 1–5",
            "1 = Very poor (lots of processed, fried, or fast food)\n5 = Very healthy (mostly home-cooked, balanced meals)",
            "Self-reported diet quality is a strong predictor of motivation and starting point for plan complexity."),
        (6, "Do you follow a specific diet or eating pattern?",
            "Single choice",
            "No specific diet / Vegetarian / Vegan / Jain / Keto or low carb / Intermittent fasting / Doctor-prescribed diet / Other",
            "Existing dietary restrictions must be respected in all meal recommendations."),
        (7, "Do you experience strong food cravings? If so, what kind?",
            "Multi-select",
            "Sweet / Salty or fried / Carbs (bread, rice) / Late-night snacking / No significant cravings",
            "Craving patterns inform snack substitution strategies in the nutrition plan."),
        (8, "Do you eat when you are not physically hungry? (e.g. out of boredom, stress, or habit)",
            "Scale 1–5",
            "1 = Rarely\n5 = Almost daily",
            "High score triggers emotional eating coaching module and Mind pillar prioritisation."),
        (9, "Do you eat differently when you are stressed, anxious, or upset?",
            "Single choice",
            "I eat more / I eat less / I eat the same / It depends",
            "Links Nutrition and Mind pillars. Informs stress-eating coaching approach."),
        (10, "How much water do you drink per day?",
            "Single choice",
            "Fewer than 4 glasses / 4–6 glasses / 7–8 glasses / More than 8 glasses",
            "Hydration is a basic plan priority for low scorers — easy win and engagement habit."),
        (11, "How often do you drink sugary beverages? (sodas, packaged juices, chai with sugar, etc.)",
            "Single choice",
            "Rarely / 1–2x per week / Most days / Multiple times per day",
            "Liquid calories are a major hidden contributor to weight gain in India. High frequency triggers specific coaching."),
        (12, "Do you regularly experience bloating, acidity, or digestive discomfort?",
            "Scale 1–5",
            "1 = Never\n5 = Almost daily",
            "Digestive issues may indicate food intolerances or gut health concerns. Informs meal timing and food choice guidance."),
        (13, "Do you currently take any dietary supplements?",
            "Multi-select",
            "Multivitamin / Vitamin D / Protein powder / Omega-3 / Iron / B12 / None / Other",
            "Prevents duplicate supplementation recommendations. Flags deficiency patterns."),
        (14, "How often do you eat a proper sit-down breakfast?",
            "Single choice",
            "Every day / Most days / Occasionally / Almost never",
            "Breakfast frequency is clinically linked to PCOS management and metabolic outcomes. Key plan signal."),
    ]
})

# ── M5 Movement & Body ──────────────────────────────────────────────────────────
modules.append({
    "sheet":   "M5 — Movement & Body",
    "title":   "Module 5: Movement & Body",
    "desc":    "10 questions · ~3 min · Captures: activity level, exercise habits, joint limitations",
    "count":   "10 questions",
    "pillar":  "Movement",
    "questions": [
        (1, "How would you describe your overall activity level right now?",
            "Single choice",
            "Mostly sedentary (desk, car, couch) / Lightly active (short walks, some movement) / Moderately active (exercise 2–3x per week) / Very active (daily exercise or physical job)",
            "Baseline activity level is the primary input for movement plan intensity and step goals."),
        (2, "Do you have a regular exercise routine at the moment?",
            "Single choice",
            "Yes / No / I used to but stopped",
            "'Used to but stopped' triggers a re-engagement approach rather than a beginner plan."),
        (3, "What types of exercise do you do or enjoy? (Select all that apply)",
            "Multi-select",
            "Walking / Running / Cycling / Swimming / Yoga / Weight training / Sports / None currently",
            "Exercise preferences inform the movement plan — recommendations are built around what the user will actually do."),
        (4, "How many days per week do you currently exercise?",
            "Single choice",
            "0 / 1–2 / 3–4 / 5 or more / Varies",
            "Current frequency sets the baseline. Plan increments from here rather than jumping to an ideal."),
        (5, "How long is a typical exercise session?",
            "Single choice",
            "Less than 20 min / 20–30 min / 30–45 min / 45–60 min / Over 60 min / I don't exercise regularly",
            "Duration informs weekly volume calculation. Short sessions get efficiency-focused plans."),
        (6, "Do you have joint pain, injury, or any physical limitation we should know about?",
            "Multi-select",
            "Knee pain / Hip pain / Lower back pain / Shoulder issue / Post-surgical restriction / None",
            "CRITICAL — triggers joint-safe exercise modifications. Must be respected in every movement recommendation."),
        (7, "Roughly how many steps do you take per day?",
            "Single choice",
            "Fewer than 3,000 / 3,000–6,000 / 6,000–10,000 / More than 10,000 / I don't track steps",
            "Step count is the primary Movement pillar daily metric. Baseline sets the initial step goal."),
        (8, "How many hours per day do you spend sitting?",
            "Single choice",
            "Fewer than 4 hours / 4–6 hours / 6–8 hours / More than 8 hours",
            "High sitting time triggers hourly movement reminders and desk-exercise recommendations."),
        (9, "Do you have access to a gym, park, or dedicated exercise space?",
            "Multi-select",
            "Gym membership / Park or open space nearby / Exercise equipment at home / None of the above",
            "Access determines whether plan recommends gym-based, outdoor, or home workouts."),
        (10, "What has most often stopped you from exercising consistently?",
            "Multi-select",
            "No time / Too tired / Pain or injury / No motivation / Don't know where to start / Nothing — I am fairly consistent",
            "Barrier identification directly informs the coaching approach for the Movement pillar."),
    ]
})

# ── M6 Sleep & Stress ───────────────────────────────────────────────────────────
modules.append({
    "sheet":   "M6 — Sleep & Stress",
    "title":   "Module 6: Sleep & Stress",
    "desc":    "8 questions · ~2 min · Captures: sleep quality, OSA risk, stress load, coping style",
    "count":   "8 questions",
    "pillar":  "Sleep · Mind",
    "questions": [
        (1, "How many hours of sleep do you typically get on a weeknight?",
            "Single choice",
            "Fewer than 5 / 5–6 / 6–7 / 7–8 / More than 8",
            "Under 6 hours is a primary Sleep pillar flag. Affects weight, cortisol, and nutrition coaching."),
        (2, "How would you rate your sleep quality overall?",
            "Scale 1–5",
            "1 = Very poor (I feel exhausted most mornings)\n5 = Excellent (I wake up rested and refreshed)",
            "Combined with Q1 for sleep score baseline. Low quality + adequate hours may suggest OSA or anxiety."),
        (3, "Do you have trouble falling asleep or staying asleep?",
            "Single choice",
            "No issues / Trouble falling asleep / Wake up in the night / Both / Varies",
            "Distinguishes sleep onset insomnia from sleep maintenance insomnia — different coaching approaches."),
        (4, "Do you snore loudly, or has anyone told you that you stop breathing during sleep?",
            "Single choice",
            "Yes, I have been told I stop breathing / I snore loudly but no breathing issues noted / I snore occasionally / No / Not sure / I sleep alone",
            "OSA SCREENING — 'stop breathing' answer triggers clinical flag and specialist referral prompt. Dr. D to define exact action."),
        (5, "Do you feel rested when you wake up most mornings?",
            "Single choice",
            "Yes, usually / Sometimes / Rarely / Almost never",
            "Non-restorative sleep despite adequate hours is a clinical signal. Used to confirm sleep quality score."),
        (6, "How would you rate your overall stress level in the past month?",
            "Scale 1–10",
            "1 = Very low (life feels manageable)\n10 = Very high (overwhelmed most of the time)",
            "Score 7+ triggers Mind pillar prioritisation and stress-specific coaching in the daily loop."),
        (7, "What are your main sources of stress right now? (Select all that apply)",
            "Multi-select",
            "Work / Financial / Relationships / Health (mine or family's) / Parenting / No significant stress / Prefer not to say",
            "Stress source informs the contextual coaching angle. Work stress gets different advice than relationship stress."),
        (8, "When you are under stress, what do you tend to do? (Select all that apply)",
            "Multi-select",
            "Eat more / Eat less / Skip meals / Drink more / Exercise / Sleep more or less / Withdraw socially / I manage it well",
            "Stress coping behaviour directly links to Nutrition and Mind pillar interactions in the plan."),
    ]
})

# ── M7 Mind & Mood ──────────────────────────────────────────────────────────────
modules.append({
    "sheet":   "M7 — Mind & Mood",
    "title":   "Module 7: Mind & Mood",
    "desc":    "8 questions · ~2 min · Captures: PHQ-2 screen, emotional eating, self-efficacy, motivation",
    "count":   "8 questions",
    "pillar":  "Mind",
    "questions": [
        (1, "Over the past 2 weeks, how often have you felt down, depressed, or hopeless?",
            "Scale 0–3",
            "0 = Not at all / 1 = Several days / 2 = More than half the days / 3 = Nearly every day",
            "PHQ-2 ITEM 1 — Score combined with Q2. PHQ-2 total ≥3 = depression screen positive. Dr. D to define in-app clinical action."),
        (2, "Over the past 2 weeks, how often have you had little interest or pleasure in doing things?",
            "Scale 0–3",
            "0 = Not at all / 1 = Several days / 2 = More than half the days / 3 = Nearly every day",
            "PHQ-2 ITEM 2 — Combined score with Q1. ≥3 triggers a clinical flag. What happens in the app? Dr. D to confirm."),
        (3, "Do you ever eat in response to emotions — stress, boredom, loneliness, or anxiety?",
            "Scale 1–5",
            "1 = Never\n5 = Very often",
            "Score 4–5 triggers emotional eating coaching track in both Nutrition and Mind pillars."),
        (4, "How confident are you that you can make sustainable lifestyle changes?",
            "Scale 1–10",
            "1 = Not confident at all\n10 = Completely confident",
            "Self-efficacy score. Low confidence (≤4) shifts plan to smaller, easier wins first. Key for retention."),
        (5, "How do you usually respond when you fall off track on a health goal?",
            "Single choice",
            "I give up easily / I struggle but try again / I get back on track fairly quickly / Setbacks don't affect me much",
            "Resilience signal. 'Give up easily' triggers extra accountability nudges and coach check-ins."),
        (6, "Do you have people around you who support your health goals?",
            "Single choice",
            "Strong support (family or partner actively helps) / Some support / Neutral (no pushback, no help) / It is harder with people around me",
            "Social environment affects plan adherence. 'Harder with people around' triggers specific coping strategies."),
        (7, "Have you ever sought help for emotional eating, anxiety, or low mood from a professional?",
            "Single choice",
            "Yes, currently getting support / Yes, in the past / No, but I feel I could benefit / No",
            "Flags users who may need or benefit from mental health referral alongside wellness coaching."),
        (8, "On a scale of 1–10, how motivated are you to make changes right now?",
            "Scale 1–10",
            "1 = Not at all motivated\n10 = Completely committed",
            "Readiness to change. Low score (≤5) shifts plan to a gentler, exploration-mode start rather than a prescriptive protocol."),
    ]
})

# ── M8 Goals & Readiness ────────────────────────────────────────────────────────
modules.append({
    "sheet":   "M8 — Goals & Readiness",
    "title":   "Module 8: Goals & Readiness",
    "desc":    "6 questions · ~2 min · Captures: target weight, timeline, time commitment, success definition",
    "count":   "6 questions",
    "pillar":  "All pillars — plan finalisation",
    "questions": [
        (1, "What is your target weight? (If applicable)",
            "Numeric (optional)",
            "kg or lbs toggle",
            "If blank or unrealistic (BMI < 18.5 for target), flag gently and suggest a healthy range. Dr. D to confirm the threshold message."),
        (2, "By when would you like to reach this goal?",
            "Single choice",
            "1–3 months / 3–6 months / 6–12 months / More than a year / I don't have a deadline",
            "Timeline sets the pace of the plan. Very short timelines get a gentle recalibration note."),
        (3, "How much time per day are you realistically willing to commit to your health?",
            "Single choice",
            "15 minutes / 30 minutes / 45–60 minutes / More than an hour / It varies a lot",
            "Time availability directly determines exercise plan duration and complexity of meal prep recommendations."),
        (4, "On a scale of 1–10, how ready are you to start making changes today?",
            "Scale 1–10",
            "1 = Just exploring\n10 = Ready to start immediately",
            "Readiness score ≤4 triggers a more supportive, less prescriptive plan. More 'why' content, fewer hard rules."),
        (5, "What would success look like for you in 3 months?",
            "Text input (optional)",
            "Free text, max 200 characters",
            "Used to personalise the 3-month goal framing and AI coach messaging. Captured verbatim in user context."),
        (6, "Is there anything else you would like your health coach to know before we start?",
            "Text input (optional)",
            "Free text, max 400 characters",
            "Injected directly into the AI coach's first session context. Helps the AI personalise the opening message."),
    ]
})

# ── Build workbook ──────────────────────────────────────────────────────────────
for mod in modules:
    ws = wb.create_sheet(title=mod["sheet"])
    ws.sheet_view.showGridLines = False

    # ── Title block (rows 1–4) ──────────────────────────────────────────────────
    ws.row_dimensions[1].height = 6
    ws.row_dimensions[2].height = 28
    ws.row_dimensions[3].height = 16
    ws.row_dimensions[4].height = 14
    ws.row_dimensions[5].height = 8

    num_cols = len(COLUMNS)
    last_col  = get_column_letter(num_cols)

    # Merge and style title
    ws.merge_cells(f"A2:{last_col}2")
    title_cell = ws["A2"]
    title_cell.value   = mod["title"]
    title_cell.font    = Font(name="Calibri", size=16, bold=True, color=WHITE)
    title_cell.fill    = navy_fill()
    title_cell.alignment = Alignment(horizontal="left", vertical="center", indent=2)

    ws.merge_cells(f"A3:{last_col}3")
    desc_cell = ws["A3"]
    desc_cell.value   = mod["desc"]
    desc_cell.font    = Font(name="Calibri", size=9, color="C8D4F0")
    desc_cell.fill    = PatternFill("solid", fgColor="162256")
    desc_cell.alignment = Alignment(horizontal="left", vertical="center", indent=2)

    # Metadata row
    ws.merge_cells(f"A4:C4")
    m1 = ws["A4"]
    m1.value = f"Questions: {mod['count']}    Pillar(s): {mod['pillar']}"
    m1.font  = Font(name="Calibri", size=9, color=MUTED)
    m1.fill  = PatternFill("solid", fgColor="F8FAFD")
    m1.alignment = Alignment(horizontal="left", vertical="center", indent=2)

    ws.merge_cells(f"D4:{last_col}4")
    m2 = ws["D4"]
    m2.value = "Dr. D: Please review each question. Use column F to confirm, edit, or flag for discussion."
    m2.font  = Font(name="Calibri", size=9, italic=True, color=WARN_FG)
    m2.fill  = warn_fill()
    m2.alignment = Alignment(horizontal="left", vertical="center", indent=2)

    # ── Column widths ───────────────────────────────────────────────────────────
    for i, (_, width) in enumerate(COLUMNS, start=1):
        ws.column_dimensions[get_column_letter(i)].width = width

    # ── Header row (row 6) ──────────────────────────────────────────────────────
    ws.row_dimensions[6].height = 22
    for i, (label, _) in enumerate(COLUMNS, start=1):
        cell = ws.cell(row=6, column=i, value=label)
        cell.font      = hdr_font(10, True, WHITE)
        cell.fill      = teal_fill()
        cell.alignment = center_align()
        cell.border    = thin_border()

    ws.freeze_panes = "A7"

    # ── Question rows ────────────────────────────────────────────────────────────
    for r_idx, (qnum, qtext, qtype, options, note) in enumerate(mod["questions"], start=7):
        ws.row_dimensions[r_idx].height = 72

        row_fill = white_fill() if r_idx % 2 == 1 else light_fill()

        vals = [qnum, qtext, qtype, options, note, "", ""]
        for c_idx, val in enumerate(vals, start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.border = thin_border()
            cell.alignment = wrap_align()

            if c_idx == 1:  # Q #
                cell.font = Font(name="Calibri", size=11, bold=True, color=NAVY)
                cell.fill = mid_fill()
                cell.alignment = center_align()

            elif c_idx == 2:  # Question text
                cell.font = Font(name="Calibri", size=10, bold=False, color="1A1A3A")
                cell.fill = row_fill

            elif c_idx == 3:  # Input type
                cell.font = Font(name="Calibri", size=9, bold=True, color=NAVY)
                cell.fill = lteal_fill()
                cell.alignment = center_align()

            elif c_idx == 4:  # Options
                cell.font = Font(name="Calibri", size=9, color=DARK_GREY)
                cell.fill = row_fill

            elif c_idx == 5:  # Clinical note
                cell.font = Font(name="Calibri", size=9, italic=True, color="5A6A8A")
                cell.fill = PatternFill("solid", fgColor="EEF3FC")

            elif c_idx == 6:  # Dr. D notes — blank, highlighted
                cell.fill = warn_fill()
                cell.font = Font(name="Calibri", size=10, color=WARN_FG)
                cell.value = ""

            elif c_idx == 7:  # Status
                cell.fill = PatternFill("solid", fgColor="F0FDF4")
                cell.font = Font(name="Calibri", size=9, color="166534")
                cell.value = ""
                cell.alignment = center_align()

    # ── Legend row at the bottom ─────────────────────────────────────────────────
    last_q_row = 6 + len(mod["questions"]) + 1
    ws.row_dimensions[last_q_row].height = 10
    last_q_row += 1
    ws.row_dimensions[last_q_row].height = 18
    ws.merge_cells(f"A{last_q_row}:{last_col}{last_q_row}")
    leg = ws[f"A{last_q_row}"]
    leg.value = (
        "Status guide:  ✓ Confirmed  |  ✎ Edit needed — add revised wording in column F  |  "
        "? Needs discussion — flag for alignment session  |  Leave blank if not yet reviewed"
    )
    leg.font = Font(name="Calibri", size=8, italic=True, color=MUTED)
    leg.fill = PatternFill("solid", fgColor="F8FAFD")
    leg.alignment = Alignment(horizontal="left", vertical="center", indent=2)

# ── Summary / Index sheet ────────────────────────────────────────────────────────
ws_idx = wb.create_sheet(title="Overview", index=0)
ws_idx.sheet_view.showGridLines = False
ws_idx.column_dimensions["A"].width = 6
ws_idx.column_dimensions["B"].width = 28
ws_idx.column_dimensions["C"].width = 14
ws_idx.column_dimensions["D"].width = 16
ws_idx.column_dimensions["E"].width = 40
ws_idx.column_dimensions["F"].width = 20

ws_idx.row_dimensions[1].height = 6
ws_idx.row_dimensions[2].height = 32
ws_idx.row_dimensions[3].height = 16
ws_idx.row_dimensions[4].height = 8

ws_idx.merge_cells("A2:F2")
ov_title = ws_idx["A2"]
ov_title.value = "Dr. D — Assessment Question Review"
ov_title.font  = Font(name="Calibri", size=18, bold=True, color=WHITE)
ov_title.fill  = navy_fill()
ov_title.alignment = Alignment(horizontal="left", vertical="center", indent=2)

ws_idx.merge_cells("A3:F3")
ov_sub = ws_idx["A3"]
ov_sub.value = "For review by Dr. Prashant Deshmukh  ·  8 modules  ·  70 questions  ·  July 2026"
ov_sub.font  = Font(name="Calibri", size=9, color="C8D4F0")
ov_sub.fill  = PatternFill("solid", fgColor="162256")
ov_sub.alignment = Alignment(horizontal="left", vertical="center", indent=2)

ws_idx.row_dimensions[5].height = 8
ws_idx.row_dimensions[6].height = 20

hdrs = ["#", "Module", "Questions", "Pillar(s)", "What it captures", "Dr. D reviewed?"]
for i, h in enumerate(hdrs, start=1):
    c = ws_idx.cell(row=6, column=i, value=h)
    c.font = hdr_font(10, True, WHITE)
    c.fill = teal_fill()
    c.alignment = center_align()
    c.border = thin_border()

summary_data = [
    ("M1", "About You",          "8",  "All pillars",       "Demographics, primary goal, motivation"),
    ("M2", "Weight History",     "6",  "Weight",            "Weight pattern, triggers, past attempts"),
    ("M3", "Medical Background", "10", "All — clinical",    "Comorbidities, medications, family history, reproductive health"),
    ("M4", "Nutrition & Eating", "14", "Nutrition",         "Meal patterns, food quality, eating behaviours, cravings"),
    ("M5", "Movement & Body",    "10", "Movement",          "Activity level, exercise habits, joint limitations"),
    ("M6", "Sleep & Stress",     "8",  "Sleep · Mind",      "Sleep quality, OSA risk, stress load, coping style"),
    ("M7", "Mind & Mood",        "8",  "Mind",              "PHQ-2 screen, emotional eating, self-efficacy, motivation"),
    ("M8", "Goals & Readiness",  "6",  "All — plan finalisation", "Target weight, timeline, time commitment, success definition"),
]

for r, (mod_id, name, qcount, pillar, captures) in enumerate(summary_data, start=7):
    ws_idx.row_dimensions[r].height = 22
    row_fill = white_fill() if r % 2 == 1 else light_fill()

    vals = [mod_id, name, qcount, pillar, captures, ""]
    for c, val in enumerate(vals, start=1):
        cell = ws_idx.cell(row=r, column=c, value=val)
        cell.border = thin_border()
        cell.alignment = wrap_align("center" if c in (1, 3) else "left")
        if c == 1:
            cell.font = Font(name="Calibri", size=10, bold=True, color=WHITE)
            cell.fill = navy_fill()
        elif c == 2:
            cell.font = Font(name="Calibri", size=10, bold=True, color=NAVY)
            cell.fill = row_fill
        elif c == 3:
            cell.font = Font(name="Calibri", size=10, bold=True, color=NAVY)
            cell.fill = lteal_fill()
        elif c == 6:
            cell.fill = warn_fill()
            cell.font = Font(name="Calibri", size=9, color=WARN_FG)
        else:
            cell.font = body_font(9)
            cell.fill = row_fill

ws_idx.row_dimensions[16].height = 10
ws_idx.row_dimensions[17].height = 18
ws_idx.merge_cells("A17:F17")
total = ws_idx["A17"]
total.value = "Total: 70 questions across 8 modules  ·  Estimated completion time: 15–20 minutes"
total.font  = Font(name="Calibri", size=9, bold=True, color=NAVY)
total.fill  = mid_fill()
total.alignment = Alignment(horizontal="left", vertical="center", indent=2)
total.border = thin_border()

ws_idx.row_dimensions[19].height = 14
ws_idx.merge_cells("A19:F19")
instr = ws_idx["A19"]
instr.value = (
    "Instructions for Dr. D:  Navigate to each module tab below.  "
    "In column F (Dr. D: Confirm / Edit), write your annotation against each question.  "
    "Use column G (Status) to mark: ✓ Confirmed  |  ✎ Edit needed  |  ? Needs discussion"
)
instr.font = Font(name="Calibri", size=9, italic=True, color=WARN_FG)
instr.fill = warn_fill()
instr.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=2)

# ── Save ─────────────────────────────────────────────────────────────────────────
output_path = r"D:\Projects\satva\docs\DrD_Assessment_Questions.xlsx"
wb.save(output_path)
print(f"Saved: {output_path}")
