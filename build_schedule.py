"""
Build KPMG_Schedule.xlsx — a personal lean-bulk training + life schedule.

Generates a styled, color-coded Excel workbook with six sheets:
  1. Weekly Schedule   - time grid (05:00->23:00, Sun->Sat), color-coded blocks
  2. Training Detail   - gym day exercises, run plan, Muay Thai focus
  3. Nutrition         - calorie/macro targets + daily meal template
  4. Grocery & Budget  - weekly top-up list, auto-summed vs 10 BD cap
  5. Habits Tracker    - daily habit checkboxes + weekly weigh-in log
  6. 2-Month Overview  - 8-week milestones / bodyweight / review notes

Run:  python build_schedule.py   ->  produces KPMG_Schedule.xlsx
"""

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------- palette ----
NAVY      = "1F3864"   # headers
LIGHTHEAD = "2E5496"   # sub headers
WHITE     = "FFFFFF"
GREY      = "F2F2F2"

C_WORK    = "B4C7E7"   # work          - blue
C_GYM     = "C6E0B4"   # gym           - green
C_RUN     = "FFE699"   # running       - amber
C_MT      = "F4B183"   # muay thai     - orange
C_BIZ     = "D9C3E8"   # business      - purple
C_REC     = "D6DCE5"   # recovery      - grey-blue
C_MEAL    = "FCE4D6"   # meals         - peach
C_SLEEP   = "DDEBF7"   # sleep/wind    - pale blue

THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT   = Alignment(horizontal="left", vertical="center", wrap_text=True)


def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)


def style_title(ws, text, ncols, row=1):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1, value=text)
    c.font = Font(bold=True, size=15, color=WHITE)
    c.fill = fill(NAVY)
    c.alignment = CENTER
    ws.row_dimensions[row].height = 26


def style_subtitle(ws, text, ncols, row):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1, value=text)
    c.font = Font(bold=True, size=11, color=WHITE)
    c.fill = fill(LIGHTHEAD)
    c.alignment = LEFT


def header_cell(ws, row, col, value):
    c = ws.cell(row=row, column=col, value=value)
    c.font = Font(bold=True, color=WHITE)
    c.fill = fill(NAVY)
    c.alignment = CENTER
    c.border = BORDER
    return c


def cell(ws, row, col, value, color=None, bold=False, align=CENTER):
    c = ws.cell(row=row, column=col, value=value)
    c.alignment = align
    c.border = BORDER
    c.font = Font(bold=bold, size=10)
    if color:
        c.fill = fill(color)
    return c


DAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"]


# =====================================================================
# Sheet 1 — Weekly Schedule (time grid)
# =====================================================================
def sheet_weekly(wb):
    ws = wb.active
    ws.title = "Weekly Schedule"

    # (color, label) per (time-slot, day). None => empty.
    # Time rows from 05:00 to 22:30 in 30/60-min blocks.
    times = [
        "05:15", "05:30", "06:30", "07:15", "08:00", "13:00",
        "17:00", "17:30", "19:00", "19:30", "20:00", "21:30", "22:30",
    ]
    # Build per-day plan. Each entry: time -> (label, color)
    W = ("Work @ KPMG (08:00-17:00)", C_WORK)
    COMMUTE = ("Commute", None)
    WAKE = ("Wake + hydrate", C_SLEEP)
    SHOWER = ("Shower / breakfast", C_MEAL)
    LUNCH = ("Lunch break", C_MEAL)
    DINNER = ("Dinner (post-workout meal)", C_MEAL)
    BIZ = ("Website business (1-2 hr)", C_BIZ)
    WIND = ("Wind-down + sleep prep", C_SLEEP)

    def day_plan(am, pm, recovery=False, weekend=False):
        p = {}
        if recovery:
            p["05:15"] = ("Sleep in / natural wake", C_SLEEP)
            p["05:30"] = ("RECOVERY - mobility & stretch", C_REC)
            p["06:30"] = ("Light walk / sauna", C_REC)
        else:
            p["05:15"] = WAKE
            p["05:30"] = am
            p["06:30"] = SHOWER
        if not weekend:
            p["07:15"] = COMMUTE
            p["08:00"] = W
            p["13:00"] = LUNCH
            p["17:00"] = COMMUTE
        else:
            p["07:15"] = ("Free / errands", None)
            p["08:00"] = ("Free morning", None)
            p["13:00"] = LUNCH
            p["17:00"] = ("Free / family", None)
        p["17:30"] = pm
        p["19:00"] = ("Shower", None)
        p["19:30"] = DINNER
        p["20:00"] = BIZ
        p["21:30"] = WIND
        p["22:30"] = ("Sleep (7-8 hrs)", C_SLEEP)
        return p

    plans = {
        "Sunday":   day_plan(("Easy run ~5k (Zone 2)", C_RUN), ("GYM - Push (chest/shoulder/tri)", C_GYM)),
        "Monday":   day_plan(("GYM - Pull (back/biceps)", C_GYM), ("Muay Thai", C_MT)),
        "Tuesday":  day_plan(("Tempo / interval run", C_RUN), ("GYM - Legs", C_GYM)),
        "Wednesday": day_plan(None, None, recovery=True),
        "Thursday": day_plan(("Optional mobility", C_REC), ("Muay Thai", C_MT)),
        "Friday":   day_plan(("Long run (45-60 min)", C_RUN), ("GYM - Upper / weak points", C_GYM), weekend=True),
        "Saturday": day_plan(None, ("Groceries + meal prep", C_REC), recovery=True, weekend=True),
    }
    # Saturday PM tweak: replace recovery 17:30 with grocery already set; fine.

    style_title(ws, "WEEKLY SCHEDULE  -  Lean Bulk + KPMG  (Bahrain week: Sun-Thu work, Fri-Sat weekend)", len(DAYS) + 1)

    # header row
    hr = 2
    header_cell(ws, hr, 1, "Time")
    for j, d in enumerate(DAYS):
        header_cell(ws, hr, j + 2, d)

    for i, t in enumerate(times):
        r = hr + 1 + i
        cell(ws, r, 1, t, color=GREY, bold=True)
        for j, d in enumerate(DAYS):
            entry = plans[d].get(t)
            if entry:
                label, color = entry
                cell(ws, r, j + 2, label, color=color)
            else:
                cell(ws, r, j + 2, "")
        ws.row_dimensions[r].height = 30

    # legend
    leg_row = hr + 1 + len(times) + 1
    style_subtitle(ws, "Legend", len(DAYS) + 1, leg_row)
    legend = [("Work", C_WORK), ("Gym", C_GYM), ("Running", C_RUN), ("Muay Thai", C_MT),
              ("Business", C_BIZ), ("Recovery", C_REC), ("Meals", C_MEAL), ("Sleep/Wind-down", C_SLEEP)]
    for k, (name, col) in enumerate(legend):
        cell(ws, leg_row + 1, k + 1, name, color=col, bold=True)

    note_row = leg_row + 3
    style_subtitle(ws, "Notes", len(DAYS) + 1, note_row)
    notes = [
        "Volume per week: Gym 4 (Sun/Mon/Tue/Fri) | Run 3 (Sun/Tue/Fri) | Muay Thai 3 (Mon/Thu + flexible) | Full recovery 2 (Wed/Sat).",
        "Mornings before work are LIGHT/easy - protect 7-8 hrs sleep; sleep drives the muscle gain.",
        "Want a 3rd hard Muay Thai? Add it Wed evening (trades the 2nd full rest day).",
        "If energy dips during KPMG ramp-up, drop the Tuesday AM run first.",
    ]
    for k, n in enumerate(notes):
        ws.merge_cells(start_row=note_row + 1 + k, start_column=1, end_row=note_row + 1 + k, end_column=len(DAYS) + 1)
        c = ws.cell(row=note_row + 1 + k, column=1, value="- " + n)
        c.alignment = LEFT
        c.font = Font(size=9, italic=True)

    ws.column_dimensions["A"].width = 8
    for j in range(len(DAYS)):
        ws.column_dimensions[get_column_letter(j + 2)].width = 20
    ws.freeze_panes = "B3"


# =====================================================================
# Sheet 2 — Training Detail
# =====================================================================
def sheet_training(wb):
    ws = wb.create_sheet("Training Detail")
    ncols = 4
    style_title(ws, "TRAINING DETAIL  -  Build Muscle / Strength", ncols)

    r = 2

    def block(title, headers, rows, head_color=LIGHTHEAD):
        nonlocal r
        style_subtitle(ws, title, ncols, r); r += 1
        for j, h in enumerate(headers):
            header_cell(ws, r, j + 1, h)
        r += 1
        for row in rows:
            for j, v in enumerate(row):
                cell(ws, r, j + 1, v, align=LEFT if j == 0 else CENTER)
            r += 1
        r += 1  # spacer

    block("GYM A - PUSH (Sunday PM)  |  chest, shoulders, triceps",
          ["Exercise", "Sets", "Reps", "Notes"],
          [["Barbell / DB bench press", "4", "6-8", "Main lift - add weight when you hit top reps"],
           ["Incline DB press", "3", "8-10", ""],
           ["Seated shoulder press", "3", "8-10", ""],
           ["Lateral raises", "3", "12-15", "Slow, controlled"],
           ["Cable / overhead triceps ext.", "3", "10-12", ""],
           ["Triceps pushdown", "2", "12-15", "Finisher"]])

    block("GYM B - PULL (Monday AM)  |  back, biceps, rear delts",
          ["Exercise", "Sets", "Reps", "Notes"],
          [["Deadlift OR rack pull", "3", "5", "Skip if Tue legs feels heavy"],
           ["Pull-ups / lat pulldown", "4", "6-10", ""],
           ["Barbell / seated row", "3", "8-10", ""],
           ["Face pulls", "3", "15", "Shoulder health"],
           ["Barbell / DB curls", "3", "8-12", ""],
           ["Hammer curls", "2", "12", ""]])

    block("GYM C - LEGS (Tuesday PM)",
          ["Exercise", "Sets", "Reps", "Notes"],
          [["Back squat", "4", "6-8", "Main lift"],
           ["Romanian deadlift", "3", "8-10", "Hamstrings/glutes"],
           ["Leg press", "3", "10-12", ""],
           ["Leg curl", "3", "12", ""],
           ["Standing calf raise", "4", "12-15", ""]])

    block("GYM D - UPPER / WEAK POINTS (Friday PM)",
          ["Exercise", "Sets", "Reps", "Notes"],
          [["Incline bench / OHP", "4", "6-8", "Whatever lagged this week"],
           ["Weighted pull-up / row", "4", "8-10", ""],
           ["Lateral raises", "4", "15", "Shoulder width"],
           ["Curls + triceps superset", "3", "12", "Arm focus"],
           ["Ab circuit", "3", "-", "Hanging leg raise + plank"]])

    block("RUNNING PLAN (3x / week)",
          ["Day", "Type", "Target", "Notes"],
          [["Sunday AM", "Easy / Zone 2", "~5 km, conversational", "Recovery pace, nose-breathing"],
           ["Tuesday AM", "Tempo / intervals", "20-30 min hard", "e.g. 6x400m or 4x3min"],
           ["Friday AM", "Long run", "45-60 min easy", "Builds the aerobic base"]])

    block("MUAY THAI (2-3x / week)",
          ["Day", "Focus", "Notes"],
          [["Monday PM", "Technique + pads", "Form over intensity"],
           ["Thursday PM", "Sparring / clinch / bag", "Main session"],
           ["Wed PM (optional)", "Bag / drills", "Only if recovered"]])

    block("PROGRESSION RULES",
          ["Principle", "How"],
          [["Progressive overload", "Add small weight or 1 rep each week on main lifts"],
           ["Double progression", "Hit top of rep range on all sets -> increase load"],
           ["Deload", "Every 5-6 weeks: cut volume ~40% for one week"],
           ["Track everything", "Log weights weekly so you can see progress"]])

    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 12
    ws.column_dimensions["D"].width = 40


# =====================================================================
# Sheet 3 — Nutrition
# =====================================================================
def sheet_nutrition(wb):
    ws = wb.create_sheet("Nutrition")
    ncols = 5
    style_title(ws, "NUTRITION  -  Lean Bulk  (74 kg, 178 cm)", ncols)

    r = 2
    style_subtitle(ws, "Daily Targets", ncols, r); r += 1
    targets = [
        ["Metric", "Target", "", "", ""],
        ["Maintenance (TDEE)", "~2,750-2,800 kcal", "", "", ""],
        ["Daily intake (lean bulk)", "~3,000 kcal  (+250 surplus)", "", "", ""],
        ["Protein", "~160 g  (2.0 g/kg)  = 640 kcal", "", "", ""],
        ["Fat", "~75 g  = 675 kcal", "", "", ""],
        ["Carbs", "~410 g  = 1,640 kcal", "", "", ""],
        ["Water", "3-4 L / day", "", "", ""],
        ["Target gain", "+0.25-0.4 kg / week", "", "", ""],
    ]
    for i, row in enumerate(targets):
        for j, v in enumerate(row):
            if i == 0:
                header_cell(ws, r, j + 1, v)
            else:
                cell(ws, r, j + 1, v, color=(GREY if i % 2 else None), align=LEFT, bold=(j == 0))
        r += 1
    r += 1

    style_subtitle(ws, "Daily Meal Template  (~3,000 kcal / 160 g protein)", ncols, r); r += 1
    meal_head = ["Meal", "Time", "Foods (built on your staples)", "Protein (g)", "kcal"]
    for j, h in enumerate(meal_head):
        header_cell(ws, r, j + 1, h)
    r += 1
    meals = [
        ["Breakfast", "07:00", "Oats 80g + milk + 3 eggs + banana", "30", "650"],
        ["Pre-workout snack", "16:30", "Greek yogurt + honey + handful nuts", "20", "350"],
        ["Post-workout / lunch", "19:30", "Fish or chicken 200g + rice 150g(dry) + veg", "50", "800"],
        ["Afternoon / 2nd lunch", "13:00", "Chicken/tuna + rice + olive oil + salad", "40", "700"],
        ["Evening", "21:30", "Greek yogurt or milk + peanut butter", "20", "450"],
        ["TOTAL", "", "", "160", "~2,950"],
    ]
    for i, row in enumerate(meals):
        last = (i == len(meals) - 1)
        for j, v in enumerate(row):
            cell(ws, r, j + 1, v, color=(C_GYM if last else (GREY if i % 2 else None)),
                 align=LEFT if j in (0, 2) else CENTER, bold=last)
        r += 1
    r += 1

    style_subtitle(ws, "Rules of Thumb", ncols, r); r += 1
    rules = [
        "Protein every meal (~30-40 g) - this is the priority for muscle.",
        "Carbs higher on Tuesday (legs) and Friday - fuel the hard sessions.",
        "Post-workout meal: get protein + carbs within ~1-2 hrs.",
        "Lean bulk = SLOW. If you gain >0.5 kg/week for 2 weeks, cut 150 kcal.",
        "Weigh yourself same time each morning (Sat) - track the trend, not daily noise.",
        "Whole foods first. Sleep + protein + progressive overload = 90% of results.",
    ]
    for n in rules:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncols)
        c = ws.cell(row=r, column=1, value="- " + n)
        c.alignment = LEFT
        c.font = Font(size=10)
        r += 1

    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 10
    ws.column_dimensions["C"].width = 45
    ws.column_dimensions["D"].width = 12
    ws.column_dimensions["E"].width = 10


# =====================================================================
# Sheet 4 — Grocery & Budget
# =====================================================================
def sheet_grocery(wb):
    ws = wb.create_sheet("Grocery & Budget")
    ncols = 5
    style_title(ws, "WEEKLY GROCERY & BUDGET  (Cap: 10 BD / week top-up)", ncols)

    r = 2
    style_subtitle(ws, "Weekly Top-Up List  (staples like eggs/rice/fish assumed at home)", ncols, r); r += 1
    head = ["Item", "Qty", "Est. Price (BD)", "Have at home?", "Notes"]
    for j, h in enumerate(head):
        header_cell(ws, r, j + 1, h)
    header_row = r
    r += 1

    # (item, qty, price, have, note)  -- price 0 if already have
    items = [
        ["Chicken breast", "1.5 kg", 2.000, "No", "Main protein"],
        ["Oats", "1 kg", 0.700, "Maybe", "Breakfast carbs"],
        ["Milk", "2-3 L", 0.800, "Maybe", "Protein + calories"],
        ["Greek yogurt", "1 kg", 1.200, "No", "Snack protein"],
        ["Bananas + fruit", "2 kg", 0.800, "No", "Pre/post workout carbs"],
        ["Eggs", "30", 0.000, "Yes", "Already at home"],
        ["Rice", "-", 0.000, "Yes", "Already at home"],
        ["Fish", "-", 0.000, "Yes", "Already at home"],
        ["Frozen mixed veg", "1 kg", 0.700, "No", "Micros + fibre"],
        ["Lentils / beans", "1 kg", 0.600, "Maybe", "Cheap protein + carbs"],
        ["Peanut butter", "1 jar", 1.200, "No", "Calorie-dense"],
        ["Olive oil", "small", 0.700, "Maybe", "Healthy fats"],
        ["Salad veg (tomato/cucumber)", "-", 0.500, "No", "Volume / micros"],
    ]
    first_data = r
    for i, (item, qty, price, have, note) in enumerate(items):
        cell(ws, r, 1, item, color=(GREY if i % 2 else None), align=LEFT, bold=True)
        cell(ws, r, 2, qty, color=(GREY if i % 2 else None))
        pc = cell(ws, r, 3, price, color=(GREY if i % 2 else None))
        pc.number_format = "0.000"
        cell(ws, r, 4, have, color=(GREY if i % 2 else None))
        cell(ws, r, 5, note, color=(GREY if i % 2 else None), align=LEFT)
        r += 1
    last_data = r - 1

    # total row with live formula
    cell(ws, r, 1, "TOTAL", color=C_RUN, bold=True, align=LEFT)
    cell(ws, r, 2, "", color=C_RUN)
    tot = ws.cell(row=r, column=3, value=f"=SUM(C{first_data}:C{last_data})")
    tot.number_format = "0.000"
    tot.font = Font(bold=True)
    tot.fill = fill(C_RUN)
    tot.border = BORDER
    tot.alignment = CENTER
    cell(ws, r, 4, "BD", color=C_RUN, bold=True)
    cell(ws, r, 5, "Must stay <= 10.000 BD", color=C_RUN, align=LEFT)
    total_row = r
    r += 1

    # budget status
    cell(ws, r, 1, "Budget", color=C_GYM, bold=True, align=LEFT)
    bc = ws.cell(row=r, column=3, value=10.000)
    bc.number_format = "0.000"; bc.fill = fill(C_GYM); bc.border = BORDER; bc.alignment = CENTER; bc.font = Font(bold=True)
    cell(ws, r, 4, "BD", color=C_GYM)
    r += 1
    cell(ws, r, 1, "Remaining", color=C_BIZ, bold=True, align=LEFT)
    rc = ws.cell(row=r, column=3, value=f"=C{r-1}-C{total_row}")
    rc.number_format = "0.000"; rc.fill = fill(C_BIZ); rc.border = BORDER; rc.alignment = CENTER; rc.font = Font(bold=True)
    cell(ws, r, 4, "BD", color=C_BIZ)
    r += 2

    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncols)
    c = ws.cell(row=r, column=1,
                value="Tip: edit the 'Have at home?' column and zero-out prices for items you already have to free up budget. "
                      "Prices are estimates for Bahrain - adjust to your local store.")
    c.alignment = LEFT
    c.font = Font(size=9, italic=True)

    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 10
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 14
    ws.column_dimensions["E"].width = 30
    ws.freeze_panes = f"A{first_data}"


# =====================================================================
# Sheet 5 — Habits & Recovery Tracker
# =====================================================================
def sheet_habits(wb):
    ws = wb.create_sheet("Habits Tracker")
    ncols = len(DAYS) + 1
    style_title(ws, "DAILY HABITS & RECOVERY TRACKER  (tick each day)", ncols)

    r = 2
    header_cell(ws, r, 1, "Habit")
    for j, d in enumerate(DAYS):
        header_cell(ws, r, j + 2, d[:3])
    r += 1

    habits = [
        "Sleep 7-8 hrs",
        "3-4 L water",
        "Hit protein (160 g)",
        "Hit calories (~3000)",
        "10k steps / move",
        "Morning sunlight",
        "Stretch / mobility 10 min",
        "No screens 30 min before bed",
        "Workout done as planned",
        "1-2 hr website business",
    ]
    for i, h in enumerate(habits):
        cell(ws, r, 1, h, color=(GREY if i % 2 else None), align=LEFT, bold=True)
        for j in range(len(DAYS)):
            cell(ws, r, j + 2, "", color=(GREY if i % 2 else None))
        ws.row_dimensions[r].height = 22
        r += 1
    r += 1

    style_subtitle(ws, "Weekly Weigh-In Log  (same time each Saturday morning)", ncols, r); r += 1
    wl_head = ["Week", "Weight (kg)", "Change", "Waist (cm)", "Energy /10", "Notes"]
    for j, h in enumerate(wl_head):
        header_cell(ws, r, j + 1, h)
    r += 1
    cell(ws, r, 1, "Start", bold=True); cell(ws, r, 2, 74.0); ws.cell(row=r, column=2).number_format = "0.0"
    for j in range(2, 6):
        cell(ws, r, j + 1, "")
    r += 1
    for wk in range(1, 9):
        cell(ws, r, 1, f"Week {wk}", bold=True)
        for j in range(1, 6):
            cell(ws, r, j + 1, "")
        r += 1

    ws.column_dimensions["A"].width = 28
    for j in range(len(DAYS)):
        ws.column_dimensions[get_column_letter(j + 2)].width = 12
    ws.freeze_panes = "B3"


# =====================================================================
# Sheet 6 — 2-Month Overview
# =====================================================================
def sheet_overview(wb):
    ws = wb.create_sheet("2-Month Overview")
    ncols = 5
    style_title(ws, "2-MONTH OVERVIEW  -  KPMG Training Period (8 weeks)", ncols)

    r = 2
    head = ["Week", "KPMG Focus / Milestone", "Training Phase", "Bodyweight (kg)", "Weekly Review Notes"]
    for j, h in enumerate(head):
        header_cell(ws, r, j + 1, h)
    r += 1

    weeks = [
        ["Week 1", "Onboarding / settle in", "Base - learn the routine", "", ""],
        ["Week 2", "Build work rhythm", "Build - progressive overload", "", ""],
        ["Week 3", "", "Build", "", ""],
        ["Week 4", "1-month check-in", "Build", "", ""],
        ["Week 5", "", "Build", "", ""],
        ["Week 6", "", "Deload week (cut volume ~40%)", "", ""],
        ["Week 7", "", "Build / push", "", ""],
        ["Week 8", "End of training - review & approval", "Build / assess progress", "", ""],
    ]
    for i, row in enumerate(weeks):
        for j, v in enumerate(row):
            cell(ws, r, j + 1, v, color=(GREY if i % 2 else None),
                 align=LEFT if j in (1, 2, 4) else CENTER, bold=(j == 0))
        ws.row_dimensions[r].height = 26
        r += 1
    r += 1

    style_subtitle(ws, "Targets for the 2 months", ncols, r); r += 1
    goals = [
        "Bodyweight: 74 kg -> ~77-78 kg (lean gain, +0.25-0.4 kg/week).",
        "Strength: add weight on all 4 main lifts (bench, squat, deadlift/row, OHP).",
        "Consistency: hit the weekly plan 80%+ of the time - consistency beats perfection.",
        "KPMG: pass the training period and get approved to continue.",
        "Habits: lock in sleep, protein, and the daily business hour as automatic routines.",
    ]
    for g in goals:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncols)
        c = ws.cell(row=r, column=1, value="- " + g)
        c.alignment = LEFT
        c.font = Font(size=10)
        r += 1

    ws.column_dimensions["A"].width = 10
    ws.column_dimensions["B"].width = 32
    ws.column_dimensions["C"].width = 30
    ws.column_dimensions["D"].width = 16
    ws.column_dimensions["E"].width = 40


def main():
    wb = Workbook()
    sheet_weekly(wb)
    sheet_training(wb)
    sheet_nutrition(wb)
    sheet_grocery(wb)
    sheet_habits(wb)
    sheet_overview(wb)
    wb.save("KPMG_Schedule.xlsx")
    print("Saved KPMG_Schedule.xlsx")


if __name__ == "__main__":
    main()
