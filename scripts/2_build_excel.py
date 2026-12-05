"""
STEP 2: Build the Excel analysis workbook

  Part A (this script, openpyxl): data sheets, Summary, Notes, Quality report,
          sheet titles, formula columns next to each pivot, conditional formatting.
  Part B (tools/add_pivots.ps1, run automatically): opens the file in Excel and
          adds the real pivot tables. Needs Microsoft Excel on Windows.

Input:  output/respondents_clean.csv, output/journey_ratings.csv, output/data_quality_report.csv
Output: QC_CX_Benchmark_Analysis.xlsx
Run:    python 2_build_excel.py
"""

import os
import subprocess
import sys

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.data_source import NumDataSource, NumRef
from openpyxl.chart.error_bar import ErrorBars
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

OUT = sys.argv[1] if len(sys.argv) > 1 else "QC_CX_Benchmark_Analysis.xlsx"   # optional output path
PLATFORMS = ["Zepto", "Blinkit", "Swiggy Instamart", "Flipkart Minutes"]
TOUCHPOINTS = ["Delivery", "Product Availability", "Product Quality", "Pricing and Fees",
               "App Experience", "Order Accuracy", "Customer Support"]
WEIGHTS = {"Delivery": 0.25, "Product Availability": 0.20, "Order Accuracy": 0.15, "Customer Support": 0.15,
           "Product Quality": 0.10, "Pricing and Fees": 0.10, "App Experience": 0.05}   # from 0_adjust_dataset.py

# Styles
NAVY = "1F3864"
TITLE = Font(bold=True, size=14, color=NAVY)
BOLD = Font(bold=True)
HEAD_FILL = PatternFill("solid", fgColor="D9E1F2")
YELLOW = PatternFill("solid", fgColor="FFF2CC")
BLUE = PatternFill("solid", fgColor="DDEBF7")
GREY_FONT = Font(color="A6A6A6", italic=True)
RED_FILL, GREEN_FILL = PatternFill("solid", fgColor="F8CBAD"), PatternFill("solid", fgColor="C6EFCE")
AMBER_FILL, PALE_FILL = PatternFill("solid", fgColor="FFE699"), PatternFill("solid", fgColor="EDEDED")


def cf_fill(hex_color):
    """Fill for a conditional format. Excel reads bgColor here, not fgColor
    (using fgColor is why highlighting did not show in the old workbook)."""
    return PatternFill(bgColor=hex_color)
THIN = Border(*(Side(style="thin", color="BFBFBF"),) * 4)
WRAP = Alignment(wrap_text=True, vertical="top")

# ---------------------------------------------------------------------------
# Load and compute the headline numbers (used for the text lines and Summary)
# ---------------------------------------------------------------------------
resp = pd.read_csv("output/respondents_clean.csv", encoding="utf-8-sig")
jour = pd.read_csv("output/journey_ratings.csv", encoding="utf-8-sig")
quality = pd.read_csv("output/data_quality_report.csv", encoding="utf-8-sig")

resp["is_promoter"] = (resp.nps_category == "Promoter").astype(int)
resp["is_detractor"] = (resp.nps_category == "Detractor").astype(int)
seg_cols = ["platform", "nps_category", "city_tier", "age_group", "gender", "usage_band", "price_sensitivity"]
jour_x = jour.merge(resp[["respondent_id"] + seg_cols], on="respondent_id")   # pivot-ready copy


def nps_table(df):
    n = len(df)
    p, d = df.is_promoter.mean(), df.is_detractor.mean()
    return n, (p - d) * 100, 1.96 * np.sqrt((p + d - (p - d) ** 2) / n) * 100


nps = {p: nps_table(resp[resp.platform == p]) for p in PLATFORMS}
nps_all = nps_table(resp)
ratings = jour_x.pivot_table(index="touchpoint", columns="platform", values="rating", aggfunc="mean")
ratings["All"] = jour_x.groupby("touchpoint").rating.mean()
pd_avg = jour_x[jour_x.nps_category != "Passive"].pivot_table(
    index="touchpoint", columns="nps_category", values="rating", aggfunc="mean")
gap = (pd_avg.Promoter - pd_avg.Detractor).sort_values(ascending=False)
matters = gap >= gap.median()
complaints = jour_x.pivot_table(index="touchpoint", columns="nps_category", values="complaint_mentioned", aggfunc="sum")
complaints_pf = jour_x.pivot_table(index="touchpoint", columns="platform", values="complaint_mentioned", aggfunc="sum")
praise = jour_x.pivot_table(index="touchpoint", columns="nps_category", values="praise_mentioned", aggfunc="sum")


def label(platform, t):
    weak = ratings.loc[t, platform] < ratings.loc[t, "All"]
    return ("FIX FIRST" if weak else "PROTECT") if matters[t] else ("Fix later" if weak else "Maintain")


priority = {p: {t: label(p, t) for t in TOUCHPOINTS} for p in PLATFORMS}
fmt = lambda x: f"{x:+.0f}"
ranked = sorted(PLATFORMS, key=lambda p: -nps[p][1])
weakest = {p: min(TOUCHPOINTS, key=lambda t: ratings.loc[t, p] - ratings.loc[t, "All"]) for p in PLATFORMS}
strongest = {p: max(TOUCHPOINTS, key=lambda t: ratings.loc[t, p] - ratings.loc[t, "All"]) for p in PLATFORMS}
seg_nps = {c: resp.groupby(c).nps_points.agg(["size", "mean"]) for c in
           ["age_group", "gender", "city_tier", "occupation", "income_band", "price_sensitivity",
            "usage_band", "tenure_band", "primary_use_case"]}
top_det = complaints.Detractor.sort_values(ascending=False)
top_pas = complaints.Passive.sort_values(ascending=False)
top_pro = praise.Promoter.sort_values(ascending=False)

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
wb = Workbook()


def header_block(ws, title, result, meaning, width=12):
    ws["A1"] = title
    ws["A1"].font = TITLE
    for row, label_, text, fill in [(2, "Result", result, YELLOW), (3, "What it means", meaning, BLUE)]:
        ws.cell(row, 1, f"{label_}:  {text}")
        for c in range(1, width + 1):
            ws.cell(row, c).fill = fill
    ws.sheet_view.showGridLines = False


def head(cell):
    cell.font, cell.fill, cell.border = BOLD, HEAD_FILL, THIN


def widths(ws, mapping):
    for col, w in mapping.items():
        ws.column_dimensions[col].width = w


# Summary is created first (so it is the first tab) and filled at the end,
# because its charts point at the other sheets.
summary = wb.active
summary.title = "Summary"
lo, hi = ranked[-1], ranked[0]

# ---------------------------------------------------------------------------
# 1. NPS   pivot at A12 (6 filters above it), formulas in F:G
# ---------------------------------------------------------------------------
ws = wb.create_sheet("1. NPS")
header_block(ws, "Q1  How loyal are each platform's customers?",
             f"{hi} {fmt(nps[hi][1])}, {ranked[1]} {fmt(nps[ranked[1]][1])}, {ranked[2]} {fmt(nps[ranked[2]][1])}, "
             f"{lo} {fmt(nps[lo][1])}  (all platforms {fmt(nps_all[1])}).",
             f"Margins are ±{min(v[2] for v in nps.values()):.0f}-{max(v[2] for v in nps.values()):.0f} points, so only "
             f"{lo} is clearly behind. Use the filters to see NPS for any segment.")
# Pivot at A12: row 13 = headers (platform | Promoter | Passive | Detractor | All), rows 14-17, row 18 = All
STEP = Font(bold=True, color=NAVY)
ws["G11"] = "Step 2  Formulas on the pivot cells"
ws["G11"].font = STEP
for c, t in zip("GHIJK", ["% Promoters", "% Detractors", "NPS", "Margin (±)", "NPS range (95%)"]):
    ws[f"{c}13"] = t
    head(ws[f"{c}13"])
for r in range(14, 19):
    ws[f"G{r}"] = f"=B{r}/E{r}"
    ws[f"H{r}"] = f"=D{r}/E{r}"
    ws[f"I{r}"] = f"=(G{r}-H{r})*100"
    ws[f"J{r}"] = f"=1.96*SQRT((G{r}+H{r}-(G{r}-H{r})^2)/E{r})*100"
    ws[f"K{r}"] = f'=TEXT(I{r}-J{r},"+0;-0;0")&" to "&TEXT(I{r}+J{r},"+0;-0;0")'
    for c, f in zip("GHIJK", ["0%", "0%", "+0;-0;0", "0", "@"]):
        ws[f"{c}{r}"].number_format = f
        ws[f"{c}{r}"].border = THIN
ws.conditional_formatting.add("I14:I17", ColorScaleRule(start_type="min", start_color="F8696B",
                                                        mid_type="percentile", mid_value=50, mid_color="FFEB84",
                                                        end_type="max", end_color="63BE7B"))
ws["A20"] = ("Trace: Respondents nps_score > nps_category (formula) > pivot counts people per category > "
             "% Promoters = Promoter / All, % Detractors = Detractor / All > NPS = (% Promoters - % Detractors) x 100.")
ws["A20"].font = Font(italic=True, color="7F7F7F")
widths(ws, {"A": 20, "G": 12, "H": 12, "I": 8, "J": 11, "K": 16})

# ---------------------------------------------------------------------------
# 2. Segments   9 pivots in a 3 x 3 grid; grey = fewer than 30 people
# ---------------------------------------------------------------------------
ws = wb.create_sheet("2. Segments")
best_seg = seg_nps["usage_band"]
header_block(ws, "Q1  Does loyalty differ by customer profile?",
             f"Heavy users {fmt(best_seg.loc['Heavy (13+/month)', 'mean'])}, regular "
             f"{fmt(best_seg.loc['Regular (5-12/month)', 'mean'])}, light {fmt(best_seg.loc['Light (1-4/month)', 'mean'])}. "
             f"Other splits differ by less than their margin of error.",
             "NPS differs far more by order frequency than by who the customer is. This is an association, not proof that "
             "ordering more raises loyalty. Grey = fewer than 30 people; do not read these.", width=14)
# 9 pivots in a 3 x 3 grid are added by tools/add_pivots.ps1
for c in ["A", "F", "K"]:
    ws.column_dimensions[c].width = 26

# ---------------------------------------------------------------------------
# 3. Step Ratings   pivot at A9 (3 filters), data B11:E17
# ---------------------------------------------------------------------------
ws = wb.create_sheet("3. Step Ratings")
lows = "; ".join(f"{p} {weakest[p]} {ratings.loc[weakest[p], p]:.2f}" for p in PLATFORMS)
header_block(ws, "Q2  How does each platform rate on each touchpoint?  (average, 1-5)",
             f"Lowest step vs the 4-platform average: {lows}.",
             f"Each platform has one or two clear weak spots rather than being weak overall. "
             f"Set the nps_category filter to Detractor to see where unhappy customers score lowest.")
widths(ws, {"A": 22})

# ---------------------------------------------------------------------------
# 4. P-D Gap   pivot at A8 (platform filter), data rows 10-16, formulas E:H
# ---------------------------------------------------------------------------
ws = wb.create_sheet("4. P-D Gap")
header_block(ws, "Q2  Which touchpoints separate promoters from detractors most?  (promoter avg - detractor avg)",
             f"Biggest gaps: {gap.index[0]} {gap.iloc[0]:.2f}, {gap.index[1]} {gap.iloc[1]:.2f}, "
             f"{gap.index[2]} {gap.iloc[2]:.2f}. Smallest: {gap.index[-1]} {gap.iloc[-1]:.2f}.",
             "A big gap means the two groups rate that step very differently: an association, not proof of cause. "
             "Column H shows the weights used to simulate the scores (an input, not a validation).")
ws["A5"] = "Step 1  Pivot: average rating of promoters and of detractors"
ws["A5"].font = Font(bold=True, color=NAVY)
ws["E7"] = "Step 2  Gap = Promoter (B) - Detractor (C), then rank and importance"
ws["E7"].font = Font(bold=True, color=NAVY)
for c, t in zip("EFGH", ["P-D gap", "Rank", "Importance", "Simulation weight"]):
    head(ws[f"{c}9"])
    ws[f"{c}9"] = t
for r, t in enumerate(TOUCHPOINTS, 10):
    ws[f"E{r}"] = f"=B{r}-C{r}"
    ws[f"E{r}"].number_format = "0.00"
    ws[f"F{r}"] = f"=RANK(E{r},$E$10:$E$16)+COUNTIF($E$10:E{r},E{r})-1"   # ties get the next rank
    ws[f"G{r}"] = f'=IF(E{r}>=MEDIAN($E$10:$E$16),"Matters a lot","Matters less")'
    ws[f"H{r}"] = WEIGHTS[t]
    ws[f"H{r}"].number_format = "0%"
    ws[f"H{r}"].font = Font(color="7F7F7F")
    for c in "EFGH":
        ws[f"{c}{r}"].border = THIN
ws.conditional_formatting.add("E10:E16", DataBarRule(start_type="num", start_value=0, end_type="max",
                                                     color="5B9BD5", showValue=True))
ws.conditional_formatting.add("G10:G16", CellIsRule(operator="equal", formula=['"Matters a lot"'],
                                                    fill=cf_fill("BDD7EE"), font=BOLD))
ws["A18"] = "Matters a lot = gap at or above the median of the 7 gaps. Keep the platform filter on (All) for 6. Priority."
ws["A18"].font = Font(italic=True, color="7F7F7F")
ws["A19"] = ("Close call: Product Availability (1.026) is at the median, Product Quality (1.025) just below. "
             "Instamart's Availability priority is also supported by it being Instamart's top complaint (53).")
ws["A19"].font = Font(italic=True, color="C00000")
widths(ws, {"A": 22, "E": 10, "F": 7, "G": 15, "H": 17})

# ---------------------------------------------------------------------------
# 5. Themes   4 pivots: complaints/praise x NPS category/platform
# ---------------------------------------------------------------------------
ws = wb.create_sheet("5. Themes")
worst_pf = {p: complaints_pf[p].idxmax() for p in PLATFORMS}
header_block(ws, "Q2  What do customers complain about and praise?  (number of comments)",
             f"Detractors: {top_det.index[0]} ({int(top_det.iloc[0])}), {top_det.index[1]} ({int(top_det.iloc[1])}). "
             f"Passives: {top_pas.index[0]} ({int(top_pas.iloc[0])}). Promoters praise {top_pro.index[0]} most "
             f"({int(top_pro.iloc[0])}).",
             "Customer Support (106) and Fees (104) are the most frequent complaints. Fee complaints come mostly from passives; "
             "detractors mention order accuracy, delivery and support most.", width=14)
ws["A5"] = "Complaints"
ws["H5"] = "Complaints by platform"
ws["A19"] = "Praise"
ws["H19"] = "Praise by platform"
for c in ("A5", "H5", "A19", "H19"):
    ws[c].font = Font(bold=True, color=NAVY)
ws["A33"] = ("A comment can carry up to 2 themes, so counts add to more than the number of people. "
             "Each theme is one touchpoint; see Notes for the keyword rules.")
ws["A33"].font = Font(italic=True, color="7F7F7F")
widths(ws, {"A": 22, "H": 22})

# ---------------------------------------------------------------------------
# 6. Priority   pivot at A7, data rows 9-15 (F = all-platform average); grid H:M
# ---------------------------------------------------------------------------
ws = wb.create_sheet("6. Priority")
fix_text = "; ".join(f"{p}: {', '.join(t for t in TOUCHPOINTS if priority[p][t] == 'FIX FIRST') or 'none'}"
                     for p in PLATFORMS)
header_block(ws, "Q3  What should each platform fix first and protect?",
             f"Fix first - {fix_text}.",
             "Each label combines two tests: does the touchpoint separate promoters from detractors (Step 3), and is the platform behind "
             "the others on it (Step 2). The index below gives the rule for each label.", width=20)
# Step 1: pivot at A7 -> headers row 8 (touchpoint | 4 platforms | All platforms), data rows 9-15
# Step 2: H:L  gap to the all-platform average
# Step 3: N    importance, looked up from 4. P-D Gap
# Step 4: P:T  label
for cell, text in [("A6", "Step 1  Average rating (pivot)"),
                   ("H6", "Step 2  Rating - all-platform average  (Step 1 platform column - column F)"),
                   ("N6", "Step 3  Importance (4. P-D Gap col G)"),
                   ("P6", "Step 4  Label = Step 3 + Step 2  (rule in the index below)")]:
    ws[cell] = text
    ws[cell].font = STEP
for start in ("H", "P"):
    c0 = ws[f"{start}8"].column
    ws.cell(8, c0, "Touchpoint")
    head(ws.cell(8, c0))
    for i in range(4):
        ws.cell(8, c0 + 1 + i, f"={get_column_letter(2 + i)}8")
        head(ws.cell(8, c0 + 1 + i))
ws["N8"] = "Importance"
head(ws["N8"])
for r in range(9, 16):
    ws[f"H{r}"] = f"=A{r}"
    ws[f"P{r}"] = f"=A{r}"
    ws[f"N{r}"] = f"=INDEX('4. P-D Gap'!$G$10:$G$16,MATCH(A{r},'4. P-D Gap'!$A$10:$A$16,0))"
    for i in range(4):
        rating, gap_c, label_c = (get_column_letter(2 + i), get_column_letter(9 + i), get_column_letter(17 + i))
        ws[f"{gap_c}{r}"] = f"={rating}{r}-$F{r}"
        ws[f"{gap_c}{r}"].number_format = "+0.00;-0.00;0.00"
        ws[f"{label_c}{r}"] = (f'=IF($N{r}="Matters a lot",IF({gap_c}{r}<0,"FIX FIRST","PROTECT"),'
                               f'IF({gap_c}{r}<0,"Fix later","Maintain"))')
    for c in "HIJKLNPQRST":
        ws[f"{c}{r}"].border = THIN
        if c not in "HP":
            ws[f"{c}{r}"].alignment = Alignment(horizontal="center")
ws.conditional_formatting.add("I9:L15", ColorScaleRule(start_type="num", start_value=-0.6, start_color="F8696B",
                                                       mid_type="num", mid_value=0, mid_color="FFFFFF",
                                                       end_type="num", end_value=0.6, end_color="63BE7B"))
ws.conditional_formatting.add("N9:N15", CellIsRule(operator="equal", formula=['"Matters a lot"'],
                                                   fill=cf_fill("BDD7EE"), font=BOLD))
for text, fill, font in [("FIX FIRST", cf_fill("F8CBAD"), Font(bold=True, color="9C0006")),
                         ("PROTECT", cf_fill("C6EFCE"), Font(bold=True, color="006100")),
                         ("Fix later", cf_fill("FFE699"), None), ("Maintain", cf_fill("EDEDED"), None)]:
    ws.conditional_formatting.add("Q9:T15", CellIsRule(operator="equal", formula=[f'"{text}"'], fill=fill, font=font))

# Index: how each label is given
ws["A18"] = "Index: how each label is given"
ws["A18"].font = Font(bold=True, size=12, color=NAVY)
idx_head = ["Label", "Step 3  Importance", "Step 2  Gap to average", "Why", "What to do"]
idx = [
    ("FIX FIRST", "Matters a lot", "Below 0",
     "The touchpoint separates promoters from detractors, and this platform trails the others on it. "
     "First place to test improvements.", "Top priority for effort and budget."),
    ("PROTECT", "Matters a lot", "0 or above",
     "Promoters and detractors differ strongly here and this platform leads or matches the others. Worth holding.", "Keep current standard; monitor closely."),
    ("Fix later", "Matters less", "Below 0",
     "The platform trails here, but promoters and detractors differ less on this touchpoint than on the others.", "Address after FIX FIRST items, or if cheap."),
    ("Maintain", "Matters less", "0 or above",
     "The platform is at or above the others on a touchpoint with a smaller promoter-detractor difference.", "Hold the current level; do not over-invest."),
]
for i, h in enumerate(idx_head):
    head(ws.cell(19, 1 + i if i < 3 else (4 if i == 3 else 11), h))
fills = {"FIX FIRST": RED_FILL, "PROTECT": GREEN_FILL, "Fix later": AMBER_FILL, "Maintain": PALE_FILL}
for r, (lab, imp, pos, why, act) in enumerate(idx, 20):
    ws.cell(r, 1, lab).fill = fills[lab]
    ws.cell(r, 1).font = BOLD
    ws.cell(r, 2, imp)
    ws.cell(r, 3, pos)
    ws.cell(r, 4, why).alignment = WRAP
    ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=10)
    ws.cell(r, 11, act).alignment = WRAP
    ws.merge_cells(start_row=r, start_column=11, end_row=r, end_column=14)
    ws.row_dimensions[r].height = 32
    for c in range(1, 15):
        ws.cell(r, c).border = THIN
        if c < 4:
            ws.cell(r, c).alignment = Alignment(vertical="top")
ws.merge_cells("D19:J19")
ws.merge_cells("K19:N19")
defs = [
    ("Matters a lot", "P-D gap at or above the median of the 7 gaps (4. P-D Gap, column G). Otherwise Matters less."),
    ("Gap to average", "Platform's average rating minus the all-platform average for the same touchpoint (Step 2). "
                       "Below 0 = behind the other platforms."),
]
for r, (k, v) in enumerate(defs, 25):
    ws.cell(r, 1, k).font = BOLD
    ws.cell(r, 2, v)
widths(ws, {"A": 22, "B": 11, "C": 11, "D": 13, "E": 13, "F": 13, "G": 3, "H": 22, "I": 9, "J": 9,
            "K": 10, "L": 10, "M": 3, "N": 14, "O": 3, "P": 22, "Q": 11, "R": 11, "S": 11, "T": 11})

# ---------------------------------------------------------------------------
# Notes
# ---------------------------------------------------------------------------
ws = wb.create_sheet("Notes")
ws.sheet_view.showGridLines = False
ws["A1"] = "Notes: method, formulas and assumptions"
ws["A1"].font = TITLE
notes = [
    ("DATA", None),
    ("Source", "quick_commerce_nps_600_dataset.xlsx: 600 synthetic respondents, 150 per platform, with profile, usage, NPS, 7 touchpoint ratings and a comment."),
    ("Adjustment", "0_adjust_dataset.py keeps every profile and re-simulates ratings, NPS and comments from the assumptions below, so the results follow from these stated assumptions, not from real customers."),
    ("Limitation", "Simulated, not real customers. This demonstrates the analysis method only; the results say nothing about the real platforms. Equal 150 per platform is a design choice, not market share."),
    ("ASSUMPTIONS (hidden truth)", None),
    ("Platform strengths", "Zepto Delivery 4.4, Support 3.2 | Blinkit Availability 4.4, Pricing 3.2 | Instamart Pricing 4.3, Availability 3.3 | Flipkart Minutes Pricing 4.3, Delivery 3.2, Order Accuracy 3.4 | everything else 3.9"),
    ("NPS weights", "Delivery 25%, Availability 20%, Order Accuracy 15%, Support 15%, Quality 10%, Pricing 10%, App 5%"),
    ("NPS score", "2.5 x weighted average rating - 1.5 + noise (SD 1), kept within 0-10"),
    ("Segments", "Tier 2 delivery -0.4; high price sensitivity pricing -0.4; heavy users +0.3 and light users -0.3 on every rating"),
    ("Comments", "Use-case sentence + one sentence on each of the 2 lowest-rated touchpoints (promoters: 2 highest) + a verdict. Sentences come from the original dataset; tone follows the rating (4-5 praise, 3 'ok, but', 1-2 negative)."),
    ("CLEANING (1_clean_and_classify.py)", None),
    ("Steps", "Drop duplicate IDs (keep first) > validate NPS 0-10 and ratings 1-5 > recompute NPS category > standardise categories (unknown values become 'Unknown') > income bands to ASCII (25k-50k) > tidy comment text > blank comment becomes '[No comment given]'."),
    ("Outputs", "respondents_clean.csv (1 row per person) and journey_ratings.csv (1 row per person per touchpoint, joins on respondent_id). Built for SQL; the Journey sheet here adds platform and profile columns so pivots can filter."),
    ("THEMES AND SENTIMENT", None),
    ("Themes", "7 themes = the 7 touchpoints, so comments line up with ratings. Each sentence gets the first theme whose keyword it contains, checked in this order: Support > Order Accuracy > Quality > Availability > Pricing > Delivery > App."),
    ("Overlaps", "Fees or charges at checkout = Pricing. Rider, ETA, handoff = Delivery. Tracking screen = App. Missing item later refunded = Order Accuracy; chasing support about it = Support. Platform names and the use-case phrase are masked first."),
    ("Tone", "Complaint if the sentence has but / although / though / except or a negative cue (late, wrong, not, too...). Praise if it has a positive cue. A negative cue after 'no' or 'without' does not count ('no damaged packets')."),
    ("Sentiment", "Praise sentences - complaint sentences: above 0 Positive, below 0 Negative, 0 Mixed."),
    ("Validation", "Complaint themes match a 1-3 rating and praise themes a 4-5 rating in 100% of cases; sentiment matches NPS category for all promoters and detractors. This is perfect only because comments come from a fixed sentence bank. Real comments will need a manual check of a sample."),
    ("FORMULAS", None),
    ("NPS", "% promoters (9-10) - % detractors (0-6). 1. NPS counts each category in a pivot, then divides by the total."),
    ("Segment NPS", "2. Segments uses the average of nps_points (+100 promoter, 0 passive, -100 detractor), which equals % promoters - % detractors."),
    ("Margin of error", "1.96 x SQRT((P + D - (P - D)^2) / n) x 100, with P and D as shares. About ±12-13 at n = 150."),
    ("Clear difference", "Two platforms differ clearly when their NPS gap > 1.96 x SQRT(SE1^2 + SE2^2), where SE = margin / 1.96. About 18 points here."),
    ("P-D gap", "Average rating from promoters - average rating from detractors, per touchpoint. Passives excluded."),
    ("Matters a lot", "P-D gap >= median of the 7 gaps."),
    ("Weak / strong", "Platform rating below / at or above the all-platform average for that touchpoint."),
    ("Priority", "Matters a lot + weak = FIX FIRST; matters a lot + strong = PROTECT; matters less + weak = Fix later; matters less + strong = Maintain."),
    ("Small groups", "Segments with fewer than 30 people are greyed out on 2. Segments."),
    ("TRACE (bottom-up)", None),
    ("Header colours", "Data sheets: blue header = survey answer or Python output; green header = Excel formula on that row."),
    ("Respondents", "nps_category from nps_score; nps_points, is_promoter, is_detractor from nps_category; usage_band from orders_per_month; tenure_band from tenure_months; complaint/praise counts from the theme text."),
    ("Journey", "resp_row = MATCH(respondent_id) in Respondents. platform, nps_category and profile columns = INDEX(Respondents, resp_row). complaint_mentioned = 1 if this touchpoint appears in that respondent's complaint_themes (same for praise)."),
    ("Analysis sheets", "Step 1 is always a pivot on Respondents or Journey. Step 2+ are formulas on the pivot cells, labelled on each sheet. 6. Priority reads importance from 4. P-D Gap; Summary reads 1. NPS and 6. Priority."),
    ("Python only", "Themes, sentiment and text cleaning come from 1_clean_and_classify.py (keyword rules above); they arrive as values."),
    ("PIVOTS", None),
    ("Refresh", "Data > Refresh All after changing the Respondents or Journey sheet. Formula columns next to pivots use fixed cells; keep the row fields as they are."),
]
r = 3
for k, v in notes:
    if v is None:
        r += 1
        ws.cell(r, 1, k).font = Font(bold=True, color=NAVY)
    else:
        ws.cell(r, 1, k).font = BOLD
        ws.cell(r, 2, v).alignment = WRAP
        ws.cell(r, 1).alignment = WRAP
        ws.row_dimensions[r].height = 15 * max(1, -(-len(v) // 110))
    r += 1
widths(ws, {"A": 26, "B": 120})

# ---------------------------------------------------------------------------
# Quality report
# ---------------------------------------------------------------------------
ws = wb.create_sheet("Data Checks")
ws.sheet_view.showGridLines = False
ws["A1"] = "Data quality report"
ws["A1"].font = TITLE
for i, c in enumerate(["Check", "Result", "Note"], 1):
    head(ws.cell(3, i, c))
for r, row in enumerate(quality.itertuples(index=False), 4):
    for i, v in enumerate(row, 1):
        ws.cell(r, i, "" if pd.isna(v) else v).border = THIN
widths(ws, {"A": 44, "B": 18, "C": 60})

# ---------------------------------------------------------------------------
# Data sheets (Excel tables = pivot sources)
# ---------------------------------------------------------------------------


CALC_HEAD = PatternFill("solid", fgColor="C6E0B4")    # green header = Excel formula column


def data_sheet(name, df, table, formulas):
    """Write df; columns named in `formulas` are written as Excel formulas instead of values.
    A template uses {column_name} for that column's letter and {r} for the row number."""
    ws = wb.create_sheet(name)
    cols = list(df.columns)
    letter = {c: get_column_letter(i) for i, c in enumerate(cols, 1)}
    ws.append(cols)
    for r, row in enumerate(df.itertuples(index=False), 2):
        values = []
        for c, v in zip(cols, row):
            if c in formulas:
                values.append(formulas[c].format(r=r, **letter))
            else:
                values.append(None if pd.isna(v) else v)
        ws.append(values)
    ref = f"A1:{get_column_letter(len(cols))}{len(df) + 1}"
    t = Table(displayName=table, ref=ref)
    t.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
    ws.add_table(t)
    ws.freeze_panes = "B2"
    for i, c in enumerate(cols, 1):
        ws.column_dimensions[get_column_letter(i)].width = min(45, max(10, len(c) + 2))
        if c in formulas:
            ws.cell(1, i).fill = CALC_HEAD
    return letter


# Respondents: survey answers are values; everything derived from them is a formula
RESP_FORMULAS = {
    "nps_category": '=IF({nps_score}{r}>=9,"Promoter",IF({nps_score}{r}>=7,"Passive","Detractor"))',
    "nps_points":   '=IF({nps_category}{r}="Promoter",100,IF({nps_category}{r}="Detractor",-100,0))',
    "is_promoter":  '=IF({nps_category}{r}="Promoter",1,0)',
    "is_detractor": '=IF({nps_category}{r}="Detractor",1,0)',
    "usage_band":   '=IF({orders_per_month}{r}<=4,"Light (1-4/month)",IF({orders_per_month}{r}<=12,"Regular (5-12/month)","Heavy (13+/month)"))',
    "tenure_band":  '=IF({tenure_months}{r}<12,"Under 1 year",IF({tenure_months}{r}<36,"1-3 years","3+ years"))',
    "complaint_count": '=IF({complaint_themes}{r}="",0,LEN({complaint_themes}{r})-LEN(SUBSTITUTE({complaint_themes}{r},";",""))+1)',
    "praise_count": '=IF({praise_themes}{r}="",0,LEN({praise_themes}{r})-LEN(SUBSTITUTE({praise_themes}{r},";",""))+1)',
}
R = data_sheet("Respondents", resp, "tblResp", RESP_FORMULAS)
N_RESP = len(resp) + 1


def resp_col(c):
    return f"Respondents!${R[c]}$2:${R[c]}${N_RESP}"


# Journey: rating is the survey answer; the respondent's details are looked up by resp_row
jour_x = jour_x[["respondent_id", "touchpoint_id", "touchpoint", "rating"]].assign(resp_row=0).join(
    jour_x[["complaint_mentioned", "praise_mentioned"] + seg_cols])
JOUR_FORMULAS = {
    "resp_row": f"=MATCH({{respondent_id}}{{r}},{resp_col('respondent_id')},0)",
    "complaint_mentioned": f"=IF(ISNUMBER(SEARCH({{touchpoint}}{{r}},INDEX({resp_col('complaint_themes')},{{resp_row}}{{r}}))),1,0)",
    "praise_mentioned": f"=IF(ISNUMBER(SEARCH({{touchpoint}}{{r}},INDEX({resp_col('praise_themes')},{{resp_row}}{{r}}))),1,0)",
    **{c: f"=INDEX({resp_col(c)},{{resp_row}}{{r}})" for c in seg_cols},
}
data_sheet("Journey", jour_x, "tblJourney", JOUR_FORMULAS)

# ---------------------------------------------------------------------------
# Summary: one box per research question - question, answer, then charts.
# Every number and chart reads from the analysis sheets.
# ---------------------------------------------------------------------------
ws = summary
ws.sheet_view.showGridLines = False
LAST = 14                                   # boxes span columns A:N
WHITE_BOLD = Font(bold=True, color="FFFFFF", size=12)
NAVY_FILL = PatternFill("solid", fgColor=NAVY)
GREY_NOTE = Font(italic=True, color="7F7F7F", size=9)
MED = Side(style="medium", color=NAVY)


def box(top, bottom, left=1, right=LAST):
    """Draw an outline around a block of cells."""
    for r in range(top, bottom + 1):
        for c in range(left, right + 1):
            cell = ws.cell(r, c)
            b = cell.border
            cell.border = Border(left=MED if c == left else b.left, right=MED if c == right else b.right,
                                 top=MED if r == top else b.top, bottom=MED if r == bottom else b.bottom)


def question(row, text, answer, left=1, right=LAST):
    ws.cell(row, left, text).font = WHITE_BOLD
    for c in range(left, right + 1):
        ws.cell(row, c).fill = NAVY_FILL
    ws.cell(row + 1, left, f"Answer:  {answer}").alignment = Alignment(wrap_text=True, vertical="center")
    ws.merge_cells(start_row=row + 1, start_column=left, end_row=row + 1, end_column=right)
    ws.cell(row + 1, left).fill = YELLOW
    ws.row_dimensions[row + 1].height = 32


def bar_chart(title, kind, data, cats, width, height, colours, y_title=None, reverse=False):
    ch = BarChart()
    ch.type, ch.title, ch.style = kind, title, 10
    ch.add_data(data, titles_from_data=True)
    ch.set_categories(cats)
    ch.width, ch.height = width, height
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    ch.y_axis.majorGridlines = None
    if y_title:
        ch.y_axis.title = y_title
    if reverse:
        ch.x_axis.scaling.orientation = "maxMin"     # largest bar on top
    for s, colour in zip(ch.series, colours):
        s.graphicalProperties.solidFill = colour
        s.graphicalProperties.line.solidFill = colour
    ch.dataLabels = DataLabelList()
    ch.dataLabels.showVal = True
    for flag in ("showSerName", "showCatName", "showLegendKey", "showPercent"):
        setattr(ch.dataLabels, flag, False)
    ch.dataLabels.position = "outEnd"
    ch.title.overlay = False             # keep the title off the axis
    ch.x_axis.tickLblPos = "low"         # category names stay below negative bars
    for s in ch.series:
        s.invertIfNegative = False
    if len(ch.series) == 1:
        ch.legend = None
    else:
        ch.legend.position = "b"
    return ch


nps_ws, seg_ws, gap_ws, theme_ws = wb["1. NPS"], wb["2. Segments"], wb["4. P-D Gap"], wb["5. Themes"]
ws["A1"] = "Quick Commerce CX Benchmark: Zepto, Blinkit, Swiggy Instamart, Flipkart Minutes"
ws["A1"].font = TITLE
ws["A2"] = "Simulated survey, 600 respondents (150 per platform). Not real customer data; see Notes."
ws["A2"].font = Font(italic=True, color="7F7F7F")
lo, hi = ranked[-1], ranked[0]
usage = seg_nps["usage_band"]["mean"]

# ---- Q1 ---------------------------------------------------------------------
question(4, "Q1   How loyal are each platform's customers?",
         f"{hi} ({fmt(nps[hi][1])}) and {ranked[1]} ({fmt(nps[ranked[1]][1])}) lead; {lo} is clearly behind at "
         f"{fmt(nps[lo][1])}. NPS differs most by order frequency: heavy users "
         f"{fmt(usage['Heavy (13+/month)'])}, light users {fmt(usage['Light (1-4/month)'])}.")
for i, c in enumerate(["Platform", "NPS", "Margin (±)", "% Promoters", "% Detractors"], 1):
    head(ws.cell(7, i, c))
for r, p in enumerate(ranked, 8):
    m = f"MATCH($A{r},'1. NPS'!$A$14:$A$17,0)"
    ws.cell(r, 1, p).border = THIN
    for col, src, f in [(2, "I", "+0;-0;0"), (3, "J", "0"), (4, "G", "0%"), (5, "H", "0%")]:
        c = ws.cell(r, col, f"=INDEX('1. NPS'!${src}$14:${src}$17,{m})")
        c.number_format, c.border = f, THIN
ws.cell(12, 1, "All platforms").font = BOLD
for col, src, f in [(2, "I", "+0;-0;0"), (3, "J", "0"), (4, "G", "0%"), (5, "H", "0%")]:
    ws.cell(12, col, f"='1. NPS'!{src}18").number_format = f

nps_chart = bar_chart("NPS by platform", "col", Reference(ws, min_col=2, min_row=7, max_row=11),
                      Reference(ws, min_col=1, min_row=8, max_row=11), 15, 7.5, ["5B9BD5"], "NPS")
err = NumDataSource(numRef=NumRef(f="Summary!$C$8:$C$11"))
nps_chart.series[0].errBars = ErrorBars(errDir="y", errBarType="both", errValType="cust", plus=err, minus=err)
ws.add_chart(nps_chart, "A14")
usage_chart = bar_chart("NPS by order frequency", "col", Reference(seg_ws, min_col=3, min_row=36, max_row=39),
                        Reference(seg_ws, min_col=1, min_row=37, max_row=39), 12, 7.5, ["70AD47"], "NPS")
ws.add_chart(usage_chart, "H14")
ws["A30"] = "Whiskers = 95% margin of error. Overlapping whiskers = no clear difference."
ws["A30"].font = GREY_NOTE
box(4, 30)

# ---- Q2 ---------------------------------------------------------------------
question(32, "Q2   What do promoters like and detractors dislike?",
         f"{gap.index[0]}, {gap.index[1]} and {gap.index[2]} split promoters from detractors most. Detractors "
         f"complain about failed orders; fees are the top complaint of passives but split the groups least.")
# sorted copy of the P-D gaps for the chart (grey helper cells, columns P:Q)
ws["P35"], ws["Q35"] = "Touchpoint", "P-D gap"
for n, r in enumerate(range(36, 43), 1):
    m = f"MATCH({n},'4. P-D Gap'!$F$10:$F$16,0)"
    ws[f"P{r}"] = f"=INDEX('4. P-D Gap'!$A$10:$A$16,{m})"
    ws[f"Q{r}"] = f"=INDEX('4. P-D Gap'!$E$10:$E$16,{m})"
    ws[f"Q{r}"].number_format = "0.00"
for row in ws["P35:Q42"]:
    for c in row:
        c.font = Font(color="A6A6A6", size=9)
ws["P34"] = "Chart data (sorted from 4. P-D Gap)"
ws["P34"].font = GREY_NOTE
gap_chart = bar_chart("P-D gap: promoter avg - detractor avg", "bar",
                      Reference(ws, min_col=17, min_row=35, max_row=42),
                      Reference(ws, min_col=16, min_row=36, max_row=42), 15, 8, ["1F3864"], reverse=True)
ws.add_chart(gap_chart, "A35")
complaint_chart = bar_chart("Complaints by touchpoint", "bar",
                            Reference(theme_ws, min_col=2, max_col=3, min_row=9, max_row=16),
                            Reference(theme_ws, min_col=1, min_row=10, max_row=16), 12, 8,
                            ["C00000", "F4B183"], reverse=True)
ws.add_chart(complaint_chart, "H35")
ws["A52"] = "Bigger P-D gap = bigger difference between promoters and detractors. Complaint counts are comments, from 5. Themes."
ws["A52"].font = GREY_NOTE
box(32, 52)

# ---- Q3 ---------------------------------------------------------------------
fix_answer = "; ".join(f"{p} {', '.join(t for t in TOUCHPOINTS if priority[p][t] == 'FIX FIRST') or 'nothing (protect its lead)'}"
                       for p in PLATFORMS)
question(54, "Q3   What should each platform fix first and protect?", f"Fix first: {fix_answer}.")
head(ws.cell(57, 1, "Touchpoint"))
for i in range(4):
    head(ws.cell(57, 2 + i, f"='6. Priority'!{get_column_letter(17 + i)}8"))
for r in range(58, 65):
    ws.cell(r, 1, f"='6. Priority'!P{r - 49}").border = THIN
    for i in range(4):
        c = ws.cell(r, 2 + i, f"='6. Priority'!{get_column_letter(17 + i)}{r - 49}")
        c.border, c.alignment = THIN, Alignment(horizontal="center")
for text, fill, font in [("FIX FIRST", cf_fill("F8CBAD"), Font(bold=True, color="9C0006")),
                         ("PROTECT", cf_fill("C6EFCE"), Font(bold=True, color="006100")),
                         ("Fix later", cf_fill("FFE699"), None), ("Maintain", cf_fill("EDEDED"), None)]:
    ws.conditional_formatting.add("B58:E64", CellIsRule(operator="equal", formula=[f'"{text}"'], fill=fill, font=font))
ws["A65"] = "Labels from 6. Priority (rules in its index)."
ws["A65"].font = GREY_NOTE

GAPS, LABELS, NAMES = "'6. Priority'!$I$9:$L$15", "'6. Priority'!$Q$9:$T$15", "'6. Priority'!$H$9:$H$15"
for c, t in zip([7, 8, 10, 12], ["Platform", "Strongest step", "Fix first", "Protect"]):
    head(ws.cell(57, c, t))
ws.merge_cells("H57:I57")
ws.merge_cells("J57:K57")
ws.merge_cells("L57:N57")
for r, p in enumerate(PLATFORMS, 58):
    k = f"MATCH($G{r},'6. Priority'!$I$8:$L$8,0)"
    gcol = f"INDEX({GAPS},0,{k})"
    ws.cell(r, 7, p).font = BOLD
    ws.cell(r, 8, f"=INDEX({NAMES},MATCH(MAX({gcol}),{gcol},0))")
    for col, lab in ((10, "FIX FIRST"), (12, "PROTECT")):
        ref = f"{get_column_letter(col)}{r}"
        ws[ref] = ArrayFormula(ref, f'=IF(COUNTIF(INDEX({LABELS},0,{k}),"{lab}")=0,"None",'
                                    f'_xlfn.TEXTJOIN(", ",TRUE,IF(INDEX({LABELS},0,{k})="{lab}",{NAMES},"")))')
    ws.merge_cells(start_row=r, start_column=8, end_row=r, end_column=9)
    ws.merge_cells(start_row=r, start_column=10, end_row=r, end_column=11)
    ws.merge_cells(start_row=r, start_column=12, end_row=r, end_column=14)
    ws.row_dimensions[r].height = 30
    for c in range(7, 15):
        ws.cell(r, c).border = THIN
        ws.cell(r, c).alignment = Alignment(wrap_text=True, vertical="center")
    ws.cell(r, 10).fill, ws.cell(r, 12).fill = RED_FILL, GREEN_FILL
box(54, 66)

# ---- Hypotheses -------------------------------------------------------------
post_order = ["Delivery", "Order Accuracy", "Customer Support"]
hyp = [
    ("H1", "Detractors mostly complain about what goes wrong after ordering",
     "Supported" if set(top_det.index[:3]) == set(post_order) else "Partly",
     f"Top 3 detractor complaints: {', '.join(top_det.index[:3])}"),
    ("H2", "Promoters mostly praise fast delivery",
     "Supported" if top_pro.index[0] == "Delivery" else "Not supported",
     f"Most praised by promoters: {top_pro.index[0]} ({int(top_pro.iloc[0])} comments)"),
    ("H3", "Fees annoy customers but rarely create detractors",
     "Partly supported",
     f"Smallest P-D gap ({gap['Pricing and Fees']:.2f}) and #1 passive complaint, but "
     f"{int(complaints.loc['Pricing and Fees', 'Detractor'])} of {int((resp.nps_category == 'Detractor').sum())} detractors mention fees"),
]
verdicts = [h[2] for h in hyp]
question(68, "Hypotheses", f"{verdicts.count('Supported')} of 3 supported. Evidence below.")
for i, (c, t) in enumerate([(1, "#"), (2, "Hypothesis"), (8, "Verdict"), (9, "Evidence")]):
    head(ws.cell(71, c, t))
ws.merge_cells("B71:G71")
ws.merge_cells("I71:N71")
for r, (h, text, verdict, ev) in enumerate(hyp, 72):
    ws.cell(r, 1, h).font = BOLD
    ws.cell(r, 2, text)
    ws.cell(r, 8, verdict).fill = GREEN_FILL if verdict == "Supported" else AMBER_FILL
    ws.cell(r, 9, ev)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=7)
    ws.merge_cells(start_row=r, start_column=9, end_row=r, end_column=14)
    for c in range(1, 15):
        ws.cell(r, c).border = THIN
box(68, 74)

# ---- Sheet guide, grouped by question ----------------------------------------
ws["A76"] = "Where to find each answer"
ws["A76"].font = Font(bold=True, size=12, color=NAVY)
groups = [
    (78, 1, 6, "Q1  How loyal?", [("1. NPS", "NPS per platform, margin of error, profile filters"),
                                 ("2. Segments", "NPS by age, gender, city, income, usage, tenure")]),
    (78, 8, 14, "Q2  What do they like and dislike?", [("3. Step Ratings", "Average rating per touchpoint"),
                                                      ("4. P-D Gap", "Promoter vs detractor differences"),
                                                      ("5. Themes", "Complaints and praise in comments")]),
    (83, 1, 6, "Q3  What to fix and protect?", [("6. Priority", "Fix first / Protect / Fix later / Maintain")]),
    (83, 8, 14, "Reference", [("Notes", "Method, formulas, assumptions, trace"),
                              ("Data Checks", "What cleaning checked and fixed"),
                              ("Respondents, Journey", "Pivot source data")]),
]
for top, left, right, title, items in groups:
    ws.cell(top, left, title).font = Font(bold=True, color="FFFFFF")
    for c in range(left, right + 1):
        ws.cell(top, c).fill = NAVY_FILL
    for i, (sheet, desc) in enumerate(items, 1):
        ws.cell(top + i, left, sheet).font = Font(bold=True, color=NAVY)
        ws.cell(top + i, left + 1, desc)
    box(top, top + max(len(items), 3), left, right)
widths(ws, {"A": 20, **{get_column_letter(c): 11 for c in range(2, 15)}, "O": 3, "P": 20, "Q": 9})

if os.path.exists(OUT):
    os.remove(OUT)
wb.save(OUT)
print(f"Part A saved: {OUT}")

# ---------------------------------------------------------------------------
# Part B: pivot tables (Excel itself, through PowerShell)
# ---------------------------------------------------------------------------
subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
                os.path.join("tools", "add_pivots.ps1"), os.path.abspath(OUT)], check=True)
print("Part B done: pivot tables added")
