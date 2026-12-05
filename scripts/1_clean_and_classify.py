"""
STEP 1: Clean, classify and export the 600-response survey (synthetic data)

  1. Load      data/quick_commerce_nps_600_adjusted.xlsx (from 0_adjust_dataset.py)
  2. Clean     remove duplicate IDs, standardise text and categories, validate scores
  3. NPS       recompute Promoter / Passive / Detractor from the 0-10 score
  4. Themes    split each comment into sentences; each sentence is matched to ONE
               of the 7 journey touchpoints (keyword rules, checked in a fixed order)
  5. Tone      each sentence is a Complaint, Praise or Neutral; the comment's overall
               sentiment = praise sentences - complaint sentences
  6. Export    output/respondents_clean.csv   one row per respondent (600)
               output/journey_ratings.csv     one row per respondent per touchpoint (4,200)
               output/data_quality_report.csv what was checked, found and fixed

Run:  python 1_clean_and_classify.py
"""

import csv
import os
import re
import unicodedata
from collections import Counter
from datetime import date, datetime

from openpyxl import load_workbook

INPUT_FILE = "data/quick_commerce_nps_600_adjusted.xlsx"   # made by 0_adjust_dataset.py
OUTPUT_DIR = "output"

PLATFORMS = ["Zepto", "Blinkit", "Swiggy Instamart", "Flipkart Minutes"]

# Touchpoint name -> rating column in the survey sheet (order = journey order)
TOUCHPOINTS = {
    "Delivery":             "Delivery_Rating_1_5",
    "Product Availability": "Product_Availability_Rating_1_5",
    "Product Quality":      "Product_Quality_Rating_1_5",
    "Pricing and Fees":     "Pricing_Rating_1_5",
    "App Experience":       "App_Experience_Rating_1_5",
    "Order Accuracy":       "Order_Accuracy_Rating_1_5",
    "Customer Support":     "Customer_Support_Rating_1_5",
}

# Allowed values for each category column (anything else becomes "Unknown")
ALLOWED = {
    "City_Tier": ["Tier 1", "Tier 2"],
    "Age_Group": ["18-24", "25-34", "35-44", "45-54", "55-64"],
    "Gender": ["Woman", "Man", "Non-binary", "Prefer not to say"],
    "Occupation": ["Student", "Salaried", "Self-employed", "Freelance/Gig worker",
                   "Homemaker", "Retired", "Other"],
    "Platform": PLATFORMS,
    "Primary_Use_Case": ["Daily essentials top-up", "Emergency purchase", "Snacks and beverages",
                         "Fresh produce", "Household and personal care", "Planned small grocery basket"],
    "Price_Sensitivity": ["High", "Medium", "Low"],
}

# Income bands rewritten without the rupee sign and en-dash (safer for SQL imports)
INCOME_BANDS = {
    "below 25,000": "Below 25k",
    "25,000-50,000": "25k-50k",
    "50,001-1,00,000": "50k-1L",
    "1,00,001-2,00,000": "1L-2L",
    "above 2,00,000": "Above 2L",
    "prefer not to say": "Prefer not to say",
}

# ---------------------------------------------------------------------------
# THEMES: one per touchpoint, so comments join directly to ratings.
# A sentence gets the FIRST theme in this order whose keyword it contains.
# The order settles overlaps, e.g. "fees at checkout" is Pricing (checked
# before App), "missing item, eventually refunded" is Order Accuracy unless
# the sentence is about chasing support.
# ---------------------------------------------------------------------------
THEMES = {
    "Customer Support":     ["support", "refund", "refunds", "help team", "complaint", "query",
                             "question", "follow up", "response", "resolution", "issue"],
    "Order Accuracy":       ["substitution", "substitutions", "wrong item", "incorrect", "matched the selected",
                             "fully match", "variant", "paid for", "paid items", "included", "quantities",
                             "exactly what i ordered", "replaced", "except", "complete", "missing from"],
    "Product Quality":      ["fresh", "fresher", "freshness", "expiry", "damaged", "condition", "bruised",
                             "quality", "packaging", "vegetables", "fruits", "packed carefully"],
    "Product Availability": ["stock", "unavailable", "available", "availability", "range", "selection",
                             "catalogue", "inventory", "missing", "found the items", "found most",
                             "disappeared"],
    "Pricing and Fees":     ["fee", "fees", "charges", "price", "prices", "priced", "discount", "discounts",
                             "offer", "offers", "bill", "cost", "total", "value", "expensive", "amount"],
    "Delivery":             ["delivery", "delivered", "arrived", "arrive", "eta", "estimate", "late",
                             "delayed", "rider", "handoff", "timing", "reached me", "promised window", "sooner"],
    "App Experience":       ["search", "checkout", "navigate", "interface", "filters", "tracking",
                             "product details", "descriptions", "categories", "unnecessary steps", "froze",
                             "app experience", "app was easy"],
}

# ---------------------------------------------------------------------------
# TONE of a sentence
#   Complaint: has a contrast word ("acceptable, but ...") or a negative cue
#   Praise:    has a positive cue and no complaint signal
#   Neutral:   neither (e.g. "I mainly use Zepto for snacks")
# A negative cue right after "no" / "without" is ignored ("no damaged packets").
# ---------------------------------------------------------------------------
CONTRAST = ["but", "although", "though", "except"]
NEGATIVE = ["not", "late", "later", "delayed", "damaged", "wrong", "missing", "unclear", "confusing",
            "froze", "frustrating", "difficult", "expensive", "higher", "inaccurate", "unreliable",
            "bruised", "short expiry", "close to expiry", "out of stock", "unavailable", "tired",
            "generic", "too", "several times", "without checking", "without asking", "closed before",
            "less worthwhile", "more effort", "stopped", "well after", "kept moving",
            "compare alternatives", "hesitate", "fell short", "less confident"]
POSITIVE = ["good", "great", "easy", "smooth", "smoothly", "clear", "clearly", "quick", "quickly", "fresh",
            "correct", "polite", "politely", "promptly", "reliable", "reliability", "accurate", "consistent",
            "recommend", "recommending", "happily", "happy", "transparent", "relevant", "reasonably",
            "exactly", "matched", "complete", "carefully", "helped", "resolved", "responsive", "sooner",
            "simple", "straightforward", "expectations", "covered", "in stock", "value", "saved",
            "followed", "no unexpected", "no surprise", "without missing", "without unnecessary",
            "without having to", "without making me", "without any confusion"]
NEGATORS = ["no", "without", "never"]


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def has(text, phrase):
    """Whole-word match ("eta" does not match "details")."""
    return re.search(r"\b" + re.escape(phrase) + r"\b", text) is not None


def standardise(text):
    """Comment as stored: plain ASCII punctuation, single spaces, no '!!!', no ALL CAPS."""
    if text is None:
        return ""
    t = unicodedata.normalize("NFKC", str(text))
    t = t.replace("–", "-").replace("—", "-").replace("’", "'").replace("‘", "'")
    t = t.replace("“", '"').replace("”", '"').replace("₹", "Rs ")
    t = "".join(ch for ch in t if ch.isascii() and (ch.isprintable() or ch == " "))  # drops emojis
    t = re.sub(r"([!?.])\1+", r"\1", t)
    t = re.sub(r"\s+", " ", t).strip()
    if t.isupper():
        t = t.capitalize()
    return t


def standard_category(value, allowed):
    """Match a category ignoring case/spaces/dash style; anything unrecognised -> 'Unknown'."""
    key = re.sub(r"\s+", " ", str(value or "")).strip().lower().replace("–", "-")
    for a in allowed:
        if a.lower() == key:
            return a
    return "Unknown"


def income_band(value):
    key = str(value or "").lower().replace("₹", "").replace("–", "-").replace(" ", "")
    for raw, clean in INCOME_BANDS.items():
        if raw.replace(" ", "") == key:
            return clean
    return "Unknown"


def to_int(value, low, high):
    try:
        n = int(float(value))
    except (TypeError, ValueError):
        return None
    return n if low <= n <= high else None


def nps_category(score):
    return "Promoter" if score >= 9 else "Passive" if score >= 7 else "Detractor"


def usage_band(orders):
    if orders is None:
        return "Unknown"
    return "Light (1-4/month)" if orders <= 4 else "Regular (5-12/month)" if orders <= 12 else "Heavy (13+/month)"


def tenure_band(months):
    if months is None:
        return "Unknown"
    return "Under 1 year" if months < 12 else "1-3 years" if months < 36 else "3+ years"


# ---------------------------------------------------------------------------
# Classification
# ---------------------------------------------------------------------------
def sentences(text):
    return [s for s in re.split(r"(?<=[.!?])\s+", text) if s.strip()]


def for_matching(sentence, platform, use_case):
    """Lowercase, hyphens to spaces, platform name and use case masked
    (so 'I mainly use Zepto for fresh produce' is not read as a Quality comment)."""
    s = sentence.lower().replace("-", " ")
    for phrase in PLATFORMS + ALLOWED["Primary_Use_Case"] + ["quick-commerce"]:
        s = s.replace(phrase.lower().replace("-", " "), " ")
    return re.sub(r"[^a-z0-9\s]", " ", s)


def sentence_theme(s):
    for theme, keywords in THEMES.items():
        if any(has(s, k) for k in keywords):
            return theme
    return ""


def sentence_tone(s):
    words = s.split()

    def counted(phrase):
        for m in re.finditer(r"\b" + re.escape(phrase) + r"\b", s):
            before = s[:m.start()].split()[-2:]
            if not any(w in NEGATORS for w in before) or phrase.startswith(("no ", "without ")):
                return True
        return False

    if any(w in CONTRAST for w in words) or any(counted(p) for p in NEGATIVE):
        return "Complaint"
    if any(has(s, p) for p in POSITIVE):
        return "Praise"
    return "Neutral"


def classify(comment, platform, use_case):
    """Returns (complaint themes, praise themes, sentiment, score, per-sentence detail)."""
    complaints, praise, detail = [], [], []
    score = 0
    for sent in sentences(comment):
        s = for_matching(sent, platform, use_case)
        theme, tone = sentence_theme(s), sentence_tone(s)
        score += {"Praise": 1, "Complaint": -1}.get(tone, 0)
        if theme and tone == "Complaint" and theme not in complaints:
            complaints.append(theme)
        if theme and tone == "Praise" and theme not in praise:
            praise.append(theme)
        detail.append((sent, theme, tone))
    sentiment = "Positive" if score > 0 else "Negative" if score < 0 else "Mixed"
    return complaints, praise, sentiment, score, detail


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def load(path, sheet):
    ws = load_workbook(path, read_only=True, data_only=True)[sheet]
    rows = list(ws.iter_rows(values_only=True))
    header = [str(h).strip() for h in rows[0]]
    return [dict(zip(header, r)) for r in rows[1:] if any(v is not None for v in r)]


def write_csv(path, rows):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:   # utf-8-sig opens cleanly in Excel
        w = csv.DictWriter(f, fieldnames=rows[0].keys())
        w.writeheader()
        w.writerows(rows)


def main():
    raw = load(INPUT_FILE, "Survey Responses")

    # 2. Duplicates: keep the first submission per Respondent_ID
    seen, rows = set(), []
    for r in raw:
        rid = str(r["Respondent_ID"] or "").strip().upper()
        if rid and rid not in seen:
            seen.add(rid)
            r["Respondent_ID"] = rid
            rows.append(r)

    respondents, journey = [], []
    issues = Counter()

    for r in rows:
        score = to_int(r["NPS_Score"], 0, 10)
        if score is None:
            issues["invalid_nps"] += 1
            continue
        category = nps_category(score)
        if str(r["NPS_Category"] or "").strip() != category:
            issues["category_fixed"] += 1

        cats = {}
        for col, allowed in ALLOWED.items():
            cats[col] = standard_category(r[col], allowed)
            if cats[col] != r[col]:
                issues["category_text_fixed" if cats[col] != "Unknown" else "category_unknown"] += 1
        income = income_band(r["Household_Income_Band"])
        if income == "Unknown":
            issues["category_unknown"] += 1

        age = to_int(r["Age"], 18, 100)
        orders = to_int(r["Orders_Per_Month"], 1, 100)
        tenure = to_int(r["Platform_Tenure_Months"], 0, 600)
        aov = to_int(r["Average_Order_Value_INR"], 1, 100000)
        issues["invalid_numbers"] += sum(v is None for v in (age, orders, tenure, aov))

        d = r["Survey_Date"]
        survey_date = d.date().isoformat() if isinstance(d, datetime) else d.isoformat() if isinstance(d, date) else str(d or "")

        original = r["Open_Ended_Comment"]
        comment = standardise(original)
        if comment != (original or ""):
            issues["comment_text_fixed"] += 1
        has_comment = bool(comment)
        if not has_comment:
            issues["blank_comment"] += 1
            comment = "[No comment given]"

        if has_comment:
            complaints, praise, sentiment, points, _ = classify(comment, cats["Platform"], cats["Primary_Use_Case"])
        else:
            complaints, praise, sentiment, points = [], [], "No comment", 0

        respondents.append({
            "respondent_id": r["Respondent_ID"],
            "survey_date": survey_date,
            "platform": cats["Platform"],
            "city": standardise(r["City"]).title(),
            "state": standardise(r["State"]),
            "city_tier": cats["City_Tier"],
            "age": "" if age is None else age,
            "age_group": cats["Age_Group"],
            "gender": cats["Gender"],
            "occupation": cats["Occupation"],
            "income_band": income,
            "tenure_months": "" if tenure is None else tenure,
            "tenure_band": tenure_band(tenure),
            "orders_per_month": "" if orders is None else orders,
            "usage_band": usage_band(orders),
            "primary_use_case": cats["Primary_Use_Case"],
            "avg_order_value_inr": "" if aov is None else aov,
            "price_sensitivity": cats["Price_Sensitivity"],
            "nps_score": score,
            "nps_category": category,
            "nps_points": {"Promoter": 100, "Passive": 0, "Detractor": -100}[category],
            "comment": comment,
            "has_comment": int(has_comment),
            "sentiment": sentiment,
            "sentiment_score": points,
            "complaint_themes": "; ".join(complaints),
            "praise_themes": "; ".join(praise),
            "complaint_count": len(complaints),
            "praise_count": len(praise),
        })

        for i, (touchpoint, col) in enumerate(TOUCHPOINTS.items(), start=1):
            rating = to_int(r[col], 1, 5)
            if rating is None:
                issues["invalid_rating"] += 1
            journey.append({
                "respondent_id": r["Respondent_ID"],
                "touchpoint_id": i,
                "touchpoint": touchpoint,
                "rating": "" if rating is None else rating,
                "complaint_mentioned": int(touchpoint in complaints),
                "praise_mentioned": int(touchpoint in praise),
            })

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    write_csv(f"{OUTPUT_DIR}/respondents_clean.csv", respondents)
    write_csv(f"{OUTPUT_DIR}/journey_ratings.csv", journey)

    # ---- Checks for the quality report ----------------------------------
    # (a) journey table vs the dataset's own long-format sheet
    given = {(str(g["Respondent_ID"]), g["Touchpoint"]): g["Rating_1_to_5"]
             for g in load(INPUT_FILE, "Journey Ratings")}
    matches = sum(given.get((j["respondent_id"], j["touchpoint"])) == j["rating"] for j in journey)

    # (b) do comment themes agree with the ratings the same person gave?
    complaint_rows = [j for j in journey if j["complaint_mentioned"]]
    praise_rows = [j for j in journey if j["praise_mentioned"]]
    complaint_ok = sum(j["rating"] != "" and j["rating"] <= 3 for j in complaint_rows)
    praise_ok = sum(j["rating"] != "" and j["rating"] >= 4 for j in praise_rows)

    # (c) does sentiment line up with NPS category?
    promoters = [x for x in respondents if x["nps_category"] == "Promoter"]
    detractors = [x for x in respondents if x["nps_category"] == "Detractor"]
    sent = Counter(x["sentiment"] for x in respondents)

    def pct(a, b):
        return f"{a / b:.0%}" if b else "n/a"

    report = [
        ("Rows loaded", len(raw), "Survey Responses sheet"),
        ("Duplicate IDs removed", len(raw) - len(rows), "Same Respondent_ID twice; first kept"),
        ("Invalid NPS scores removed", issues["invalid_nps"], "Missing or outside 0-10"),
        ("Respondents after cleaning", len(respondents),
         ", ".join(f"{p} {sum(x['platform'] == p for x in respondents)}" for p in PLATFORMS)),
        ("NPS categories corrected", issues["category_fixed"], "Recomputed from score: 9-10 / 7-8 / 0-6"),
        ("Category values standardised", issues["category_text_fixed"], "Case, spacing or dash style fixed"),
        ("Unrecognised category values", issues["category_unknown"], "Set to 'Unknown'"),
        ("Income bands rewritten", len(respondents), "Rupee sign and en-dash removed, e.g. 25k-50k"),
        ("Invalid numbers (age, orders, tenure, AOV)", issues["invalid_numbers"], "Set to blank"),
        ("Invalid touchpoint ratings", issues["invalid_rating"], "Outside 1-5; set to blank"),
        ("Journey rows", len(journey), f"{len(respondents)} respondents x {len(TOUCHPOINTS)} touchpoints"),
        ("Journey rows matching source long sheet", matches, pct(matches, len(journey))),
        ("Blank comments", issues["blank_comment"], "Filled with '[No comment given]'"),
        ("Comments with text changes", issues["comment_text_fixed"], "Unicode, spacing, repeated punctuation, caps"),
        ("Comments with 1+ complaint theme", sum(x["complaint_count"] > 0 for x in respondents), ""),
        ("Comments with 1+ praise theme", sum(x["praise_count"] > 0 for x in respondents), ""),
        ("Comments with no theme", sum(x["complaint_count"] + x["praise_count"] == 0 for x in respondents),
         "Read and code by hand"),
        ("Sentiment: Positive / Mixed / Negative", f"{sent['Positive']} / {sent['Mixed']} / {sent['Negative']}", ""),
        ("Promoters with Positive sentiment", pct(sum(x["sentiment"] == "Positive" for x in promoters), len(promoters)),
         "Sanity check"),
        ("Detractors with Negative sentiment", pct(sum(x["sentiment"] == "Negative" for x in detractors), len(detractors)),
         "Sanity check"),
        ("Complaint themes where that rating is 1-3", pct(complaint_ok, len(complaint_rows)),
         f"{complaint_ok} of {len(complaint_rows)}; comment agrees with rating"),
        ("Praise themes where that rating is 4-5", pct(praise_ok, len(praise_rows)),
         f"{praise_ok} of {len(praise_rows)}; comment agrees with rating"),
    ]
    write_csv(f"{OUTPUT_DIR}/data_quality_report.csv",
              [{"check": c, "result": v, "note": n} for c, v, n in report])

    print("Data quality report")
    print("-" * 64)
    for c, v, _ in report:
        print(f"{c:<44}{v}")
    print("-" * 64)
    print(f"Files saved in {OUTPUT_DIR}/")


if __name__ == "__main__":
    main()
