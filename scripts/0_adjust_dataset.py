"""
STEP 0: Adjust the synthetic dataset so the analysis has a known answer

The original 600-row synthetic file has no built-in story: all seven touchpoints
correlate with NPS almost equally (r = 0.80-0.81), so no analysis can say what
matters most. This script keeps every respondent profile (ID, date, city, age,
gender, occupation, income, platform, usage) and re-simulates only:
  - the 7 touchpoint ratings   (from the platform assumptions below)
  - the NPS score              (from the touchpoint weights below)
  - the comment                (rebuilt from the dataset's own sentence bank)

The assumptions are the "hidden truth". If the method works, steps 1-2 should
rediscover them. Everything remains SIMULATED and must be labelled as such.

Input:  data/quick_commerce_nps_600_dataset.xlsx   (original synthetic file)
Output: data/quick_commerce_nps_600_adjusted.xlsx  (same sheets and columns)
Run:    python 0_adjust_dataset.py
"""

import importlib
import random
import re

from openpyxl import Workbook, load_workbook

random.seed(42)
clean = importlib.import_module("1_clean_and_classify")   # reuse the theme/tone rules

SOURCE = "data/quick_commerce_nps_600_dataset.xlsx"
TARGET = "data/quick_commerce_nps_600_adjusted.xlsx"
TOUCHPOINTS = clean.TOUCHPOINTS            # name -> rating column

# ---------------------------------------------------------------------------
# ASSUMPTION 1: average rating per platform and touchpoint (1-5).
# 3.9 = normal. Strengths/weaknesses follow each platform's public positioning;
# they are assumptions, not facts.
# ---------------------------------------------------------------------------
NORMAL = 3.9
PLATFORM_EFFECTS = {
    "Zepto":            {"Delivery": 4.4, "Customer Support": 3.2},
    "Blinkit":          {"Product Availability": 4.4, "Pricing and Fees": 3.2},
    "Swiggy Instamart": {"Pricing and Fees": 4.3, "Product Availability": 3.3},
    "Flipkart Minutes": {"Pricing and Fees": 4.3, "Delivery": 3.2, "Order Accuracy": 3.4},
}

# ---------------------------------------------------------------------------
# ASSUMPTION 2: how much each touchpoint drives the NPS score (adds to 1)
# ---------------------------------------------------------------------------
WEIGHTS = {"Delivery": 0.25, "Product Availability": 0.20, "Order Accuracy": 0.15,
           "Customer Support": 0.15, "Product Quality": 0.10, "Pricing and Fees": 0.10,
           "App Experience": 0.05}

# ---------------------------------------------------------------------------
# ASSUMPTION 3: segment effects (added to the rating or to every rating)
# ---------------------------------------------------------------------------
TIER2_DELIVERY = -0.4          # fewer dark stores outside Tier 1 cities
HIGH_PRICE_SENSITIVE_PRICING = -0.4
HEAVY_USER_MOOD = +0.3         # 13+ orders a month
LIGHT_USER_MOOD = -0.3         # 1-4 orders a month

MOOD_SPREAD = 0.5              # shared "how this customer feels overall" (links the 7 ratings)
RATING_SPREAD = 0.7            # touchpoint-specific variation
NPS_NOISE = 1.0
# NPS score = 2.5 x weighted average rating - 1.5 + noise, kept within 0-10


def rating(mean):
    return min(5, max(1, round(random.gauss(mean, RATING_SPREAD))))


def nps_score(ratings):
    wavg = sum(WEIGHTS[t] * r for t, r in ratings.items())
    return int(round(min(10, max(0, 2.5 * wavg - 1.5 + random.gauss(0, NPS_NOISE)))))


def category(score):
    return "Promoter" if score >= 9 else "Passive" if score >= 7 else "Detractor"


# ---------------------------------------------------------------------------
# Sentence bank, taken from the original comments. Each comment is 4 sentences:
#   1 use case | 2-3 two touchpoint sentences | 4 overall verdict
# Touchpoint sentences are grouped by theme and tone:
#   praise (rating 4-5), mixed "ok, but..." (rating 3), negative (rating 1-2)
# ---------------------------------------------------------------------------
def build_bank(rows):
    bank = {t: {"praise": set(), "mixed": set(), "negative": set()} for t in TOUCHPOINTS}
    verdicts = {"Promoter": set(), "Passive": set(), "Detractor": set()}
    for r in rows:
        sents = clean.sentences(r["Open_Ended_Comment"])
        for s in sents[1:3]:
            m = clean.for_matching(s, r["Platform"], r["Primary_Use_Case"])
            theme, tone = clean.sentence_theme(m), clean.sentence_tone(m)
            if not theme:
                continue
            if tone == "Praise":
                bank[theme]["praise"].add(s)
            elif any(w in clean.CONTRAST for w in m.split()):
                bank[theme]["mixed"].add(s)
            else:
                bank[theme]["negative"].add(s)
        verdicts[r["NPS_Category"]].add(sents[-1])
    to_list = lambda x: sorted(x)                      # sorted so the seed gives the same output
    return ({t: {k: to_list(v) for k, v in d.items()} for t, d in bank.items()},
            {k: to_list(v) for k, v in verdicts.items()})


def touchpoint_sentence(bank, touchpoint, r):
    tone = "praise" if r >= 4 else "mixed" if r == 3 else "negative"
    options = bank[touchpoint][tone] or bank[touchpoint]["mixed"]
    return random.choice(options)


def main():
    wb = load_workbook(SOURCE)
    ws = wb["Survey Responses"]
    header = [c.value for c in ws[1]]
    rows = [dict(zip(header, [c.value for c in row])) for row in ws.iter_rows(min_row=2)]
    bank, verdicts = build_bank(rows)

    journey = []
    for r in rows:
        mood = random.gauss(0, MOOD_SPREAD)
        if r["Orders_Per_Month"] >= 13:
            mood += HEAVY_USER_MOOD
        elif r["Orders_Per_Month"] <= 4:
            mood += LIGHT_USER_MOOD

        ratings = {}
        for t in TOUCHPOINTS:
            mean = PLATFORM_EFFECTS[r["Platform"]].get(t, NORMAL) + mood
            if t == "Delivery" and r["City_Tier"] == "Tier 2":
                mean += TIER2_DELIVERY
            if t == "Pricing and Fees" and r["Price_Sensitivity"] == "High":
                mean += HIGH_PRICE_SENSITIVE_PRICING
            ratings[t] = rating(mean)

        score = nps_score(ratings)
        cat = category(score)

        # Comment: keep the use-case sentence, write about the 2 lowest-rated
        # touchpoints (promoters: the 2 highest), close with a verdict for the category.
        order = list(TOUCHPOINTS)
        random.shuffle(order)                                  # random tie-break
        order.sort(key=lambda t: ratings[t], reverse=(cat == "Promoter"))
        opener = clean.sentences(r["Open_Ended_Comment"])[0]
        middle = [touchpoint_sentence(bank, t, ratings[t]) for t in order[:2]]
        comment = " ".join([opener] + middle + [random.choice(verdicts[cat])])

        for t, col in TOUCHPOINTS.items():
            r[col] = ratings[t]
            journey.append((r["Respondent_ID"], r["Platform"], t, ratings[t]))
        r["NPS_Score"], r["NPS_Category"], r["Open_Ended_Comment"] = score, cat, comment
        r["Data_Type"] = "Synthetic - adjusted with stated assumptions (0_adjust_dataset.py)"

    out = Workbook()
    readme = out.active
    readme.title = "Read Me"
    for line in [
        ["Quick Commerce CX Benchmark - ADJUSTED SYNTHETIC DATASET"],
        ["Respondent profiles come from quick_commerce_nps_600_dataset.xlsx."],
        ["Ratings, NPS and comments were re-simulated by 0_adjust_dataset.py from stated assumptions."],
        ["Not collected from real people. Label every output as simulated."],
    ]:
        readme.append(line)
    s = out.create_sheet("Survey Responses")
    s.append(header)
    for r in rows:
        s.append([r[h] for h in header])
    for row in s.iter_rows(min_row=2, min_col=2, max_col=2):
        row[0].number_format = "yyyy-mm-dd"
    j = out.create_sheet("Journey Ratings")
    j.append(["Respondent_ID", "Platform", "Touchpoint", "Rating_1_to_5"])
    for row in journey:
        j.append(list(row))
    out.save(TARGET)
    print(f"Saved {len(rows)} respondents and {len(journey)} journey rows to {TARGET}")


if __name__ == "__main__":
    main()
