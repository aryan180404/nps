"""Consulting-style charts for report v3. Run from the project folder: python report/make_charts_v3.py
Writes report/v3/*.png and report/v3/facts_v3.json. Does not touch the v2 files.
Design system: Arial, navy primary, one blue accent, greys; red/green only for below/above average."""
import json
import os

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from matplotlib.colors import LinearSegmentedColormap

OUT = "report/v3/"
os.makedirs(OUT, exist_ok=True)
P = ["Blinkit", "Zepto", "Swiggy Instamart", "Flipkart Minutes"]
T = ["Delivery", "Product Availability", "Product Quality", "Pricing and Fees",
     "App Experience", "Order Accuracy", "Customer Support"]
NAVY, BLUE, SLATE, GREY, LIGHT = "#0B1F3A", "#2F6FDE", "#5B6575", "#A7AFBC", "#E3E7ED"
RED, GREEN = "#B83A30", "#2E7D4F"
W = 6.8  # inches, matches the text width of the A4 page

plt.rcParams.update({
    "font.family": "Arial", "font.size": 9, "text.color": NAVY, "axes.labelcolor": SLATE,
    "xtick.color": SLATE, "ytick.color": NAVY, "axes.edgecolor": GREY, "axes.linewidth": .6,
    "axes.spines.top": False, "axes.spines.right": False, "xtick.major.size": 0, "ytick.major.size": 0,
    "savefig.dpi": 240, "savefig.bbox": "tight", "savefig.pad_inches": .04})

r = pd.read_csv("output/respondents_clean.csv", encoding="utf-8-sig")
j = pd.read_csv("output/journey_ratings.csv", encoding="utf-8-sig")
j = j.merge(r[["respondent_id", "platform", "nps_category"]], on="respondent_id")


def save(fig, name):
    fig.savefig(OUT + name + ".png", facecolor="white")
    plt.close(fig)


def clean(ax, left=True):
    for s in ("bottom",) + (("left",) if not left else ()):
        ax.spines[s].set_visible(False)
    ax.set_xticks([])


facts = {}

# ---------------------------------------------------------------- NPS
nps = {}
for p in P:
    x = r[r.platform == p]
    pr, dt = (x.nps_category == "Promoter").mean(), (x.nps_category == "Detractor").mean()
    nps[p] = dict(n=len(x), pro=pr * 100, pas=(1 - pr - dt) * 100, det=dt * 100, nps=(pr - dt) * 100,
                  det_n=int((x.nps_category == "Detractor").sum()),
                  moe=196 * np.sqrt((pr + dt - (pr - dt) ** 2) / len(x)))
pr, dt = (r.nps_category == "Promoter").mean(), (r.nps_category == "Detractor").mean()
facts["nps"], facts["nps_all"] = nps, (pr - dt) * 100

fig, (ax, ax2) = plt.subplots(1, 2, figsize=(W, 2.5), gridspec_kw=dict(width_ratios=[3.1, 1.3], wspace=.08))
for i, p in enumerate(P):
    d, left = nps[p], 0
    for key, c, tc in [("det", RED, "white"), ("pas", LIGHT, NAVY), ("pro", NAVY, "white")]:
        ax.barh(i, d[key], left=left, color=c, height=.58)
        ax.text(left + d[key] / 2, i, f"{d[key]:.0f}%", ha="center", va="center", color=tc, fontsize=8.5)
        left += d[key]
    # NPS with 95% interval
    c = RED if p == "Flipkart Minutes" else NAVY
    ax2.plot([d["nps"] - d["moe"], d["nps"] + d["moe"]], [i, i], color=GREY, lw=2, solid_capstyle="butt")
    ax2.scatter(d["nps"], i, s=36, color=c, zorder=3)
    ax2.text(d["nps"], i - .36, f"{d['nps']:+.0f}", ha="center", fontsize=9, fontweight="bold", color=c)
ax.set_yticks(range(4), P), ax.invert_yaxis(), ax.set_xlim(0, 100), clean(ax), ax.spines["left"].set_visible(False)
for x0, lab, c in [(nps["Blinkit"]["det"] / 2, "Detractors (0–6)", RED), (50, "Passives (7–8)", SLATE),
                   (100 - nps["Blinkit"]["pro"] / 2, "Promoters (9–10)", NAVY)]:
    ax.text(x0, -.62, lab, ha="center", fontsize=8, color=c, fontweight="bold")
ax2.set_ylim(ax.get_ylim()), ax2.set_yticks([]), ax2.axvline(0, color=GREY, lw=.6, ls=":")
ax2.set_xlim(-15, 45), ax2.set_xticks([0, 20, 40]), ax2.spines["left"].set_visible(False)
ax2.tick_params(axis="x", labelsize=7.5)
ax2.text(15, -.62, "NPS, 95% interval", ha="center", fontsize=8, color=SLATE, fontweight="bold")
save(fig, "nps")

# ---------------------------------------------------------------- Segments: NPS spread by profile dimension
dims = [("usage_band", "Order frequency"), ("tenure_band", "Time on app"), ("price_sensitivity", "Price sensitivity"),
        ("city_tier", "City tier"), ("age_group", "Age"), ("income_band", "Income"), ("occupation", "Occupation"),
        ("gender", "Gender")]
spread = []
for col, name in dims:
    s = r.groupby(col).nps_points.agg(["size", "mean"])
    s = s[s["size"] >= 30]
    spread.append((name, s["mean"].max() - s["mean"].min(), s["mean"].idxmax(), s["mean"].max(),
                   s["mean"].idxmin(), s["mean"].min()))
spread.sort(key=lambda x: -x[1])
facts["segments"] = [dict(dim=a, spread=b, hi=c, hi_v=d, lo=e, lo_v=f) for a, b, c, d, e, f in spread]
facts["usage"] = r.groupby("usage_band").nps_points.agg(["size", "mean"]).round(1).reset_index().to_dict("records")

fig, ax = plt.subplots(figsize=(W, 2.6))
for i, (name, sp, hi, hv, lo, lv) in enumerate(spread):
    c = BLUE if i == 0 else GREY
    ax.barh(i, sp, color=c, height=.6)
    ax.text(sp + 1, i, f"{sp:.0f} pts   {str(lo).replace('/month', '')} {lv:+.0f}  →  {str(hi).replace('/month', '')} {hv:+.0f}",
            va="center", fontsize=8, color=NAVY if i == 0 else SLATE, fontweight="bold" if i == 0 else "normal")
ax.set_yticks(range(len(spread)), [s[0] for s in spread]), ax.invert_yaxis(), ax.set_xlim(0, 115), clean(ax)
ax.spines["left"].set_visible(False)
save(fig, "segments")

# ---------------------------------------------------------------- Promoter vs detractor gap (dumbbell)
avg = j.pivot_table(index="touchpoint", columns="platform", values="rating").loc[T, P]
allavg = j.groupby("touchpoint").rating.mean().loc[T]
g = j[j.nps_category != "Passive"].pivot_table(index="touchpoint", columns="nps_category", values="rating")
g["gap"] = g.Promoter - g.Detractor
g = g.sort_values("gap", ascending=False)
med = g.gap.median()
fig, ax = plt.subplots(figsize=(W, 2.8))
for i, t in enumerate(g.index):
    top = g.gap[t] >= med
    ax.plot([g.Detractor[t], g.Promoter[t]], [i, i], color=GREY if top else LIGHT, lw=2.2, zorder=1)
    ax.scatter(g.Detractor[t], i, s=34, color=RED, zorder=2)
    ax.scatter(g.Promoter[t], i, s=34, color=NAVY, zorder=2)
    ax.text(4.72, i, f"{g.gap[t]:.2f}", va="center", ha="right", fontsize=9,
            fontweight="bold" if top else "normal", color=NAVY if top else SLATE)
ax.text(g.Detractor.iloc[0], -.75, "Detractors", ha="center", color=RED, fontsize=8, fontweight="bold")
ax.text(g.Promoter.iloc[0], -.75, "Promoters", ha="center", color=NAVY, fontsize=8, fontweight="bold")
ax.text(4.72, -.75, "Gap", ha="right", color=SLATE, fontsize=8, fontweight="bold")
ax.axhline(3.5, color=GREY, lw=.6, ls=":")
ax.text(2.62, 3.5, "median gap", va="center", fontsize=7, color=SLATE, backgroundcolor="white")
ax.set_yticks(range(7), g.index), ax.invert_yaxis(), ax.set_xlim(2.6, 4.75), ax.set_ylim(6.5, -1.1)
ax.set_xticks([3, 3.5, 4, 4.5]), ax.set_xlabel("Average touchpoint rating (1–5)", fontsize=8)
ax.spines["left"].set_visible(False)
save(fig, "gap")

# ---------------------------------------------------------------- Complaints vs praise
comp = j.pivot_table(index="touchpoint", columns="nps_category", values="complaint_mentioned", aggfunc="sum").loc[T]
praise = j.groupby("touchpoint").praise_mentioned.sum().loc[T]
tot = (comp["Detractor"] + comp["Passive"]).sort_values(ascending=False)
order = list(tot.index)
fig, ax = plt.subplots(figsize=(W, 2.6))
for i, t in enumerate(order):
    cd, cp = comp.loc[t, "Detractor"], comp.loc[t, "Passive"]
    ax.barh(i, -cd, color=RED, height=.6)
    ax.barh(i, -cp, left=-cd, color="#E0A39D", height=.6)
    ax.barh(i, praise[t], color=NAVY, height=.6)
    ax.text(-cd - cp - 2, i, f"{cd + cp}", ha="right", va="center", fontsize=8.5)
    ax.text(praise[t] + 2, i, f"{praise[t]}", va="center", fontsize=8.5)
ax.axvline(0, color=NAVY, lw=.8)
ax.text(-70, -1, "Complaints: detractors (dark), passives (light)", ha="center", fontsize=8, color=RED, fontweight="bold")
ax.text(45, -1, "Praise", ha="center", fontsize=8, color=NAVY, fontweight="bold")
ax.set_yticks(range(7), order), ax.invert_yaxis(), ax.set_xlim(-140, 105), ax.set_ylim(6.5, -1.5), clean(ax)
ax.spines["left"].set_visible(False)
save(fig, "praise")
facts["comp"] = {t: {k: int(v) for k, v in comp.loc[t].items()} for t in T}
facts["praise"] = {t: int(praise[t]) for t in T}

# ---------------------------------------------------------------- Heatmap vs average
diff = avg.sub(allavg, axis=0)
fig, ax = plt.subplots(figsize=(W, 4.6))
cmap = LinearSegmentedColormap.from_list("d", [RED, "#F6DCD9", "#FFFFFF", "#D5E8DC", GREEN])
ax.imshow(diff.values, cmap=cmap, vmin=-.75, vmax=.75, aspect="auto")
for y in range(7):
    for x in range(4):
        v = diff.values[y, x]
        ax.text(x, y, f"{avg.values[y, x]:.2f}", ha="center", va="center", fontsize=9,
                fontweight="bold" if abs(v) > .3 else "normal", color="white" if abs(v) > .55 else NAVY)
ax.set_xticks(range(4), P, fontweight="bold", color=NAVY), ax.set_yticks(range(7), T), ax.xaxis.tick_top()
ax.set_xticks(np.arange(-.5, 4), minor=True), ax.set_yticks(np.arange(-.5, 7), minor=True)
ax.grid(which="minor", color="white", lw=2), ax.tick_params(which="minor", length=0)
for s in ax.spines.values():
    s.set_visible(False)
save(fig, "heatmap")

# ---------------------------------------------------------------- Top complaint per platform (small multiples)
comp_p = j.pivot_table(index="touchpoint", columns="platform", values="complaint_mentioned", aggfunc="sum").loc[T, P]
fig, axes = plt.subplots(1, 4, figsize=(W, 3.5), sharey=True, gridspec_kw=dict(wspace=.12))
for ax, p in zip(axes, P):
    v = comp_p[p]
    ax.barh(range(7), v, color=[BLUE if x == v.max() else LIGHT for x in v], height=.65)
    for i, x in enumerate(v):
        ax.text(x + 1.5, i, str(x), va="center", fontsize=7.5,
                color=NAVY if x == v.max() else SLATE, fontweight="bold" if x == v.max() else "normal")
    ax.set_title(p, fontsize=8.5, fontweight="bold", loc="left"), ax.set_xlim(0, 72), clean(ax)
    ax.spines["left"].set_visible(False)
axes[0].set_yticks(range(7), T, fontsize=8), axes[0].invert_yaxis()
save(fig, "themes")

# ---------------------------------------------------------------- Priority labels and what-if
matters = g.gap >= med
label = {p: {t: ("FIX FIRST" if avg.loc[t, p] < allavg[t] else "PROTECT") if matters[t]
             else ("Fix later" if avg.loc[t, p] < allavg[t] else "Maintain") for t in T} for p in P}
# What-if: detractors on a platform who complained about any fix-first touchpoint turn passive.
whatif = {}
cmp = j[j.complaint_mentioned == 1]
for p in P:
    fx = [t for t in T if label[p][t] == "FIX FIRST"]
    ids = cmp[(cmp.platform == p) & (cmp.nps_category == "Detractor") & cmp.touchpoint.isin(fx)].respondent_id.unique()
    whatif[p] = dict(fix=fx, detractors=int(len(ids)), uplift=len(ids) / nps[p]["n"] * 100,
                     new=nps[p]["nps"] + len(ids) / nps[p]["n"] * 100)
facts.update(gap={t: float(g.gap[t]) for t in g.index}, median=float(med), label=label, whatif=whatif,
             avg=avg.round(2).to_dict(), allavg=allavg.round(2).to_dict(),
             comp_p={p: {t: int(comp_p.loc[t, p]) for t in T} for p in P},
             det_total=int((r.nps_category == "Detractor").sum()),
             sentiment=r.sentiment.value_counts().to_dict(),
             dates=[r.survey_date.min(), r.survey_date.max()], cities=int(r.city.nunique()))

# ---------------------------------------------------------------- Appendix: simulation weights
w = {"Delivery": 25, "Product Availability": 20, "Order Accuracy": 15, "Customer Support": 15,
     "Product Quality": 10, "Pricing and Fees": 10, "App Experience": 5}
fig, ax = plt.subplots(figsize=(W, 3.4))
ax.barh(list(w), list(w.values()), color=SLATE, height=.6), ax.invert_yaxis(), clean(ax)
ax.spines["left"].set_visible(False)
for i, v in enumerate(w.values()):
    ax.text(v + .4, i, f"{v}%", va="center", fontsize=8.5)
save(fig, "weights")

# ---------------------------------------------------------------- Appendix: table relationships (flat)
fig, ax = plt.subplots(figsize=(W, 1.6))
ax.set_xlim(0, 11), ax.set_ylim(0, 2.6), ax.axis("off")
for x, title, body in [(0, "journey_ratings", "respondent_id (FK)\ntouchpoint, rating\n4,200 rows"),
                       (4.0, "survey_responses", "respondent_id (PK)\nplatform, profile, NPS\n600 rows"),
                       (8.0, "feedback_themes", "respondent_id (FK)\nsentence, theme, tone\n1,200 rows")]:
    ax.add_patch(plt.Rectangle((x, .1), 3.0, 2.4, fc="white", ec=NAVY, lw=.9))
    ax.plot([x, x + 3.0], [1.85, 1.85], color=NAVY, lw=.9)
    ax.text(x + .15, 2.17, title, va="center", fontweight="bold", fontsize=9)
    ax.text(x + .15, 1.0, body, va="center", fontsize=8, color=SLATE, linespacing=1.5)
for a, b, lab in [(4.0, 3.0, "1 : 7"), (7.0, 8.0, "1 : many")]:
    ax.annotate("", xy=(b, 1.2), xytext=(a, 1.2), arrowprops=dict(arrowstyle="-|>", color=SLATE, lw=.9))
    ax.text((a + b) / 2, 1.38, lab, ha="center", fontsize=7.5, color=SLATE)
save(fig, "er")

json.dump(facts, open(OUT + "facts_v3.json", "w"), indent=1, default=float)
print("v3 charts written:", sorted(os.listdir(OUT)))
