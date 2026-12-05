"""Builds QC_CX_Benchmark_Report_v3.html: the report as fixed A4 pages (print to PDF from Chrome, margins none).
Run from the project folder after python report/make_charts_v3.py:  python report/build_report_html.py"""
import json

F = json.load(open("report/v3/facts_v3.json"))
P = ["Blinkit", "Zepto", "Swiggy Instamart", "Flipkart Minutes"]
n = F["nps"]
QUOTES = {"Blinkit": "The final bill felt expensive after delivery and handling charges were added.",
          "Zepto": "Support eventually resolved my question, but the refund updates were unclear.",
          "Swiggy Instamart": "Several usual products were out of stock when I tried to order.",
          "Flipkart Minutes": "The ETA kept moving and the order came much later than expected."}
SOURCE = f"Source: simulated quick-commerce survey, n = 600 (150 per platform), {F['cities']} cities, 1 Oct – 3 Dec 2026."


def sign(x):
    x = round(x)
    return f"+{x}" if x > 0 else (f"−{abs(x)}" if x < 0 else "0")


def pct(x):
    return f"{round(x)}%"


def fix(p):
    return [t for t, v in F["label"][p].items() if v == "FIX FIRST"]


def table(head, rows, cls="", align=""):
    a = list(align) if align else ["l"] * len(head)
    th = "".join(f'<th class="{a[i]}">{h}</th>' for i, h in enumerate(head))
    tr = "".join("<tr>" + "".join(f'<td class="{a[i]}">{c}</td>' for i, c in enumerate(r)) + "</tr>" for r in rows)
    return f'<table class="t {cls}"><thead><tr>{th}</tr></thead><tbody>{tr}</tbody></table>'


PAGE_NO = [0]


def page(kicker, title, body, cls=""):
    PAGE_NO[0] += 1
    k = f'<div class="kicker">{kicker}</div>' if kicker else ""
    h = f"<h1>{title}</h1>" if title else ""
    return f"""<section class="page {cls}">{k}{h}<div class="content">{body}</div>
<footer><span class="pn">{PAGE_NO[0]:02d}</span></footer></section>"""


def exhibit(num, title, img, note="", grow=False):
    return f"""<figure class="exhibit{' grow' if grow else ''}"><figcaption><span class="exn">Exhibit {num}</span>{title}</figcaption>
<img src="report/v3/{img}.png" alt="{title}">{f'<p class="note">{note}</p>' if note else ''}</figure>"""


def sowhat(text):
    return f'<div class="sowhat"><span>So what…</span><p>{text}</p></div>'


def src(extra=""):
    return ""


pages = []

# ------------------------------------------------------------------ COVER
bars = "".join(f"""<div class="cstat"><div class="cnum{' neg' if p == 'Flipkart Minutes' else ''}">{sign(n[p]['nps'])}</div>
<div class="cname">{p}</div><div class="cbar"><i class="d" style="width:{n[p]['det']:.1f}%"></i><i class="p" style="width:{n[p]['pas']:.1f}%"></i><i class="r" style="width:{n[p]['pro']:.1f}%"></i></div>
<div class="csub">NPS ± {round(n[p]['moe'])}</div></div>""" for p in P)
contents = "".join(f'<li><b>{k}</b>{v}</li>' for k, v in [("01", "Executive summary"), ("02", "Methodology"),
    ("03", "General customer perception"), ("04", "Perception drivers"), ("05", "Benchmarking"),
    ("06", "Recommendations"), ("07", "Appendix")])
PAGE_NO[0] += 1
pages.append(f"""<section class="page cover">
<div class="cover-top"><div class="kicker">Customer experience &nbsp;|&nbsp; India, December 2026</div>
<h1 class="ctitle">Quick Commerce<br><em>Customer experience benchmark</em></h1>
<p class="csubtitle">Where Quick Commerce platforms differ and their initial areas for improvement.</p></div>
<div class="cover-band"><div class="band-label">Platform Net Promoter Score <span>Detractors · Passives · Promoters</span></div><div class="cstats">{bars}</div></div>
<div class="cover-foot"><div><div class="label">Table of contents</div><ol class="toc">{contents}</ol></div>
<div class="byline"><div class="label">Prepared by</div><p class="who">Aryan Agarwal</p></div></div>
</section>""")

# ------------------------------------------------------------------ 01 EXEC SUMMARY
det_fees = F["comp"]["Pricing and Fees"]["Detractor"]
rows = [[f"<b>{p}</b>", f'<b class="{"neg" if p == "Flipkart Minutes" else ""}">{sign(n[p]["nps"])}</b>', f"±{round(n[p]['moe'])}",
         pct(n[p]["pro"]), pct(n[p]["det"]),
         f'<span class="neg">{" and ".join(fix(p))}</span>' if fix(p) else '<span class="mute">None – maintain leadership</span>'] for p in P]
findings = [
    ("1", "Only Flipkart Minutes is undeniably lagging",
     f"It has an NPS of {sign(n['Flipkart Minutes']['nps'])}, over 20 points lower than both Blinkit and Zepto. One in three of its customers are detractors. Other variations fall within the margin of error."),
    ("2", "Fulfilment is more influential than price in determining whether someone is a promoter or detractor",
     f"Promoters score delivery {F['gap']['Delivery']:.2f} points higher than detractors. They also score order accuracy ({F['gap']['Order Accuracy']:.2f}) and customer support ({F['gap']['Customer Support']:.2f}) higher. Price has the smallest promoter/detractor score differential ({F['gap']['Pricing and Fees']:.2f}). This is consistent with the weighting given to each factor during simulation (see Appendix B)."),
    ("3", "Each platform has a different area for improvement",
     "Zepto – Customer Support. Swiggy Instamart – Product Availability. Flipkart Minutes – Delivery and Order Accuracy. Blinkit’s area for improvement (price) is not a high influence factor.")]
fhtml = "".join(f'<div class="finding"><div class="fnum">{a}</div><h3>{b}</h3><p>{c}</p></div>' for a, b, c in findings)
hyp = table(["Hypothesis", "Verdict", "Evidence"], [
    ["<b>H1</b>&nbsp; Detractors predominantly cite post-order issues", '<b>YES</b>', "Top 3 areas for detractor concern: order accuracy, delivery and customer support."],
    ["<b>H2</b>&nbsp; Promoters predominantly recognise good delivery speed", '<b>YES</b>', f"Delivery was most frequently positively mentioned ({F['praise']['Delivery']} times)."],
    ["<b>H3</b>&nbsp; Costs are an issue but rarely lead to detractors", '<b class="mute">PARTLY</b>', f"Whilst the smallest promoter/detractor differential and most common passive concern, {det_fees}/{F['det_total']} ({pct(det_fees / F['det_total'] * 100)}) detractors also cite costs."]],
    "hyp")
pages.append(page("01 &nbsp; Executive summary",
    "Flipkart Minutes lags and each platform has its own area for improvement",
    f"""<p class="lede">With 600 simulated customers, the general NPS is <b>{sign(F['nps_all'])}</b>. Within the simulation, factors relating to ‘fulfilment’ are more influential in distinguishing between promoters and detractors than is price. Each platform also has a different area of underperformance. Common industry guidance would not recognise these different areas so individual areas for improvement are required for each platform.</p>
<div class="block"><div class="label">Scorecard</div>{table(["Platform", "NPS", "95% interval", "Promoters", "Detractors", "Area for improvement"], rows, "", "lrrrrl")}</div>
<div class="block"><div class="label">Key observations</div><div class="findings">{fhtml}</div></div>
<div class="block"><div class="label">Hypotheses</div>{hyp}</div>
{sowhat("Each platform should test improvements to their specific area for improvement and continue to maintain their strong areas (see section 06).")}"""))

# ------------------------------------------------------------------ 02 METHOD
steps = [("Generate sample", f"150 simulated people analysed per platform (evenly distributed, not reflective of market share). {F['cities']} cities."),
         ("Conduct survey", "Customers rate from 0–10 how likely they would recommend the platform. They also score 7 factors on a 1–5 scale. Open text and customer details are also gathered."),
         ("Quality assurance", "Data validated, categories and text harmonised. All QA undertaken was recorded."),
         ("Categorise", "Each sentence of text is labelled according to relevant factor and whether it is positive or negative using keyword recognition."),
         ("Analyse", "Pivot tables in Excel, SQL table queries (relating 3 inter-linked tables) and a Tableau dashboard are used for analysis.")]
shtml = "".join(f'<div class="step"><div class="snum">{i + 1}</div><h3>{a}</h3><p>{b}</p></div>' for i, (a, b) in enumerate(steps))
scale = """<div class="scale"><div class="seg d"><b>0–6</b>Detractors</div><div class="seg p"><b>7–8</b>Passives</div><div class="seg r"><b>9–10</b>Promoters</div></div>"""
pages.append(page("02 &nbsp; Methodology",
    "Responses from 600 simulated people were analysed for 4 platforms and 7 factors to answer 3 questions",
    f"""<div class="block"><div class="label">Questions</div>{table(["Question", "How it is measured", "Section"], [
        ["How loyal is the customer base for each platform?", "Net Promoter Score (with 95% margin of error). NPS also analysed by customer group", "03"],
        ["What distinguishes promoters from detractors?", "Scoring of 7 factors. Promoter and detractor scores for each factor. Thematic analysis", "04 and 05"],
        ["What should each platform improve?", "Matrix analysing the promoter/detractor differential and each platform’s position relative to the mean", "06"]], "", "llr")}</div>
<div class="block"><div class="label">Five steps between 1st October and 3rd December 2026</div><div class="steps">{shtml}</div></div>
<div class="block two"><div><div class="label">Interpreting NPS</div>{scale}
<p class="body">NPS is equal to (% promoters − % detractors). It can range from −100 to +100. As 150 responses were analysed per platform, each has an NPS margin of error of around ±12. Therefore, there needs to be a score differential of around <b>18 points</b> between 2 platforms for this to be evident.</p></div>
<div><div class="label">Factors analysed</div><ol class="tps"><li>Delivery</li><li>Product availability</li><li>Product quality</li><li>Costs</li><li>App</li><li>Order accuracy</li><li>Customer support</li></ol></div></div>
<div class="block"><div class="label">Methodology constraints</div><ul class="lims">
<li><b>Actual customers were not surveyed.</b> Data was produced based on the simulation’s assumptions (see Appendix B). Demonstrating that these results can be achieved proves the methodology is sound even though it does not indicate how the actual businesses operate.</li>
<li><b>As the text to be analysed was from a pre-set list of sentences,</b> the categorisation was much more accurate than would have been the case had real text been analysed.</li>
<li><b>Relationships not causation.</b> All recommendations are hypotheses which can be tested.</li></ul></div>"""))

# ------------------------------------------------------------------ 03 PERCEPTION
seg = F["segments"][0]
pages.append(page("03 &nbsp; General customer perception",
    "Blinkit and Zepto have the highest NPS. Flipkart Minutes has a high proportion of detractors.",
    f"""{exhibit(1, "Proportion of detractors, passives and promoters and NPS (with 95% interval)", "nps")}
{sowhat(f"Although Flipkart Minutes does not have a low proportion of promoters ({pct(n['Flipkart Minutes']['pro'])}, similar to Swiggy Instamart’s {pct(n['Swiggy Instamart']['pro'])}), it has a low NPS due to its high detractor proportion ({pct(n['Flipkart Minutes']['det'])}). Only Flipkart Minutes is evidently lagging.")}
<h2>Whilst customer loyalty is important, how often someone orders is a far greater determinant of NPS.</h2>
{exhibit(2, "NPS differential between highest and lowest scoring sub-groups within each customer attribute", "segments",
    "Note: Sub-groups with &lt;30 members were omitted. Although loyal customers may just order more frequently, this is purely a relationship.")}
{sowhat(f"High frequency users (13+ orders per month) have an NPS of {sign(seg['hi_v'])}. Low frequency users (1–4 orders) have an NPS of {sign(seg['lo_v'])}. City, gender and age affect NPS but by 10 points or less.")}"""))

# ------------------------------------------------------------------ 04 DRIVERS
pages.append(page("04 &nbsp; Perception drivers",
    "Delivery, order accuracy and customer support most strongly distinguish promoters and detractors.",
    f"""{exhibit(3, "Average promoter and detractor scores for each factor (all platforms)", "gap")}
{sowhat("The most important factors occur after payment has been made. Customers want their order to arrive promptly and correctly and for problems to be rectified.")}
<h2>Although many customers mention costs, generally it is passives who do so. Delivery receives the most positive mention.</h2>
{exhibit(4, "Number of negative and positive comments for each factor", "praise")}
{sowhat(f"Detractors cited fulfilment as their greatest concern. Of the {det_fees + F['comp']['Pricing and Fees']['Passive']} negative cost-related comments, only {det_fees} were from detractors. Promoters made no negative comments.")}"""))

# ------------------------------------------------------------------ 05 BENCHMARK (a)
def ranked(p):
    return sorted(((k, F["avg"][p][k] - F["allavg"][k]) for k in F["allavg"]), key=lambda x: x[1])


bw = [[f"<b>{p}</b>", ranked(p)[0][0], f'<b class="neg">{ranked(p)[0][1]:.2f}</b>'.replace("-", "−"), ranked(p)[-1][0], f"+{ranked(p)[-1][1]:.2f}"] for p in P]
pages.append(page("05 &nbsp; Benchmarking",
    "Each platform has one or two main areas for improvement.",
    f"""{exhibit(5, "Average scores (scale 1–5). Red = below, green = above the mean for all platforms. Bold = differential &gt; 0.30.", "heatmap")}
<div class="block"><div class="label">Lowest and highest scoring factor for each platform</div>{table(["Platform", "Area for improvement", "Differential", "Area for maintaining", "Differential"], bw, "", "llrlr")}</div>
<div class="callouts">{''.join(f'<div class="co"><div class="co-n neg">{ranked(p)[0][1]:+.2f}</div><div class="co-t"><b>{p}</b><br>{ranked(p)[0][0]}</div></div>' for p in P).replace('-0', '−0')}</div>
{sowhat("No platform is poor across the board. Instead, each has only one or two areas where it scores well below the mean.")}"""))

# ------------------------------------------------------------------ 05 BENCHMARK (b)
QUOTES = {"Blinkit": "I felt the final charge was high when delivery and handling costs were added on.",
          "Zepto": "Whilst customer support did eventually answer my query, I found the refund information unclear.",
          "Swiggy Instamart": "Common items were not available for purchase.",
          "Flipkart Minutes": "The estimated time of arrival frequently changed and my order arrived significantly later than anticipated."}
qc = ""
for p in P:
    tp = max(F["comp_p"][p].items(), key=lambda x: x[1])
    qc += f'<div class="quote"><div class="qmark">“</div><p>{QUOTES[p]}</p><div class="qwho"><b>{p}</b><span>{tp[0]} – {tp[1]} comments</span></div></div>'
pages.append(page("05 &nbsp; Benchmarking",
    "Customer comments reveal that each platform’s most commonly raised concern is different.",
    f"""{exhibit(6, "Number of negative comments relating to each factor", "themes")}
<div class="block"><div class="label">Most commonly raised concern (as stated by customers)</div><div class="quotes">{qc}</div></div>
{sowhat("Each platform’s most commonly raised concern is related to its area for improvement. As both the comments and scores are drawn from the same simulation, this alignment is therefore not independent verification.")}"""))

# ------------------------------------------------------------------ 06 RECOMMENDATIONS
order = list(F["gap"].keys())


def cell(lab):
    return {"FIX FIRST": '<span class="tag fix">Fix first</span>', "PROTECT": '<span class="tag pro">Protect</span>'}.get(lab, f'<span class="mute">{lab}</span>')


prio = table(["Factor (importance)"] + P, [[f'<b>{t}</b>' if i < 4 else f'<span class="mute">{t}</span>'] + [cell(F["label"][p][t]) for p in P]
                                           for i, t in enumerate(order)], "prio", "lcccc")
w = F["whatif"]
recs = table(["Platform", "Area for improvement", "Test", "Areas to maintain", "NPS current → ceiling"], [
    ["<b>Flipkart Minutes</b>", '<b class="neg">Delivery and order accuracy</b>', "Accurate time of arrival. Pre-dispatch checking of pick and pack.", "Availability, support", f"<b>{sign(n['Flipkart Minutes']['nps'])} → {sign(w['Flipkart Minutes']['new'])}</b>"],
    ["<b>Zepto</b>", '<b class="neg">Customer Support</b>', "Automated refund information and expedited human contact.", "Delivery, availability, accuracy", f"<b>{sign(n['Zepto']['nps'])} → {sign(w['Zepto']['new'])}</b>"],
    ["<b>Swiggy Instamart</b>", '<b class="neg">Product Availability</b>', "Real-time product availability and suggested alternatives displayed prior to checkout.", "Delivery, accuracy, support", f"<b>{sign(n['Swiggy Instamart']['nps'])} → {sign(w['Swiggy Instamart']['new'])}</b>"],
    ["<b>Blinkit</b>", '<span class="mute">–</span>', "Display of full costs earlier, at the basket stage.", "All 4 high differential factors", f"<b>{sign(n['Blinkit']['nps'])}</b> (maintain)"]], "recs", "llllr")
pages.append(page("06 &nbsp; Recommendations",
    "Platforms should each address their own area for improvement and not implement a generic improvement programme.",
    f"""<div class="block"><div class="label">Exhibit 7 &nbsp; Prioritisation matrix showing importance (promoter/detractor differential) and platform position relative to the mean</div>{prio}
<p class="note"><b>Fix first</b> – large differential and below mean. &nbsp;<b>Protect</b> – large differential and at or above mean.</p></div>
<div class="block"><div class="label">Exhibit 8 &nbsp; Areas for testing and the maximum potential NPS impact</div>{recs}
<p class="note">Ceiling = NPS if those complaining about a platform’s area for improvement became passives. This is an upper limit figure and not a prediction.</p></div>
{sowhat("Initially target Flipkart Minutes. Not only does it have the highest number of detractors, but also the greatest proportion of these concern its area(s) for improvement.")}
<div class="block"><div class="label">Actions required</div><div class="steps three">
<div class="step"><div class="snum">1</div><h3>Administer survey</h3><p>Survey (Appendix A) administered to real users of all 4 platforms.</p></div>
<div class="step"><div class="snum">2</div><h3>Quality assure categorisation</h3><p>Manual QA of some categorised text undertaken prior to using thematic data.</p></div>
<div class="step"><div class="snum">3</div><h3>Test and roll out</h3><p>Conduct controlled tests of each platform’s area for improvement. Monitor NPS for the test group.</p></div></div></div>"""))

# ------------------------------------------------------------------ 07 APPENDIX
pages.append(page("07 &nbsp; Appendix", "Survey and simulation assumptions",
    f"""<div class="block"><div class="label">A &nbsp; Survey (designed not administered)</div>{table(["#", "Question", "Answer"], [
        ["1", "In the last 30 days have you used any quick commerce app?", "Yes / No"],
        ["2", "Which is your main app?", "One of 4"],
        ["3", "How likely would you be to recommend this to a friend or colleague?", "0–10"],
        ["4–10", "Deliveries, availability, quality, costs, app, order accuracy and customer support. Score each from 1–5.", "1–5 each"],
        ["11", "Please state what you liked or would like to see improved.", "Open text"],
        ["12", "City of residence, age, gender, occupation and income bracket", "Categories"],
        ["13", "Number of monthly orders, number of months as a user, main use of app and price sensitivity", "Numbers and/or categories"]])}</div>
<div class="block"><div class="label">B &nbsp; Simulation assumptions</div>{table(["Parameter", "Value"], [
        ["Performance<br><span class='mute'>Base score 3.9</span>", "Zepto – delivery (+0.5), customer support (−0.7). Blinkit – product availability (+0.5), pricing (−0.7). Instamart – pricing (+0.4), product availability (−0.6). Flipkart Minutes – pricing (+0.4), delivery (−0.7), order accuracy (−0.5)."],
        ["Scoring formula", "(2.5 × weighted score − 1.5) + random element (standard deviation 1). Result constrained to 0–10."]])}</div>
{exhibit(9, "Weightings attributed to each factor for scoring", "weights")}"""))

pages.append(page("07 &nbsp; Appendix", "Classification, data and calculation methods",
    f"""<div class="block two"><div><div class="label">C &nbsp; Categorisation</div><ul class="lims">
<li>Each sentence is labelled with one of 7 factor themes using keywords.</li>
<li>Negative words and/or declining language indicate a negative comment. Positive language indicates a positive comment.</li>
<li>Sentiment = number of positive sentences − number of negative sentences.</li></ul></div>
<div><div class="label">Example</div><div class="example"><p>“The ETA kept moving and the order came much later than expected.”</p>
<div class="ex-row"><span>Theme correlation</span><b>‘Estimated time of arrival’, ‘order … later’ → Delivery</b></div><div class="ex-row"><span>Sentiment indicator</span><b>‘Later’ → Negative</b></div><div class="ex-row"><span>Sentence sentiment</span><b>−1</b></div></div></div></div>
<div class="block"><div class="label">D &nbsp; Data structure</div><p class="body" style="margin:0 0 3mm">Three tables combined using a common respondent_id field.</p><img class="er" src="report/v3/er.png" alt="Data structure"></div>
<div class="block"><div class="label">E &nbsp; Calculations</div><div class="formulas">
<div><span>NPS</span><b>Percentage promoters minus percentage detractors</b></div>
<div><span>95% margin of error</span><b>1.96 × √[(P + D − (P − D)²) ÷ n] × 100</b></div>
<div><span>Promoter/detractor differential</span><b>Average promoter factor score − average detractor factor score</b></div>
<div><span>NPS ceiling</span><b>NPS + ((number of detractors complaining about a platform’s area for improvement ÷ n) × 100)</b></div></div></div>"""))


CSS = """
:root{--navy:#0B1F3A;--blue:#2F6FDE;--slate:#5B6575;--grey:#A7AFBC;--light:#E3E7ED;--paper:#FFFFFF;--tint:#F4F6F9;--red:#B83A30;--green:#2E7D4F}
*{box-sizing:border-box}
html,body{margin:0;background:#D9DDE4;color:#1F2633;font-family:Inter,Arial,sans-serif;font-size:9.4pt;line-height:1.45;-webkit-print-color-adjust:exact;print-color-adjust:exact}
@page{size:A4;margin:0}
.page{width:210mm;height:297mm;margin:10mm auto;background:var(--paper);padding:15mm 17mm 9mm;display:flex;flex-direction:column;overflow:hidden;box-shadow:0 2px 14px rgba(11,31,58,.18)}
@media print{html,body{background:none}.page{margin:0;box-shadow:none;break-after:page}}
.content{flex:1;display:flex;flex-direction:column;justify-content:space-between;min-height:0}
.kicker{font-size:7.6pt;font-weight:700;letter-spacing:.14em;text-transform:uppercase;color:var(--blue);margin-bottom:2.5mm}
h1{font-family:'Source Serif 4',Georgia,serif;font-weight:600;font-size:24pt;line-height:1.12;color:var(--navy);margin:0 0 5mm;letter-spacing:-.01em;max-width:176mm}
h2{font-family:'Source Serif 4',Georgia,serif;font-weight:600;font-size:15pt;line-height:1.2;color:var(--navy);margin:6mm 0 3mm;padding-top:4mm;border-top:1px solid var(--light)}
h3{margin:0 0 1mm;font-size:9.4pt;color:var(--navy)}
.lede{font-size:10.2pt;line-height:1.45;color:#2B3445;margin:0 0 4mm}
.body{margin:1.5mm 0 0}
.label{font-size:7.3pt;font-weight:700;letter-spacing:.1em;text-transform:uppercase;color:var(--slate);border-bottom:1.3px solid var(--navy);padding-bottom:1.3mm;margin-bottom:2.5mm}
.block{margin-bottom:4.4mm}
.two{display:grid;grid-template-columns:1fr 1fr;gap:8mm}
.push{display:none}
.mute{color:var(--slate)}.neg{color:var(--red)}
.exhibit{margin:0 0 2mm}
.exhibit figcaption{font-weight:700;color:var(--navy);font-size:9pt;border-bottom:1.3px solid var(--navy);padding-bottom:1.3mm;margin-bottom:2.5mm}
.exn{font-size:7.3pt;letter-spacing:.1em;text-transform:uppercase;color:var(--blue);margin-right:3mm}
.exhibit img{width:100%;display:block}
.exhibit.grow{flex:1;display:flex;flex-direction:column;min-height:0}
.exhibit.grow img{flex:1;min-height:0;object-fit:contain;object-position:left top}
.note{font-size:7.4pt;color:var(--slate);margin:1.5mm 0 0;line-height:1.4}
.src{font-size:7pt;color:var(--slate);margin:2mm 0 0}
.sowhat{display:grid;grid-template-columns:20mm 1fr;gap:3mm;border-top:2px solid var(--navy);background:var(--tint);padding:3mm 4mm;margin:2mm 0 1mm}
.sowhat span{font-size:7.3pt;font-weight:700;letter-spacing:.1em;text-transform:uppercase;color:var(--blue);padding-top:.6mm}
.sowhat p{margin:0;font-weight:600;color:var(--navy);font-size:9.8pt;line-height:1.4}
.t{width:100%;border-collapse:collapse;font-size:8.4pt}
.t th{font-size:7.1pt;letter-spacing:.06em;text-transform:uppercase;color:var(--slate);font-weight:700;padding:1.2mm 2mm;border-bottom:1.3px solid var(--navy);text-align:left}
.t td{padding:1.9mm 2mm;border-bottom:.6px solid var(--light);vertical-align:top}
.t tr:last-child td{border-bottom:1.3px solid var(--navy)}
.t .r{text-align:right;font-variant-numeric:tabular-nums}.t .c{text-align:center}
.t td:first-child,.t th:first-child{padding-left:0}.t td:last-child,.t th:last-child{padding-right:0}
.findings{display:grid;grid-template-columns:repeat(3,1fr);gap:6mm}
.finding{border-top:3px solid var(--navy);padding-top:2.5mm}
.finding:first-child{border-color:var(--red)}
.fnum{font-family:'Source Serif 4',Georgia,serif;font-size:22pt;font-weight:600;color:var(--blue);line-height:1;margin-bottom:1.5mm}
.finding p{margin:0;font-size:8.2pt;line-height:1.38;color:#2B3445}
.steps{display:grid;grid-template-columns:repeat(5,1fr);gap:4mm}.steps.three{grid-template-columns:repeat(3,1fr)}
.step{border-top:3px solid var(--navy);padding-top:2.5mm}
.snum{font-family:'Source Serif 4',Georgia,serif;font-size:18pt;font-weight:600;color:var(--blue);line-height:1;margin-bottom:1.5mm}
.step p{margin:0;font-size:8.3pt;color:#2B3445}
.scale{display:grid;grid-template-columns:7fr 2fr 2fr;height:13mm;margin-bottom:2mm;font-size:7.6pt}
.seg{padding:1.5mm 2mm;color:#fff}.seg b{display:block;font-size:10pt}.seg.d{background:var(--red)}.seg.p{background:var(--light);color:var(--navy)}.seg.r{background:var(--navy)}
.tps{margin:0;padding-left:5mm;columns:1}.tps li{padding:.8mm 0;border-bottom:.6px solid var(--light)}
.lims{margin:0;padding-left:4.5mm}.lims li{margin-bottom:1.8mm}
.callouts{display:grid;grid-template-columns:repeat(4,1fr);gap:4mm;margin:0 0 4mm}
.co{display:flex;gap:2.5mm;align-items:center;border-left:3px solid var(--red);padding-left:2.5mm}
.co-n{font-family:'Source Serif 4',Georgia,serif;font-size:19pt;font-weight:600}
.co-t{font-size:7.8pt;line-height:1.3}
.quotes{display:grid;grid-template-columns:1fr 1fr;gap:4mm}
.quote{background:var(--tint);padding:4mm 5mm 4.5mm;min-height:34mm;position:relative;display:flex;flex-direction:column}
.qmark{font-family:'Source Serif 4',Georgia,serif;font-size:30pt;line-height:.8;color:var(--blue);height:6mm}
.quote p{font-family:'Source Serif 4',Georgia,serif;font-size:12.5pt;line-height:1.35;color:var(--navy);margin:0 0 3mm;flex:1}
.qwho{display:flex;justify-content:space-between;font-size:7.6pt;border-top:.6px solid var(--grey);padding-top:1.5mm}.qwho span{color:var(--slate)}
.tag{display:inline-block;padding:.6mm 2.4mm;font-weight:700;font-size:7.8pt}
.tag.fix{background:var(--red);color:#fff}.tag.pro{color:var(--navy);border:1px solid var(--navy)}
.prio td{padding:1.1mm 2mm}
.example{background:var(--tint);padding:3mm 4mm}.example p{font-family:'Source Serif 4',Georgia,serif;font-size:10.5pt;color:var(--navy);margin:0 0 2mm}
.ex-row{display:flex;justify-content:space-between;border-top:.6px solid var(--grey);padding:1.2mm 0;font-size:8pt}.ex-row span{color:var(--slate)}
.er{width:100%;margin:0 0 3mm}
.formulas{display:grid;grid-template-columns:1fr 1fr;gap:2.5mm 8mm}.formulas div{border-bottom:.6px solid var(--light);padding-bottom:1.5mm}
.formulas span{display:block;font-size:7.3pt;color:var(--slate);text-transform:uppercase;letter-spacing:.06em}.formulas b{color:var(--navy);font-weight:600}
footer{display:flex;gap:6mm;padding-top:2mm;margin-top:3mm;font-size:6.9pt;color:var(--slate)}
footer .pn{margin-left:auto;font-weight:700;color:var(--navy)}
/* cover */
.cover{padding:0;}
.cover-top{padding:26mm 17mm 12mm}
.ctitle{font-size:44pt;line-height:1.02;margin:4mm 0 7mm;max-width:none}.ctitle em{font-style:italic;font-weight:400;color:var(--blue)}
.csubtitle{font-size:12.5pt;line-height:1.5;color:var(--slate);max-width:150mm;margin:0}
.cover-band{background:var(--navy);color:#fff;padding:9mm 17mm 11mm}
.band-label{font-size:7.4pt;letter-spacing:.14em;text-transform:uppercase;font-weight:700;color:#9FB8E8;margin-bottom:6mm;display:flex;justify-content:space-between}.band-label span{color:#7F8BA0;letter-spacing:.06em}
.cstats{display:grid;grid-template-columns:repeat(4,1fr);gap:7mm}
.cnum{font-family:'Source Serif 4',Georgia,serif;font-size:40pt;font-weight:600;line-height:1}.cnum.neg{color:#F08A80}
.cname{font-weight:700;font-size:9.5pt;margin:2mm 0 2.5mm}
.cbar{display:flex;height:2.6mm}.cbar i{display:block}.cbar .d{background:#E06D62}.cbar .p{background:#55657F}.cbar .r{background:#fff}
.csub{font-size:7.4pt;color:#9AA6BA;margin-top:2mm}
.cover-foot{flex:1;display:grid;grid-template-columns:1fr 1fr;gap:12mm;padding:12mm 17mm 14mm}
.toc{list-style:none;margin:0;padding:0}.toc li{display:flex;gap:5mm;padding:2mm 0;border-bottom:.6px solid var(--light);font-size:10pt;color:var(--navy)}.toc b{color:var(--blue);width:7mm}
.byline{display:flex;flex-direction:column}.byline p{margin:0 0 2mm;color:var(--slate)}.who{font-family:'Source Serif 4',Georgia,serif;font-size:16pt;color:var(--navy)!important;font-weight:600}
.disc{margin-top:auto!important;font-size:7.6pt;border-top:.6px solid var(--light);padding-top:2.5mm}
"""

html = f"""<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>Quick Commerce CX Benchmark</title>
<link rel="preconnect" href="https://fonts.googleapis.com"><link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;600;700&family=Source+Serif+4:ital,opsz,wght@0,8..60,400;0,8..60,600;1,8..60,400&display=swap" rel="stylesheet">
<style>{CSS}</style></head><body>
{''.join(pages)}
</body></html>"""
open("QC_CX_Benchmark_Report_v3.html", "w", encoding="utf-8").write(html)
print("saved QC_CX_Benchmark_Report_v3.html,", len(pages), "pages")
