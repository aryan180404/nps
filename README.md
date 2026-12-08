# Quick Commerce NPS Benchmark

Which 10-minute delivery app do customers love most, and why? A Net Promoter Score benchmark of **Blinkit, Zepto, Swiggy Instamart and Flipkart Minutes**, built end to end by Aryan Agarwal.

> **Simulated survey.** All 600 responses are simulated (synthetic, adjusted with stated assumptions in `scripts/0_adjust_dataset.py`), not collected from real customers. The NPS scores below demonstrate the analysis method and say nothing about the real apps.

**Live deck:** deploy `deck/` on Vercel · **Portfolio:** https://aryanagarwalsportfolio.vercel.app/

| NPS | Blinkit | Zepto | Swiggy Instamart | Flipkart Minutes |
|---|---|---|---|---|
| Score | +27 | +24 | +13 | +3 |
| Fix first | – | Customer support | Product availability | Delivery, order accuracy |

## How it was built

| Step | Tool | Output |
|---|---|---|
| 1. Survey | Questionnaire + Python | Simulated survey: 600 simulated responses, 150 per app, 15 cities |
| 2. Clean and classify | Python (pandas) | Cleaned data, comment themes and sentiment, quality report |
| 3. Analyse | Excel | Pivot tables and charts across 11 sheets |
| 4. Query | SQLite / SQL | 3 linked tables, 8 queries (see `sql/queries.sql`) |
| 5. Visualise | Tableau | Interactive dashboard with filters |
| 6. Report | Python + HTML | 10-page consulting-style PDF |

## What's inside

```
deck/      the project walkthrough (static HTML, open index.html or deploy on Vercel)
report/    QC_CX_Benchmark_Report.pdf and its source
excel/     QC_CX_Benchmark_Analysis.xlsx
tableau/   QC_CX_Dashboard.twbx (data packaged inside)
sql/       qc_cx.db, schema.sql, queries.sql, query_results.md
data/      cleaned CSVs
scripts/   the Python pipeline
```

## Deploy the deck on Vercel

1. Push this folder to GitHub.
2. In Vercel, import the repository and set **Root Directory** to `deck`.
3. Framework preset: **Other**. No build command. Deploy.
