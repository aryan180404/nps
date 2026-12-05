# Quick-commerce CX database (SIMULATED DATA)

A small SQLite database for an NPS portfolio project. **All data is simulated.** Platform names are used
for illustration only; nothing here is a real result about any company. The queries describe patterns in
the sample and **do not show causation**.

## Tables

| Table | One row per | Key |
|---|---|---|
| `survey_responses` | respondent (profile, platform, NPS, comment) | `respondent_id` |
| `journey_ratings` | respondent and touchpoint (rating 1-5) | `respondent_id`, `touchpoint` |
| `feedback_themes` | comment sentence that matched a theme | `respondent_id`, `sentence_no` |

```mermaid
erDiagram
    survey_responses ||--o{ journey_ratings : rates
    survey_responses ||--o{ feedback_themes : mentions
    survey_responses {
        TEXT respondent_id PK
        TEXT platform
        INTEGER nps_score
        TEXT nps_category
        TEXT sentiment
        TEXT comment
    }
    journey_ratings {
        TEXT respondent_id PK, FK
        TEXT touchpoint PK
        INTEGER rating
    }
    feedback_themes {
        TEXT respondent_id PK, FK
        INTEGER sentence_no PK
        TEXT sentence
        TEXT theme
        TEXT tone
    }
```

The diagram shows the main columns; `schema.sql` has the full list.

## How to run

From the project folder:

```
python sql/build_database.py
python sql/run_queries.py
```

The first needs `output/respondents_clean.csv`, `output/journey_ratings.csv` and
`1_clean_and_classify.py` (which imports `openpyxl`). It rebuilds `sql/qc_cx.db` from scratch.
The second writes `sql/query_results.md`.

## Notes

- Themes and tone come from the keyword rules in `1_clean_and_classify.py`, so they can misread a sentence.
- `sentence_no` is the position in the full comment, so numbers can skip where a sentence had no theme.
- `tone` allows `Neutral`, but no themed sentence in this data is Neutral.
- Product Availability and Product Quality both round to a 1.03 gap but fall on opposite sides of the
  median: compare the third decimal (Q3 shows it). Treat that split as fragile.
- Q1a uses `SQRT`. Some SQLite builds lack it; `run_queries.py` then supplies it from Python.
  In another SQLite tool without `SQRT`, Q1a will not run.
- The margin of error is a normal approximation for random sampling.
- Priority labels are a simple rule of thumb; a platform barely below average is still labelled weak.
