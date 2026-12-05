"""
Build sql/qc_cx.db from the cleaned CSV files.  SIMULATED DATA.

  1. Delete the old database and create the tables in schema.sql
  2. Load output/respondents_clean.csv  -> survey_responses
  3. Load output/journey_ratings.csv    -> journey_ratings
  4. Split comments into themed sentences -> feedback_themes

Run:  python sql/build_database.py
"""

import csv
import importlib.util
import sqlite3
import sys
from pathlib import Path

sys.dont_write_bytecode = True          # do not create __pycache__ in the project folder

SQL_DIR = Path(__file__).resolve().parent
PROJECT = SQL_DIR.parent
DB_FILE = SQL_DIR / "qc_cx.db"


def read_csv(name):
    """Read a CSV from output/. Empty cells become None (NULL in SQL)."""
    with open(PROJECT / "output" / name, newline="", encoding="utf-8-sig") as f:
        return [{k: (v if v != "" else None) for k, v in row.items()} for row in csv.DictReader(f)]


def load_classifier():
    """Import classify() from step 1. A normal import fails: the file name starts with a digit."""
    spec = importlib.util.spec_from_file_location("clean_step", PROJECT / "1_clean_and_classify.py")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)     # main() does not run, so no files are rewritten
    return module.classify


def insert(con, table, rows):
    """Insert dictionaries, using only the CSV columns that the table has."""
    columns = [c[1] for c in con.execute(f"PRAGMA table_info({table})")]
    names = ", ".join(columns)
    placeholders = ", ".join(":" + c for c in columns)
    con.executemany(f"INSERT INTO {table} ({names}) VALUES ({placeholders})", rows)


def theme_rows(respondents, classify):
    rows = []
    for r in respondents:
        if r["has_comment"] != "1":
            continue
        detail = classify(r["comment"], r["platform"], r["primary_use_case"])[4]
        for sentence_no, (sentence, theme, tone) in enumerate(detail, start=1):
            if theme:                   # skip sentences with no theme
                rows.append({"respondent_id": r["respondent_id"], "sentence_no": sentence_no,
                             "sentence": sentence, "theme": theme, "tone": tone})
    return rows


def main():
    respondents = read_csv("respondents_clean.csv")
    ratings = read_csv("journey_ratings.csv")
    themes = theme_rows(respondents, load_classifier())

    DB_FILE.unlink(missing_ok=True)     # always rebuild from scratch
    con = sqlite3.connect(DB_FILE)
    con.executescript((SQL_DIR / "schema.sql").read_text(encoding="utf-8"))
    con.execute("PRAGMA foreign_keys = ON")

    with con:                           # one transaction: all rows load, or none
        insert(con, "survey_responses", respondents)
        insert(con, "journey_ratings", ratings)
        insert(con, "feedback_themes", themes)

    for table in ("survey_responses", "journey_ratings", "feedback_themes"):
        print(f"{table:<18}{con.execute(f'SELECT COUNT(*) FROM {table}').fetchone()[0]:>6} rows")
    print("foreign key problems:", len(con.execute("PRAGMA foreign_key_check").fetchall()))
    con.close()


if __name__ == "__main__":
    main()
