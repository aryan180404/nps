"""
Run every query in queries.sql and write the results to query_results.md.  SIMULATED DATA.

Run:  python sql/run_queries.py      (after build_database.py)
"""

import math
import re
import sqlite3
from pathlib import Path

SQL_DIR = Path(__file__).resolve().parent
DB_FILE = SQL_DIR / "qc_cx.db"


def connect():
    if not DB_FILE.exists():
        raise SystemExit("qc_cx.db not found. Run build_database.py first.")
    con = sqlite3.connect(DB_FILE)
    try:
        con.execute("SELECT sqrt(4)")
    except sqlite3.OperationalError:    # some SQLite builds have no maths functions
        con.create_function("SQRT", 1, math.sqrt)
    return con


def read_queries():
    """Split queries.sql at each '-- @name:' line into (name, sql) pairs."""
    text = (SQL_DIR / "queries.sql").read_text(encoding="utf-8")
    blocks = re.split(r"^-- @name:", text, flags=re.MULTILINE)[1:]
    return [(b.split("\n", 1)[0].strip(), b.split("\n", 1)[1].strip()) for b in blocks]


def markdown_table(cursor):
    header = [c[0] for c in cursor.description]
    lines = ["| " + " | ".join(header) + " |", "|" + "---|" * len(header)]
    for row in cursor:
        lines.append("| " + " | ".join("" if v is None else str(v) for v in row) + " |")
    return "\n".join(lines)


def main():
    con = connect()
    queries = read_queries()
    output = ["# Query results (SIMULATED DATA)", "",
              "All figures come from simulated survey data. They are not real results for any company,",
              "and the patterns shown do not demonstrate causation.", ""]
    for name, sql in queries:
        output += [f"## {name}", "", markdown_table(con.execute(sql)), ""]
    con.close()
    (SQL_DIR / "query_results.md").write_text("\n".join(output), encoding="utf-8")
    print(f"Ran {len(queries)} queries -> query_results.md")


if __name__ == "__main__":
    main()
