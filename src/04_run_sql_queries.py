"""
Step 4B Script: Execute all 10 SQL Queries against irdai_insurance.db.

Parses sql/analysis_queries.sql, runs each named query against SQLite,
saves every output table to reports/sql_outputs/<query_name>.csv, and
prints clean previews so we can verify every answer directly.
"""

from pathlib import Path
import re
import sqlite3
import pandas as pd

BASE_DIR = Path(__file__).resolve().parent.parent
DB_PATH = BASE_DIR / "irdai_insurance.db"
SQL_PATH = BASE_DIR / "sql" / "analysis_queries.sql"
OUT_DIR = BASE_DIR / "reports" / "sql_outputs"
OUT_DIR.mkdir(parents=True, exist_ok=True)


def parse_named_queries(sql_text: str):
    """Split sql file by '-- @name: <name>' markers."""
    pattern = re.compile(r"--\s*@name:\s*([A-Za-z0-9_]+)\s*\n(.*?)(?=(?:--\s*@name:)|\Z)", re.DOTALL)
    return [(m.group(1).strip(), m.group(2).strip()) for m in pattern.finditer(sql_text)]


def main():
    sql_text = SQL_PATH.read_text(encoding="utf-8")
    queries = parse_named_queries(sql_text)
    print(f"Found {len(queries)} named SQL queries.")

    conn = sqlite3.connect(DB_PATH)
    try:
        for qname, qsql in queries:
            df = pd.read_sql_query(qsql, conn)
            out_file = OUT_DIR / f"{qname}.csv"
            df.to_csv(out_file, index=False)
            print(f"\n=== {qname} ({len(df)} rows) ===")
            print(df.head(8).to_string(index=False))
    finally:
        conn.close()


if __name__ == "__main__":
    main()
