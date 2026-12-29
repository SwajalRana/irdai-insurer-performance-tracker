"""
Step 4A Script: Build Normalized SQLite Database (irdai_insurance.db).

Loads our 8 clean CSV tables into a single relational SQLite database with
explicit primary keys, foreign keys, and helpful indexes.
"""

from pathlib import Path
import sqlite3
import pandas as pd

BASE_DIR = Path(__file__).resolve().parent.parent
CLEAN_DIR = BASE_DIR / "data" / "clean"
DB_PATH = BASE_DIR / "irdai_insurance.db"

SCHEMA_SQL = """
PRAGMA foreign_keys = ON;

DROP TABLE IF EXISTS fact_grievances;
DROP TABLE IF EXISTS fact_solvency;
DROP TABLE IF EXISTS fact_nonlife_underwriting;
DROP TABLE IF EXISTS fact_nonlife_premium;
DROP TABLE IF EXISTS fact_life_persistency;
DROP TABLE IF EXISTS fact_life_death_claims;
DROP TABLE IF EXISTS fact_life_premium;
DROP TABLE IF EXISTS dim_insurer;

CREATE TABLE dim_insurer (
    insurer_id TEXT PRIMARY KEY,
    canonical_name TEXT NOT NULL,
    segment TEXT NOT NULL,
    sector TEXT NOT NULL,
    status_note TEXT
);

CREATE TABLE fact_life_premium (
    insurer_id TEXT NOT NULL,
    fiscal_year TEXT NOT NULL,
    total_premium_cr REAL,
    new_business_premium_cr REAL,
    renewal_premium_cr REAL,
    PRIMARY KEY (insurer_id, fiscal_year),
    FOREIGN KEY (insurer_id) REFERENCES dim_insurer(insurer_id)
);

CREATE TABLE fact_life_death_claims (
    insurer_id TEXT NOT NULL,
    fiscal_year TEXT NOT NULL,
    pending_start_policies REAL,
    pending_start_cr REAL,
    intimated_policies REAL,
    intimated_cr REAL,
    total_claims_policies REAL,
    total_claims_cr REAL,
    paid_policies REAL,
    paid_cr REAL,
    repudiated_policies REAL,
    repudiated_cr REAL,
    rejected_policies REAL,
    rejected_cr REAL,
    unclaimed_policies REAL,
    unclaimed_cr REAL,
    pending_end_policies REAL,
    pending_end_cr REAL,
    PRIMARY KEY (insurer_id, fiscal_year),
    FOREIGN KEY (insurer_id) REFERENCES dim_insurer(insurer_id)
);

CREATE TABLE fact_life_persistency (
    insurer_id TEXT NOT NULL,
    fiscal_year TEXT NOT NULL,
    as_of_year INTEGER NOT NULL,
    persistency_13m_pct REAL,
    persistency_25m_pct REAL,
    persistency_37m_pct REAL,
    persistency_49m_pct REAL,
    persistency_61m_pct REAL,
    PRIMARY KEY (insurer_id, fiscal_year),
    FOREIGN KEY (insurer_id) REFERENCES dim_insurer(insurer_id)
);

CREATE TABLE fact_nonlife_premium (
    insurer_id TEXT NOT NULL,
    fiscal_year TEXT NOT NULL,
    gross_direct_premium_cr REAL,
    PRIMARY KEY (insurer_id, fiscal_year),
    FOREIGN KEY (insurer_id) REFERENCES dim_insurer(insurer_id)
);

CREATE TABLE fact_nonlife_underwriting (
    insurer_id TEXT NOT NULL,
    fiscal_year TEXT NOT NULL,
    net_earned_premium_cr REAL,
    claims_incurred_net_cr REAL,
    commission_and_expenses_cr REAL,
    premium_deficiency_cr REAL,
    underwriting_profit_loss_cr REAL,
    PRIMARY KEY (insurer_id, fiscal_year),
    FOREIGN KEY (insurer_id) REFERENCES dim_insurer(insurer_id)
);

CREATE TABLE fact_solvency (
    insurer_id TEXT NOT NULL,
    quarter_label TEXT NOT NULL,
    fiscal_year TEXT NOT NULL,
    is_fy_end INTEGER NOT NULL,
    solvency_ratio REAL NOT NULL,
    PRIMARY KEY (insurer_id, quarter_label),
    FOREIGN KEY (insurer_id) REFERENCES dim_insurer(insurer_id)
);

CREATE TABLE fact_grievances (
    insurer_id TEXT NOT NULL,
    fiscal_year TEXT NOT NULL,
    opening_balance REAL,
    reported_gross REAL,
    duplicate_complaints REAL,
    actual_complaints REAL,
    resolved REAL,
    closing_balance REAL,
    PRIMARY KEY (insurer_id, fiscal_year),
    FOREIGN KEY (insurer_id) REFERENCES dim_insurer(insurer_id)
);
"""


def main():
    if DB_PATH.exists():
        DB_PATH.unlink()

    conn = sqlite3.connect(DB_PATH)
    try:
        conn.executescript(SCHEMA_SQL)

        tables = [
            "dim_insurer",
            "fact_life_premium",
            "fact_life_death_claims",
            "fact_life_persistency",
            "fact_nonlife_premium",
            "fact_nonlife_underwriting",
            "fact_solvency",
            "fact_grievances",
        ]
        for tbl in tables:
            df = pd.read_csv(CLEAN_DIR / f"{tbl}.csv")
            df.to_sql(tbl, conn, if_exists="append", index=False)
            cnt = conn.execute(f"SELECT COUNT(*) FROM {tbl}").fetchone()[0]
            print(f"Loaded {tbl:26s}: {cnt:5d} rows")
        conn.commit()
    finally:
        conn.close()
    print(f"SQLite database ready at: {DB_PATH}")


if __name__ == "__main__":
    main()
