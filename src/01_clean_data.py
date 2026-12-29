"""
Step 1 & 2 ETL Script: Clean and Normalize Raw IRDAI Handbook Tables.

Reads messy Excel tables from data/raw/Part I.xlsx and Part II.xlsx,
fixes multi-row headers, removes interleaved % growth / % share rows,
standardizes insurer names via insurer_mapping.py, and outputs clean,
analysis-ready CSVs into data/clean/.
"""

from pathlib import Path
import re
import pandas as pd
import openpyxl

from insurer_mapping import build_dim_insurer, clean_raw_label, resolve_insurer

BASE_DIR = Path(__file__).resolve().parent.parent
RAW_DIR = BASE_DIR / "data" / "raw"
CLEAN_DIR = BASE_DIR / "data" / "clean"
CLEAN_DIR.mkdir(parents=True, exist_ok=True)

# Labels that are section dividers (skip them) vs total rows (save for validation)
SECTION_HEADERS = {
    "public sector",
    "private sector",
    "public sector insurers",
    "private sector insurers",
    "private insurers",
    "specialized insurers",
    "stand-alone health insurers",
    "reinsurer",
}

TOTAL_LABELS = {
    "public sector insurers total": "Public",
    "private sector total": "Private",
    "private sector insurers total": "Private",
    "specialized insurers total": "Specialized",
    "stand-alone health insurers total": "Stand-Alone Health",
    "grand total": "Grand Total",
}


def to_number(val):
    """Convert raw Excel cell values ('NA', '--', '-', '(11.17)', floats) into clean float or None."""
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if s in {"", "-", "--", "NA", "N.A.", "na", "NaN", "nil", "NIL"}:
        return None
    # Parentheses in accounting mean negative numbers, e.g. "(123.45)" -> -123.45
    if s.startswith("(") and s.endswith(")"):
        s = "-" + s[1:-1]
    s = s.replace(",", "").strip()
    try:
        return float(s)
    except ValueError:
        return None


def classify_row_label(col_a, col_b):
    """
    Decide if a spreadsheet row is:
      - 'insurer': an individual company row
      - 'total': an IRDAI published subtotal or grand total row
      - 'skip': empty row, interleaved % growth row, section header, or bottom footnote
    """
    if col_b is None or str(col_b).strip() == "":
        return "skip"
    label_clean = clean_raw_label(col_b).lower()
    if label_clean in SECTION_HEADERS:
        return "skip"
    if label_clean in TOTAL_LABELS:
        return "total"
    # Footnote lines typically start in col A without a valid insurer in col B, or start with Note/NA/etc.
    if isinstance(col_a, str) and any(
        col_a.strip().lower().startswith(p)
        for p in ("note", "*", "#", "^", "&", "@", "%", "$", "na ", "-- ", "1.", "2.", "3.", "information ")
    ):
        return "skip"
    if label_clean.startswith(("note", "information ", "figures in", "reclassification")):
        return "skip"
    return "insurer"


def parse_wide_year_table(ws, header_row, data_start_row, family, table_name, metric_name, totals_bucket):
    """
    Generic parser for wide annual tables (Tables 2, 3, and 40).
    Unpivots (melts) year columns into long format: (insurer_id, fiscal_year, value).
    """
    years = []
    for c in range(3, ws.max_column + 1):
        val = ws.cell(header_row, c).value
        if val is not None and re.match(r"^\d{4}-\d{2}$", str(val).strip()):
            years.append((c, str(val).strip()))

    records = []
    for r in range(data_start_row, ws.max_row + 1):
        col_a = ws.cell(r, 1).value
        col_b = ws.cell(r, 2).value
        kind = classify_row_label(col_a, col_b)
        if kind == "skip":
            continue

        if kind == "total":
            total_group = TOTAL_LABELS[clean_raw_label(col_b).lower()]
            for col_idx, fy in years:
                totals_bucket.append({
                    "table_name": table_name,
                    "metric": metric_name,
                    "sector_group": total_group,
                    "fiscal_year": fy,
                    "published_total": to_number(ws.cell(r, col_idx).value),
                })
        else:
            insurer_id = resolve_insurer(col_b, family)
            for col_idx, fy in years:
                records.append({
                    "insurer_id": insurer_id,
                    "fiscal_year": fy,
                    metric_name: to_number(ws.cell(r, col_idx).value),
                })
    return pd.DataFrame(records)


def clean_life_premium(wb1, totals_bucket):
    """Combine Table 2 (Total Premium) & Table 3 (New Business Premium) for Life Insurers."""
    df_total = parse_wide_year_table(
        wb1["2"], header_row=3, data_start_row=4, family="Life",
        table_name="Table 2", metric_name="total_premium_cr", totals_bucket=totals_bucket,
    )
    df_new = parse_wide_year_table(
        wb1["3"], header_row=3, data_start_row=4, family="Life",
        table_name="Table 3", metric_name="new_business_premium_cr", totals_bucket=totals_bucket,
    )
    df = df_total.merge(df_new, on=["insurer_id", "fiscal_year"], how="outer")
    df["renewal_premium_cr"] = df["total_premium_cr"] - df["new_business_premium_cr"]
    return df.sort_values(["fiscal_year", "insurer_id"]).reset_index(drop=True)


def clean_life_death_claims(wb1, totals_bucket):
    """
    Parse Table 15 (Individual Death Claims, 2021-22 to 2024-25).
    Important quirk: every insurer has TWO rows in Excel:
      - Row 1 (col_b populated): absolute No. of Policies and Benefit Amount (Rs Crore)
      - Row 2 (col_b empty): percentage of total claims -> we skip Row 2 and compute ratios cleanly in SQL!
    """
    ws = wb1["15"]
    year_blocks = [(3, "2021-22"), (23, "2022-23"), (43, "2023-24"), (63, "2024-25")]
    records = []

    for r in range(6, ws.max_row + 1):
        col_a = ws.cell(r, 1).value
        col_b = ws.cell(r, 2).value
        kind = classify_row_label(col_a, col_b)
        if kind == "skip":
            continue

        if kind == "total":
            total_group = TOTAL_LABELS[clean_raw_label(col_b).lower()]
            for start_col, fy in year_blocks:
                totals_bucket.append({
                    "table_name": "Table 15",
                    "metric": "total_claims_policies",
                    "sector_group": total_group,
                    "fiscal_year": fy,
                    "published_total": to_number(ws.cell(r, start_col + 4).value),
                })
                totals_bucket.append({
                    "table_name": "Table 15",
                    "metric": "claims_paid_policies",
                    "sector_group": total_group,
                    "fiscal_year": fy,
                    "published_total": to_number(ws.cell(r, start_col + 6).value),
                })
                totals_bucket.append({
                    "table_name": "Table 15",
                    "metric": "claims_paid_amount_cr",
                    "sector_group": total_group,
                    "fiscal_year": fy,
                    "published_total": to_number(ws.cell(r, start_col + 7).value),
                })
            continue

        insurer_id = resolve_insurer(col_b, "Life")
        for start_col, fy in year_blocks:
            row_data = {
                "insurer_id": insurer_id,
                "fiscal_year": fy,
                "pending_start_policies": to_number(ws.cell(r, start_col + 0).value),
                "pending_start_cr": to_number(ws.cell(r, start_col + 1).value),
                "intimated_policies": to_number(ws.cell(r, start_col + 2).value),
                "intimated_cr": to_number(ws.cell(r, start_col + 3).value),
                "total_claims_policies": to_number(ws.cell(r, start_col + 4).value),
                "total_claims_cr": to_number(ws.cell(r, start_col + 5).value),
                "paid_policies": to_number(ws.cell(r, start_col + 6).value),
                "paid_cr": to_number(ws.cell(r, start_col + 7).value),
                "repudiated_policies": to_number(ws.cell(r, start_col + 8).value),
                "repudiated_cr": to_number(ws.cell(r, start_col + 9).value),
                "rejected_policies": to_number(ws.cell(r, start_col + 10).value),
                "rejected_cr": to_number(ws.cell(r, start_col + 11).value),
                "unclaimed_policies": to_number(ws.cell(r, start_col + 12).value),
                "unclaimed_cr": to_number(ws.cell(r, start_col + 13).value),
                "pending_end_policies": to_number(ws.cell(r, start_col + 14).value),
                "pending_end_cr": to_number(ws.cell(r, start_col + 15).value),
            }
            records.append(row_data)

    return pd.DataFrame(records).sort_values(["fiscal_year", "insurer_id"]).reset_index(drop=True)


def clean_life_persistency(wb1):
    """
    Parse Table 28 (Persistency Ratio as of 31st March, 2016-2025).
    Row 4 has year (2016..2025); Row 5 has cohort month (13*, 25*, 37*, 49*, 61*).
    """
    ws = wb1["28"]
    col_meta = []
    current_year = None
    for c in range(3, ws.max_column + 1):
        yr = ws.cell(4, c).value
        cohort = ws.cell(5, c).value
        if yr is not None:
            current_year = int(yr)
        if cohort is not None and current_year is not None:
            month_num = int(re.sub(r"\D", "", str(cohort)))
            col_meta.append((c, current_year, month_num))

    records = []
    for r in range(6, ws.max_row + 1):
        col_a = ws.cell(r, 1).value
        col_b = ws.cell(r, 2).value
        if classify_row_label(col_a, col_b) != "insurer":
            continue
        # Stop at footnotes (col_a is None and col_b is footnote)
        if col_a is None:
            continue
        insurer_id = resolve_insurer(col_b, "Life")

        # Pivot the 5 cohorts per year into columns on one clean row per (insurer, year)
        by_year = {}
        for col_idx, yr, m in col_meta:
            by_year.setdefault(yr, {"insurer_id": insurer_id, "as_of_year": yr})[f"persistency_{m}m_pct"] = to_number(
                ws.cell(r, col_idx).value
            )
        records.extend(by_year.values())

    df = pd.DataFrame(records)
    # Map March year (e.g., 2025) to fiscal_year ('2024-25') so it joins easily with FY tables
    df["fiscal_year"] = df["as_of_year"].apply(lambda y: f"{y-1}-{str(y)[-2:]}")
    cols = ["insurer_id", "fiscal_year", "as_of_year", "persistency_13m_pct", "persistency_25m_pct", "persistency_37m_pct", "persistency_49m_pct", "persistency_61m_pct"]
    return df[cols].sort_values(["fiscal_year", "insurer_id"]).reset_index(drop=True)


def clean_nonlife_premium(wb2, totals_bucket):
    """Parse Table 40 (Gross Direct Premium of General & Health Insurers, 2015-16 to 2024-25)."""
    df = parse_wide_year_table(
        wb2["40"], header_row=3, data_start_row=4, family="NonLife",
        table_name="Table 40", metric_name="gross_direct_premium_cr", totals_bucket=totals_bucket,
    )
    return df.sort_values(["fiscal_year", "insurer_id"]).reset_index(drop=True)


def clean_nonlife_underwriting(wb2, totals_bucket):
    """
    Parse Table 45 (Underwriting Experience, 2018-19 to 2024-25).
    Quirk: this sheet is TRANSPOSED — insurers are across columns (Row 3), years in Row 4,
    and financial line items are in Rows 5..9!
    """
    ws = wb2["45"]
    metric_map = {
        5: "net_earned_premium_cr",
        6: "claims_incurred_net_cr",
        7: "commission_and_expenses_cr",
        8: "premium_deficiency_cr",
        9: "underwriting_profit_loss_cr",
    }

    records = []
    current_entity = None
    for c in range(2, ws.max_column + 1):
        entity_cell = ws.cell(3, c).value
        if entity_cell is not None:
            current_entity = str(entity_cell).strip()
        fy_cell = ws.cell(4, c).value
        if current_entity is None or fy_cell is None:
            continue
        fy = str(fy_cell).strip()
        entity_clean = clean_raw_label(current_entity).lower()

        if entity_clean in TOTAL_LABELS:
            total_group = TOTAL_LABELS[entity_clean]
            for r_idx, metric_name in metric_map.items():
                totals_bucket.append({
                    "table_name": "Table 45",
                    "metric": metric_name,
                    "sector_group": total_group,
                    "fiscal_year": fy,
                    "published_total": to_number(ws.cell(r_idx, c).value),
                })
        else:
            insurer_id = resolve_insurer(current_entity, "NonLife")
            row_dict = {"insurer_id": insurer_id, "fiscal_year": fy}
            for r_idx, metric_name in metric_map.items():
                row_dict[metric_name] = to_number(ws.cell(r_idx, c).value)
            records.append(row_dict)

    df = pd.DataFrame(records)
    return df.sort_values(["fiscal_year", "insurer_id"]).reset_index(drop=True)


def parse_quarter_label(raw_q: str):
    """Turn messy strings like ' June 2015', 'Sept 2015', 'March \\n2022' into (quarter_label, fy, is_fy_end)."""
    s = re.sub(r"\s+", " ", str(raw_q)).strip()
    m = re.match(r"([A-Za-z]+)\s+(\d{4})", s)
    if not m:
        raise ValueError(f"Unexpected quarter header: {raw_q!r}")
    mon, yr = m.group(1).lower(), int(m.group(2))
    if mon.startswith("mar"):
        return f"Mar {yr}", f"{yr-1}-{str(yr)[-2:]}", 1
    if mon.startswith("jun"):
        return f"Jun {yr}", f"{yr}-{str(yr+1)[-2:]}", 0
    if mon.startswith("sep"):
        return f"Sep {yr}", f"{yr}-{str(yr+1)[-2:]}", 0
    if mon.startswith("dec"):
        return f"Dec {yr}", f"{yr}-{str(yr+1)[-2:]}", 0
    raise ValueError(f"Unknown month in quarter: {raw_q!r}")


def clean_solvency(wb1, wb2):
    """Combine Table 23 (Life) and Table 49 (Non-Life + Reinsurer) quarterly solvency ratios."""
    records = []
    configs = [
        (wb1["23"], 3, 4, "Life"),
        (wb2["49"], 2, 3, "NonLife"),
    ]
    for ws, hdr_row, start_row, family in configs:
        q_cols = []
        for c in range(3, ws.max_column + 1):
            val = ws.cell(hdr_row, c).value
            if val is not None:
                q_label, fy, is_fy_end = parse_quarter_label(val)
                q_cols.append((c, q_label, fy, is_fy_end))

        for r in range(start_row, ws.max_row + 1):
            col_a = ws.cell(r, 1).value
            col_b = ws.cell(r, 2).value
            if classify_row_label(col_a, col_b) != "insurer":
                continue
            insurer_id = resolve_insurer(col_b, family)
            for col_idx, q_label, fy, is_fy_end in q_cols:
                ratio = to_number(ws.cell(r, col_idx).value)
                if ratio is not None:
                    records.append({
                        "insurer_id": insurer_id,
                        "quarter_label": q_label,
                        "fiscal_year": fy,
                        "is_fy_end": is_fy_end,
                        "solvency_ratio": ratio,
                    })

    return pd.DataFrame(records).sort_values(["fiscal_year", "insurer_id", "quarter_label"]).reset_index(drop=True)


def clean_grievances(wb1, wb2, totals_bucket):
    """
    Harmonize Table 37 (Life Grievances) and Table ' 56' (Non-Life Grievances).
    Handles IRDAI's schema shifts:
      - Pre-2018-19 / 2019-20: 3 columns (Opening, Reported, Resolved)
      - 2018-19 / 2020-21 to 2023-24: 5 columns (Opening, Reported, Duplicate, Actual, Resolved)
      - 2024-25 Life (Table 37): Opening, Reported, Resolved, Closing
      - 2024-25 Non-Life (Table 56): Separate sub-table in cols 45-50 where Reported** INCLUDES Opening Balance!
    """
    records = []

    # --- 1. Life Grievances (Table 37) ---
    ws37 = wb1["37"]
    # Map each year block by column indices
    yr_cols_37 = {}
    cur_yr = None
    for c in range(3, ws37.max_column + 1):
        y = ws37.cell(2, c).value
        sub = ws37.cell(3, c).value
        if y is not None:
            cur_yr = str(y).strip()
        if cur_yr and sub:
            yr_cols_37.setdefault(cur_yr, {})[str(sub).strip().lower()] = c

    for r in range(4, ws37.max_row + 1):
        col_a, col_b = ws37.cell(r, 1).value, ws37.cell(r, 2).value
        kind = classify_row_label(col_a, col_b)
        if kind == "skip":
            continue
        for fy, cmap in yr_cols_37.items():
            opening = to_number(ws37.cell(r, cmap["o/s at the start of the year"]).value)
            reported_raw = to_number(ws37.cell(r, cmap["reported during the year"]).value)
            dup = to_number(ws37.cell(r, cmap["duplicate complaints"]).value) if "duplicate complaints" in cmap else 0.0
            actual = to_number(ws37.cell(r, cmap["actual reported during the year"]).value) if "actual reported during the year" in cmap else reported_raw
            resolved = to_number(ws37.cell(r, cmap["resolved during the year"]).value)
            closing = to_number(ws37.cell(r, cmap["closing balance"]).value) if "closing balance" in cmap else None

            if kind == "total":
                totals_bucket.append({
                    "table_name": "Table 37",
                    "metric": "grievances_resolved",
                    "sector_group": TOTAL_LABELS[clean_raw_label(col_b).lower()],
                    "fiscal_year": fy,
                    "published_total": resolved,
                })
            else:
                if all(v is None for v in (opening, reported_raw, resolved)):
                    continue
                records.append({
                    "insurer_id": resolve_insurer(col_b, "Life"),
                    "fiscal_year": fy,
                    "opening_balance": opening or 0.0,
                    "reported_gross": reported_raw or 0.0,
                    "duplicate_complaints": dup or 0.0,
                    "actual_complaints": actual or 0.0,
                    "resolved": resolved or 0.0,
                    "closing_balance": closing,
                })

    # --- 2. Non-Life Grievances (Table ' 56', 2014-15 to 2023-24 in cols 1..44) ---
    ws56 = wb2[" 56"]
    yr_cols_56 = {}
    cur_yr = None
    for c in range(3, 45):
        y = ws56.cell(2, c).value
        sub = ws56.cell(3, c).value
        if y is not None:
            cur_yr = str(y).strip()
        if cur_yr and sub:
            yr_cols_56.setdefault(cur_yr, {})[str(sub).strip().lower()] = c

    for r in range(4, ws56.max_row + 1):
        col_a, col_b = ws56.cell(r, 1).value, ws56.cell(r, 2).value
        kind = classify_row_label(col_a, col_b)
        if kind == "skip":
            continue
        for fy, cmap in yr_cols_56.items():
            opening = to_number(ws56.cell(r, cmap["opening balance"]).value)
            reported_raw = to_number(ws56.cell(r, cmap["reported during the year"]).value)
            dup = to_number(ws56.cell(r, cmap["duplicate complaints"]).value) if "duplicate complaints" in cmap else 0.0
            actual = to_number(ws56.cell(r, cmap["actual complaints"]).value) if "actual complaints" in cmap else reported_raw
            res_key = "attended to during the year" if "attended to during the year" in cmap else "resolved during the year"
            resolved = to_number(ws56.cell(r, cmap[res_key]).value)

            if kind == "total":
                totals_bucket.append({
                    "table_name": "Table 56",
                    "metric": "grievances_resolved",
                    "sector_group": TOTAL_LABELS[clean_raw_label(col_b).lower()],
                    "fiscal_year": fy,
                    "published_total": resolved,
                })
            else:
                if all(v is None for v in (opening, reported_raw, resolved)):
                    continue
                records.append({
                    "insurer_id": resolve_insurer(col_b, "NonLife"),
                    "fiscal_year": fy,
                    "opening_balance": opening or 0.0,
                    "reported_gross": reported_raw or 0.0,
                    "duplicate_complaints": dup or 0.0,
                    "actual_complaints": actual or 0.0,
                    "resolved": resolved or 0.0,
                    "closing_balance": None,
                })

    # --- 3. Non-Life Grievances 2024-25 sub-table (cols 45..50) ---
    for r in range(4, 51):
        col_a, col_b = ws56.cell(r, 45).value, ws56.cell(r, 46).value
        kind = classify_row_label(col_a, col_b)
        if kind == "skip":
            continue
        opening = to_number(ws56.cell(r, 47).value) or 0.0
        reported_incl_opening = to_number(ws56.cell(r, 48).value) or 0.0
        resolved = to_number(ws56.cell(r, 49).value) or 0.0
        closing = to_number(ws56.cell(r, 50).value)

        if kind == "total":
            totals_bucket.append({
                "table_name": "Table 56",
                "metric": "grievances_resolved",
                "sector_group": TOTAL_LABELS[clean_raw_label(col_b).lower()],
                "fiscal_year": "2024-25",
                "published_total": resolved,
            })
        else:
            # Footnote**: "Reported during the year** includes opening balance"
            new_actual = max(0.0, reported_incl_opening - opening)
            records.append({
                "insurer_id": resolve_insurer(col_b, "NonLife"),
                "fiscal_year": "2024-25",
                "opening_balance": opening,
                "reported_gross": new_actual,
                "duplicate_complaints": 0.0,
                "actual_complaints": new_actual,
                "resolved": resolved,
                "closing_balance": closing,
            })

    df = pd.DataFrame(records)
    # Aggregate same canonical entity within the same year (e.g., Kotak GI + Zurich Kotak in 2024-25 transition)
    df = (
        df.groupby(["insurer_id", "fiscal_year"], as_index=False)
        .agg({
            "opening_balance": "sum",
            "reported_gross": "sum",
            "duplicate_complaints": "sum",
            "actual_complaints": "sum",
            "resolved": "sum",
            "closing_balance": "sum",
        })
        .sort_values(["fiscal_year", "insurer_id"])
        .reset_index(drop=True)
    )
    return df


def main():
    print("Loading raw IRDAI Excel workbooks...")
    wb1 = openpyxl.load_workbook(RAW_DIR / "Part I.xlsx", data_only=True)
    wb2 = openpyxl.load_workbook(RAW_DIR / "Part II.xlsx", data_only=True)

    totals_bucket = []

    dim_insurer = build_dim_insurer()
    dim_insurer.to_csv(CLEAN_DIR / "dim_insurer.csv", index=False)
    print(f"Saved dim_insurer.csv ({len(dim_insurer)} canonical insurers)")

    life_prem = clean_life_premium(wb1, totals_bucket)
    life_prem.to_csv(CLEAN_DIR / "fact_life_premium.csv", index=False)
    print(f"Saved fact_life_premium.csv ({len(life_prem)} rows)")

    life_claims = clean_life_death_claims(wb1, totals_bucket)
    life_claims.to_csv(CLEAN_DIR / "fact_life_death_claims.csv", index=False)
    print(f"Saved fact_life_death_claims.csv ({len(life_claims)} rows)")

    life_pers = clean_life_persistency(wb1)
    life_pers.to_csv(CLEAN_DIR / "fact_life_persistency.csv", index=False)
    print(f"Saved fact_life_persistency.csv ({len(life_pers)} rows)")

    nl_prem = clean_nonlife_premium(wb2, totals_bucket)
    nl_prem.to_csv(CLEAN_DIR / "fact_nonlife_premium.csv", index=False)
    print(f"Saved fact_nonlife_premium.csv ({len(nl_prem)} rows)")

    nl_uw = clean_nonlife_underwriting(wb2, totals_bucket)
    nl_uw.to_csv(CLEAN_DIR / "fact_nonlife_underwriting.csv", index=False)
    print(f"Saved fact_nonlife_underwriting.csv ({len(nl_uw)} rows)")

    solvency = clean_solvency(wb1, wb2)
    solvency.to_csv(CLEAN_DIR / "fact_solvency.csv", index=False)
    print(f"Saved fact_solvency.csv ({len(solvency)} rows)")

    grievances = clean_grievances(wb1, wb2, totals_bucket)
    grievances.to_csv(CLEAN_DIR / "fact_grievances.csv", index=False)
    print(f"Saved fact_grievances.csv ({len(grievances)} rows)")

    totals_df = pd.DataFrame(totals_bucket)
    totals_df.to_csv(CLEAN_DIR / "irdai_published_totals.csv", index=False)
    print(f"Saved irdai_published_totals.csv ({len(totals_df)} benchmark total rows)")


if __name__ == "__main__":
    main()
