# Indian Insurer Performance Tracker (FY 2015-16 to FY 2024-25)

An end-to-end regulatory data analytics project analyzing **66 Life, General, Stand-Alone Health, Specialized, and Reinsurance companies in India** using official data from **IRDAI's Handbook on Indian Insurance Statistics (2024-25)**.

Built to demonstrate real-world **data cleaning (`pandas`)**, **mathematical reconciliation & auditing**, **relational SQL analysis (`SQLite`)**, and **executive reporting (`Excel`)**.

---

## Project Architecture

```
IRDAI Handbook Excel Sheets (Part I & Part II, 8 raw messy tables)
   │
   ▼  src/insurer_mapping.py + src/01_clean_data.py
Clean Normalized CSVs (data/clean/: 1 dimension + 7 fact tables)
   │
   ▼  src/02_validate_data.py
Automated Reconciliation Audit (reports/validation_report.csv: 290 checks)
   │
   ▼  src/03_load_sqlite.py
Relational SQLite Database (irdai_insurance.db)
   │
   ▼  sql/analysis_queries.sql + src/04_run_sql_queries.py
10 Analytical SQL Reports (reports/sql_outputs/*.csv)
   │
   ▼  src/05_build_dashboard.py
One-Page Executive Excel Dashboard (dashboard/IRDAI_Performance_Dashboard.xlsx)
```

---

## Real-World Data Cleaning Challenges Solved
Regulatory Excel tables are formatted for print rather than analysis. Key issues resolved in Python:
1. **Interleaved Growth & Percentage Rows:** Removed embedded YoY growth rows like `(11.17)` in Tables 2, 3, and 40, and percentage rows interleaved under every insurer in Table 15 (Death Claims).
2. **Multi-Level Merged Headers & Transposed Layout:** Unpivoted 3-row headers (`Year → Claim Stage → Policies/₹Cr` in Table 15; `Year → 13m/25m/37m/49m/61m` in Table 28) and reshaped Table 45 (275 transposed columns across insurers and years).
3. **Schema Shifts Across Years:** Harmonized Table 56 (Non-Life Grievances), which shifted from 3 columns (`2014–18`), to 5 columns with duplicates (`2018–24`), to a separate sub-table in `2024-25` where `"Reported during the year"` included opening balance.
4. **Entity Resolution Across Mergers & Typos:** Standardized 66 canonical insurers in `dim_insurer`, reconciling inconsistent spellings (`"LIC "` / `"LIC of India"`, `"Aegas Federal"` typo, double spaces) and mergers/renamings (*Exide Life → HDFC Life*, *Sahara Life → SBI Life*, *Bharti AXA GI → ICICI Lombard*, *L&T GI + HDFC ERGO Health → HDFC ERGO*, *Edelweiss GI → Zuno*, *Kotak GI → Zurich Kotak*).

---

## Validation & Data Audit Highlights
`src/02_validate_data.py` ran **290 automated checks** (Primary/Foreign Keys, Accounting Identities, and Total Reconciliations against IRDAI's published subtotals & grand totals):
- **265 checks PASSED** within rounding tolerance (including all 14 key/FK checks, all 3 accounting identities, all 10 years of Life Premium, and all 7 years of Non-Life Underwriting Experience).
- **25 checks flagged (`WARN`)** and traced directly to **3 verified IRDAI source quirks**:
  1. **Table 15 (`2021-22` & `2022-23`):** IRDAI removed *Exide Life* as a row after its Oct 2022 merger into HDFC Life, yet kept Exide's historical claims (`7,279` & `2,143` policies) inside the `Private Sector Total` and `Grand Total`.
  2. **Table 40 (`2015-16` & `2016-17`):** Pre-merger *HDFC ERGO* (`₹3,379.54 Cr` in `2015-16`) was omitted as a standalone row while remaining in the published `Private Sector Total`.
  3. **Table 56 (`2014-15` & `2015-16`):** *Star Health*'s grievance counts (`2,631` and `7,166`) appear in its row but were omitted from IRDAI's published `Stand-alone Health Insurers Total`.

---

## Key Analytical Insights (FY 2015-16 to FY 2024-25)
1. **Industry More Than Doubled:** Combined Indian insurance premium grew **+158.7%** over 10 years from **₹4.63 Lakh Cr (`2015-16`)** to **₹11.97 Lakh Cr (`2024-25`)**.
2. **Private Sector Gains:** Private share expanded from **27.39% → 44.81%** in Life Insurance and from **42.17% → 64.60%** (Private General + Stand-Alone Health) in Non-Life Insurance.
3. **Stand-Alone Health (SAHI) Surge:** SAHI share nearly tripled from **4.33% (`2015-16`)** to **12.33% (`2024-25`)**, growing **16.05% YoY** in FY 2024-25.
4. **Life Trust & Retention Gap:** Top private life insurers achieved **>99.3% death claim settlement** (*Axis Max Life 99.70%*, *HDFC Life 99.68%*) and **80–83% 13th-month persistency**, compared to LIC's **97.59%** claim settlement and **64.12%** 13th-month persistency.
5. **Public General Underwriting Losses & Solvency Breach:** The 4 Public General insurers (*New India, United India, Oriental, National*) accumulated **₹1.34 Lakh Cr in underwriting losses** over 7 years (`FY 2018-19` to `FY 2024-25`). Three of them—*Oriental (-1.03)*, *National (-0.67)*, and *United India (-0.65)*—stood below IRDAI's **1.50** statutory solvency floor as of March 2025.

---

## How to Reproduce
```bash
python src/01_clean_data.py
python src/02_validate_data.py
python src/03_load_sqlite.py
python src/04_run_sql_queries.py
python src/05_build_dashboard.py
```
