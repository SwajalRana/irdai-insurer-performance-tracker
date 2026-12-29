"""
Step 5 Script: Build Clean, Well-Spaced One-Page Executive Excel Dashboard.

Generates dashboard/IRDAI_Performance_Dashboard.xlsx with 3 clean tabs:
  1. Executive_Dashboard : One-page printable landscape summary with generous spacing,
                           5 KPI cards (live Excel formulas), 4 clean labeled Excel charts
                           with zero overlapping text, Top-6 Life Scorecard, and Insights.
  2. Data_Tables         : Clean SQL query outputs powering all charts & formulas.
  3. Validation_Audit    : 290 automated reconciliation & accounting identity checks.
"""

from pathlib import Path
import pandas as pd
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList

BASE_DIR = Path(__file__).resolve().parent.parent
SQL_OUT = BASE_DIR / "reports" / "sql_outputs"
VAL_PATH = BASE_DIR / "reports" / "validation_report.csv"
DASH_DIR = BASE_DIR / "dashboard"
DASH_DIR.mkdir(parents=True, exist_ok=True)
OUT_XLSX = DASH_DIR / "IRDAI_Performance_Dashboard.xlsx"

# Palette
NAVY = "1B365D"
BLUE = "2B5B84"
TEAL = "0E7490"
SLATE = "94A3B8"
LIGHT_BG = "EEF2F6"
CARD_BG = "FFFFFF"
ACCENT_RED = "C0392B"
ACCENT_GREEN = "1E8449"
AMBER_BG = "FEF5E7"
GREEN_BG = "EAFAF1"
BORDER_GRAY = "CBD5E1"
MUTED_TEXT = "475569"

THIN_SIDE = Side(style="thin", color=BORDER_GRAY)
GAP_SIDE = Side(style="thick", color=LIGHT_BG)
CARD_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
HDR_FILL = PatternFill("solid", fgColor=NAVY)
SUB_FILL = PatternFill("solid", fgColor=BLUE)
ZEBRA_FILL = PatternFill("solid", fgColor="F8FAFC")


def style_table_header(ws, row, start_col, headers):
    for offset, text in enumerate(headers):
        cell = ws.cell(row, start_col + offset, text)
        cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        cell.fill = SUB_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = CARD_BORDER
    ws.row_dimensions[row].height = 26


def write_df_block(ws, df, start_row, start_col, title=None, num_formats=None):
    """Write a DataFrame neatly onto a worksheet and return (header_row, last_row)."""
    r = start_row
    if title:
        tcell = ws.cell(r, start_col, title)
        tcell.font = Font(name="Calibri", size=11, bold=True, color=NAVY)
        r += 1

    hdr_row = r
    style_table_header(ws, hdr_row, start_col, list(df.columns))
    r += 1

    for i, (_, row_vals) in enumerate(df.iterrows()):
        for j, col_name in enumerate(df.columns):
            val = row_vals[col_name]
            if pd.isna(val):
                val = None
            cell = ws.cell(r, start_col + j, val)
            cell.font = Font(name="Calibri", size=9.5, color="1E293B")
            cell.border = CARD_BORDER
            if i % 2 == 1:
                cell.fill = ZEBRA_FILL
            if num_formats and col_name in num_formats:
                cell.number_format = num_formats[col_name]
            if isinstance(val, (int, float)):
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")
        r += 1

    return hdr_row, r - 1


def build_kpi_card(ws, col_start, col_end, row_top, title, formula_or_val, num_fmt, subtitle):
    """Render a clean 3-row KPI card with crisp background-colored separator borders."""
    ws.merge_cells(start_row=row_top, start_column=col_start, end_row=row_top, end_column=col_end)
    ws.merge_cells(start_row=row_top + 1, start_column=col_start, end_row=row_top + 1, end_column=col_end)
    ws.merge_cells(start_row=row_top + 2, start_column=col_start, end_row=row_top + 2, end_column=col_end)

    c_title = ws.cell(row_top, col_start, title)
    c_title.font = Font(name="Calibri", size=9, bold=True, color=MUTED_TEXT)
    c_title.alignment = Alignment(horizontal="center", vertical="bottom")

    c_val = ws.cell(row_top + 1, col_start, formula_or_val)
    c_val.font = Font(name="Calibri", size=17, bold=True, color=NAVY)
    c_val.alignment = Alignment(horizontal="center", vertical="center")
    if num_fmt:
        c_val.number_format = num_fmt

    c_sub = ws.cell(row_top + 2, col_start, subtitle)
    c_sub.font = Font(name="Calibri", size=8.5, italic=True, color=TEAL)
    c_sub.alignment = Alignment(horizontal="center", vertical="top")

    for rr in range(row_top, row_top + 3):
        for cc in range(col_start, col_end + 1):
            cell = ws.cell(rr, cc)
            cell.fill = PatternFill("solid", fgColor=CARD_BG)
            top = Side(style="medium", color=BLUE) if rr == row_top else None
            bottom = THIN_SIDE if rr == row_top + 2 else None
            left = GAP_SIDE if cc == col_start else None
            right = GAP_SIDE if cc == col_end else None
            cell.border = Border(top=top, bottom=bottom, left=left, right=right)


def configure_chart(chart, show_legend=True, show_labels=False, val_num_fmt=None):
    """
    Configure clean axes, non-overlapping title/legend, and optional value labels.
    Note: We intentionally avoid redundant axis titles because units (Rs Lakh Cr, %)
    are clearly stated in the chart title, preventing openpyxl title/tick overlap.
    """
    if chart.title is not None:
        chart.title.overlay = False

    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.x_axis.tickLblPos = "low"
    chart.y_axis.tickLblPos = "low"
    chart.x_axis.majorTickMark = "out"
    chart.y_axis.majorTickMark = "out"
    chart.x_axis.scaling.orientation = "minMax"
    chart.y_axis.scaling.orientation = "minMax"

    if val_num_fmt:
        chart.y_axis.number_format = val_num_fmt

    if show_legend:
        chart.legend.position = "t"
        chart.legend.overlay = False
    else:
        chart.legend = None

    if show_labels:
        dl = DataLabelList()
        dl.showVal = True
        dl.showSerName = False
        dl.showCatName = False
        dl.showPercent = False
        chart.dataLabels = dl


def main():
    df_trend = pd.read_csv(SQL_OUT / "01_industry_10yr_trend.csv")
    df_top10 = pd.read_csv(SQL_OUT / "02_top10_life_insurers_growth.csv")
    df_seg = pd.read_csv(SQL_OUT / "06_nonlife_segment_yoy_growth.csv")
    df_uw = pd.read_csv(SQL_OUT / "07_nonlife_underwriting_profit_vs_loss.csv")
    df_sol = pd.read_csv(SQL_OUT / "08_solvency_regulatory_watchlist.csv")
    df_score = pd.read_csv(SQL_OUT / "10_life_top10_executive_scorecard.csv")
    df_val = pd.read_csv(VAL_PATH)

    df_trend_chart = df_trend.copy()
    df_trend_chart["Life (Rs Lakh Cr)"] = (df_trend_chart["life_premium_cr"] / 100000.0).round(2)
    df_trend_chart["Non-Life (Rs Lakh Cr)"] = (df_trend_chart["nonlife_premium_cr"] / 100000.0).round(2)

    df_seg_compare = (
        df_seg[df_seg["fiscal_year"].isin(["2015-16", "2024-25"])]
        .pivot(index="insurer_group", columns="fiscal_year", values="segment_share_pct")
        .reset_index()
        .rename(columns={
            "insurer_group": "Segment",
            "2015-16": "FY 2015-16 (%)",
            "2024-25": "FY 2024-25 (%)",
        })
        .sort_values("FY 2024-25 (%)", ascending=False)
    )
    df_seg_compare["Segment"] = df_seg_compare["Segment"].replace({
        "Private General": "Private Gen.",
        "Public General": "Public Gen.",
        "Stand-Alone Health (SAHI)": "Health (SAHI)",
        "Specialized (AIC/ECGC)": "Specialized",
    })

    df_top8_chart = df_top10.head(8).copy().sort_values("growth_5yr_pct", ascending=True)
    df_top8_chart["Insurer"] = (
        df_top8_chart["canonical_name"]
        .str.replace("Life Insurance Corporation of India", "LIC", regex=False)
        .str.replace("Life Insurance Co. Ltd.", "", regex=False)
        .str.replace("Life Insurance Ltd.", "", regex=False)
        .str.strip()
    )
    df_top8_chart["5-Yr Growth (%)"] = df_top8_chart["growth_5yr_pct"].round(1)

    df_uw_chart = (
        df_uw.sort_values("nep_24_25_cr", ascending=False)
        .head(8)[["canonical_name", "sector", "combined_ratio_pct", "uw_pnl_24_25_cr"]]
        .copy()
        .sort_values("combined_ratio_pct", ascending=True)
    )
    df_uw_chart["Insurer"] = (
        df_uw_chart["canonical_name"]
        .str.replace("General Insurance Co. Ltd.", "", regex=False)
        .str.replace("General Insurance Ltd.", "", regex=False)
        .str.replace("Assurance Co. Ltd.", "", regex=False)
        .str.replace("Insurance Co. Ltd.", "", regex=False)
        .str.replace("& Allied", "", regex=False)
        .str.replace("The ", "", regex=False)
        .str.strip()
    )
    df_uw_chart["Combined Ratio (%)"] = df_uw_chart["combined_ratio_pct"].round(1)

    wb = openpyxl.Workbook()

    # ------------------------------------------------------------------
    # TAB 1: Executive_Dashboard
    # Uniform 20-column layout (B..U):
    #   Left Half  : B..K (10 cols x width 10.5 = 105 chars)
    #   Gutter     : L (width 3.5)
    #   Right Half : M..V (10 cols x width 10.5 = 105 chars)
    #   Margins    : A (width 2.5), W (width 2.5)
    # ------------------------------------------------------------------
    ws_dash = wb.active
    ws_dash.title = "Executive_Dashboard"
    ws_dash.views.sheetView[0].showGridLines = False

    ws_dash.column_dimensions["A"].width = 2.5
    for c in range(2, 12):   # B..K (10 uniform cols)
        ws_dash.column_dimensions[get_column_letter(c)].width = 10.8
    ws_dash.column_dimensions["L"].width = 3.5  # Center gutter
    for c in range(13, 23):  # M..V (10 uniform cols)
        ws_dash.column_dimensions[get_column_letter(c)].width = 10.8
    ws_dash.column_dimensions["W"].width = 2.5

    # Soft light-gray background across canvas A1:W53
    bg_fill = PatternFill("solid", fgColor=LIGHT_BG)
    for r in range(1, 54):
        for c in range(1, 24):
            ws_dash.cell(r, c).fill = bg_fill

    # Row heights with clean vertical breathing space
    ws_dash.row_dimensions[1].height = 32
    ws_dash.row_dimensions[2].height = 20
    ws_dash.row_dimensions[3].height = 12   # spacer
    ws_dash.row_dimensions[4].height = 18
    ws_dash.row_dimensions[5].height = 28
    ws_dash.row_dimensions[6].height = 18
    ws_dash.row_dimensions[7].height = 14   # spacer
    for r in range(8, 25):
        ws_dash.row_dimensions[r].height = 18.5
    ws_dash.row_dimensions[25].height = 14  # spacer
    for r in range(26, 43):
        ws_dash.row_dimensions[r].height = 18.5
    ws_dash.row_dimensions[43].height = 14  # spacer
    ws_dash.row_dimensions[44].height = 24
    ws_dash.row_dimensions[45].height = 24
    for r in range(46, 52):
        ws_dash.row_dimensions[r].height = 23
    ws_dash.row_dimensions[52].height = 12

    # Title Banner (B1:V2)
    ws_dash.merge_cells("B1:V1")
    t1 = ws_dash["B1"]
    t1.value = "INDIAN INSURER PERFORMANCE TRACKER (FY 2015-16 TO FY 2024-25)"
    t1.font = Font(name="Calibri", size=16, bold=True, color="FFFFFF")
    t1.fill = HDR_FILL
    t1.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    ws_dash.merge_cells("B2:V2")
    t2 = ws_dash["B2"]
    t2.value = "Source: IRDAI Handbook on Indian Insurance Statistics 2024-25   |   66 Insurers   |   Pipeline: Python (pandas) -> SQLite -> SQL -> Excel   |   Audit: 265/290 Checks Passed"
    t2.font = Font(name="Calibri", size=9.5, color="E2E8F0")
    t2.fill = SUB_FILL
    t2.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    # ------------------------------------------------------------------
    # TAB 2: Data_Tables (populate first for exact cell coordinates)
    # ------------------------------------------------------------------
    ws_data = wb.create_sheet("Data_Tables")
    ws_data.views.sheetView[0].showGridLines = True

    t1_hdr, t1_end = write_df_block(
        ws_data,
        df_trend_chart[["fiscal_year", "Life (Rs Lakh Cr)", "Non-Life (Rs Lakh Cr)", "life_private_share_pct", "nonlife_private_share_pct", "combined_industry_cr"]],
        start_row=1, start_col=1,
        title="Table 1: 10-Year Industry Trend (SQL Q1)",
        num_formats={
            "Life (Rs Lakh Cr)": "0.00",
            "Non-Life (Rs Lakh Cr)": "0.00",
            "combined_industry_cr": "#,##0",
            "life_private_share_pct": "0.0",
            "nonlife_private_share_pct": "0.0",
        },
    )

    t2_hdr, t2_end = write_df_block(
        ws_data,
        df_top8_chart[["Insurer", "sector", "premium_2024_25_cr", "market_share_pct", "5-Yr Growth (%)"]],
        start_row=t1_end + 3, start_col=1,
        title="Table 2: Top 8 Life Insurers - 5-Year Growth % (SQL Q2)",
        num_formats={"premium_2024_25_cr": "#,##0", "market_share_pct": "0.0", "5-Yr Growth (%)": "0.0"},
    )

    t3_hdr, t3_end = write_df_block(
        ws_data,
        df_seg_compare,
        start_row=t2_end + 3, start_col=1,
        title="Table 3: Non-Life Market Share Shift % (SQL Q6)",
        num_formats={"FY 2015-16 (%)": "0.0", "FY 2024-25 (%)": "0.0"},
    )

    t4_hdr, t4_end = write_df_block(
        ws_data,
        df_uw_chart[["Insurer", "sector", "Combined Ratio (%)", "uw_pnl_24_25_cr"]],
        start_row=t3_end + 3, start_col=1,
        title="Table 4: Top 8 Non-Life Insurers - Combined Ratio % (SQL Q7)",
        num_formats={"Combined Ratio (%)": "0.0", "uw_pnl_24_25_cr": "#,##0"},
    )

    t5_hdr, t5_end = write_df_block(
        ws_data,
        df_score,
        start_row=1, start_col=9,
        title="Table 5: Top 10 Life Executive Scorecard FY 2024-25 (SQL Q10)",
        num_formats={
            "total_premium_cr": "#,##0",
            "new_business_cr": "#,##0",
            "death_claim_settlement_pct": "0.00",
            "persistency_13m_pct": "0.00",
            "persistency_61m_pct": "0.00",
            "mar25_solvency": "0.00",
            "fy25_complaints": "#,##0",
            "grievance_resolved_pct": "0.00",
        },
    )

    df_sol_25 = df_sol[df_sol["fiscal_year"] == "2024-25"].head(10).copy()
    t6_hdr, t6_end = write_df_block(
        ws_data,
        df_sol_25,
        start_row=t5_end + 3, start_col=9,
        title="Table 6: Solvency Watchlist Mar 2025 - Floor 1.50 (SQL Q8)",
        num_formats={"march_solvency_ratio": "0.00"},
    )

    for col_idx in range(1, 20):
        max_len = 14
        for r_idx in range(1, 55):
            v = ws_data.cell(r_idx, col_idx).value
            if v is not None and not str(v).startswith("Table "):
                max_len = max(max_len, len(str(v)) + 2)
        ws_data.column_dimensions[get_column_letter(col_idx)].width = min(max_len, 36)

    # ------------------------------------------------------------------
    # 5 KPI Cards evenly spanning B..K (cols 2..11) + M..V (cols 13..22)
    # Use 4 cols each across B..U? Wait: 21 cols B..V -> 4 cols x 5 = 20 cols!
    # Put 5 cards of 4 cols each across B..E (2..5), F..I (6..9), J..M (10..13),
    # N..Q (14..17), R..U (18..21) — wait, col V (22) left blank, or stretch B..V?
    # Even cleaner: B..E (4 cols), F..I (4 cols), J..N (5 cols - middle!), O..R (4 cols), S..V (4 cols)!
    # 4 + 4 + 5 + 4 + 4 = 21 cols (B..V), symmetrically centered!
    # ------------------------------------------------------------------
    build_kpi_card(
        ws_dash, 2, 5, 4,
        "COMBINED INDUSTRY (FY25)",
        f"=Data_Tables!F{t1_end}/100000",
        "₹0.00\" Lakh Cr\"",
        "Up +158.7% vs FY16",
    )
    build_kpi_card(
        ws_dash, 6, 9, 4,
        "LIFE PRIVATE SHARE (FY25)",
        f"=Data_Tables!D{t1_end}/100",
        "0.0%",
        "Up from 27.4% in FY16",
    )
    build_kpi_card(
        ws_dash, 10, 14, 4,
        "NON-LIFE PRIVATE + SAHI",
        f"=Data_Tables!E{t1_end}/100",
        "0.0%",
        "Up from 42.2% in FY16",
    )
    build_kpi_card(
        ws_dash, 15, 18, 4,
        "TOP-10 LIFE CLAIM SETTLEMENT",
        f"=AVERAGE(Data_Tables!M{t5_hdr+1}:M{t5_end})/100",
        "0.00%",
        "FY25 Avg (Count Basis)",
    )
    build_kpi_card(
        ws_dash, 19, 22, 4,
        "SOLVENCY BREACHES (<1.50)",
        f'=COUNTIF(Data_Tables!N{t6_hdr+1}:N{t6_end},"BREACH (< 1.50)")',
        "0\" Public Insurers\"",
        "Oriental, National, United India",
    )

    # ------------------------------------------------------------------
    # 4 Clean Charts directly filling B8:K24, M8:V24, B26:K42, M26:V42
    # Each panel is 10 cols x 10.8 width (~21.4 cm) and 17 rows x 18.5pt (~11.1 cm)
    # ------------------------------------------------------------------
    c1 = BarChart()
    c1.type = "col"
    c1.grouping = "stacked"
    c1.overlap = 100
    c1.title = "10-Year Industry Premium: Life vs. Non-Life (Rs Lakh Crore)"
    cats1 = Reference(ws_data, min_col=1, min_row=t1_hdr + 1, max_row=t1_end)
    c1.add_data(Reference(ws_data, min_col=2, min_row=t1_hdr, max_col=3, max_row=t1_end), titles_from_data=True)
    c1.set_categories(cats1)
    c1.series[0].graphicalProperties.solidFill = NAVY
    c1.series[1].graphicalProperties.solidFill = TEAL
    configure_chart(c1, show_legend=True, show_labels=False, val_num_fmt="0.0")
    c1.y_axis.scaling.min = 0
    c1.width = 21.0
    c1.height = 10.8
    ws_dash.add_chart(c1, "B8")

    c2 = BarChart()
    c2.type = "col"
    c2.grouping = "clustered"
    c2.title = "Non-Life Market Share (%): FY 2015-16 vs. FY 2024-25"
    cats2 = Reference(ws_data, min_col=1, min_row=t3_hdr + 1, max_row=t3_end)
    c2.add_data(Reference(ws_data, min_col=2, min_row=t3_hdr, max_col=3, max_row=t3_end), titles_from_data=True)
    c2.set_categories(cats2)
    c2.series[0].graphicalProperties.solidFill = SLATE
    c2.series[1].graphicalProperties.solidFill = BLUE
    configure_chart(c2, show_legend=True, show_labels=True, val_num_fmt="0.0")
    c2.y_axis.scaling.min = 0
    c2.y_axis.scaling.max = 65
    c2.width = 21.0
    c2.height = 10.8
    ws_dash.add_chart(c2, "M8")

    c3 = BarChart()
    c3.type = "bar"
    c3.title = "Top 8 Life Insurers: 5-Year Premium Growth (FY20 to FY25 %)"
    cats3 = Reference(ws_data, min_col=1, min_row=t2_hdr + 1, max_row=t2_end)
    c3.add_data(Reference(ws_data, min_col=5, min_row=t2_hdr, max_row=t2_end), titles_from_data=True)
    c3.set_categories(cats3)
    c3.series[0].graphicalProperties.solidFill = BLUE
    configure_chart(c3, show_legend=False, show_labels=True, val_num_fmt="0\"%\"")
    c3.y_axis.scaling.min = 0
    c3.y_axis.scaling.max = 330
    c3.width = 21.0
    c3.height = 10.8
    ws_dash.add_chart(c3, "B26")

    c4 = BarChart()
    c4.type = "bar"
    c4.title = "Largest Non-Life Insurers: FY25 Combined Ratio (>100% = Loss)"
    cats4 = Reference(ws_data, min_col=1, min_row=t4_hdr + 1, max_row=t4_end)
    c4.add_data(Reference(ws_data, min_col=3, min_row=t4_hdr, max_row=t4_end), titles_from_data=True)
    c4.set_categories(cats4)
    c4.series[0].graphicalProperties.solidFill = ACCENT_RED
    configure_chart(c4, show_legend=False, show_labels=True, val_num_fmt="0\"%\"")
    c4.y_axis.scaling.min = 0
    c4.y_axis.scaling.max = 155
    c4.width = 21.0
    c4.height = 10.8
    ws_dash.add_chart(c4, "M26")

    # ------------------------------------------------------------------
    # Bottom Section (Rows 44..51): Scorecard (B..K) & Insights (M..V)
    # ------------------------------------------------------------------
    ws_dash.merge_cells("B44:K44")
    h_left = ws_dash["B44"]
    h_left.value = "TOP 6 LIFE INSURERS EXECUTIVE SCORECARD (FY 2024-25)"
    h_left.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    h_left.fill = HDR_FILL
    h_left.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    ws_dash.merge_cells("M44:V44")
    h_right = ws_dash["M44"]
    h_right.value = "KEY ANALYTICAL TAKEAWAYS & RISK FLAGS"
    h_right.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    h_right.fill = HDR_FILL
    h_right.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    # Scorecard across B..K (10 uniform cols of 10.8 width each!)
    # Insurer: B..E (4 cols), Sector: F (1 col), Total Prem: G (1 col),
    # Claim Settl.: H (1 col), 13m Persist: I (1 col), 61m Persist: J (1 col), Solvency: K (1 col)
    score_headers = ["Insurer", "Sector", "Total Prem (Cr)", "Claim Settl.", "13m Persist.", "61m Persist.", "Solvency"]
    col_spans = [(2, 5), (6, 6), (7, 7), (8, 8), (9, 9), (10, 10), (11, 11)]
    for (cs, ce), text in zip(col_spans, score_headers):
        if ce > cs:
            ws_dash.merge_cells(start_row=45, start_column=cs, end_row=45, end_column=ce)
        c = ws_dash.cell(45, cs, text)
        c.font = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
        c.fill = SUB_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for cc in range(cs, ce + 1):
            ws_dash.cell(45, cc).border = CARD_BORDER

    for idx in range(6):
        r_dash = 46 + idx
        r_src = t5_hdr + 1 + idx
        ws_dash.merge_cells(start_row=r_dash, start_column=2, end_row=r_dash, end_column=5)
        mappings = [
            (2, f"=Data_Tables!I{r_src}", None, "left"),
            (6, f"=Data_Tables!J{r_src}", None, "center"),
            (7, f"=Data_Tables!K{r_src}", "#,##0", "right"),
            (8, f"=Data_Tables!M{r_src}/100", "0.00%", "right"),
            (9, f"=Data_Tables!N{r_src}/100", "0.0%", "right"),
            (10, f"=Data_Tables!O{r_src}/100", "0.0%", "right"),
            (11, f"=Data_Tables!P{r_src}", "0.00", "right"),
        ]
        for c_idx, formula, nfmt, align in mappings:
            cell = ws_dash.cell(r_dash, c_idx, formula)
            cell.font = Font(name="Calibri", size=9.5, color="1E293B")
            cell.alignment = Alignment(horizontal=align, vertical="center")
            if nfmt:
                cell.number_format = nfmt
        for cc in range(2, 12):
            c = ws_dash.cell(r_dash, cc)
            c.fill = PatternFill("solid", fgColor=CARD_BG if idx % 2 == 0 else "F8FAFC")
            c.border = CARD_BORDER

    ws_dash.merge_cells("M45:V45")
    sub_r = ws_dash["M45"]
    sub_r.value = "Verified Insights (SQL Queries & Reconciliation Audit)"
    sub_r.font = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
    sub_r.fill = SUB_FILL
    sub_r.alignment = Alignment(horizontal="center", vertical="center")
    for cc in range(13, 23):
        ws_dash.cell(45, cc).border = CARD_BORDER

    insights = [
        "1. Private Surge: Private share hit 44.8% in Life (+17.4 pts vs FY16) & 64.6% in Non-Life (+22.4 pts).",
        "2. Health Boom: Stand-Alone Health grew from 4.3% to 12.3% of Non-Life (+16.1% YoY in FY25).",
        "3. Trust & Retention: Top private life firms settle >99.3% death claims & retain 80-83% at 13m (LIC: 64.1%).",
        "4. Public Losses: 4 Public General insurers lost Rs 1.34 Lakh Cr cumulatively over 7 years (FY19-FY25).",
        "5. Solvency Alert: Oriental (-1.03), National (-0.67), & United India (-0.65) are below IRDAI's 1.50 floor.",
        "6. Audit Proof: 265 checks passed; 25 flagged & traced to Exide/HDFC ERGO mergers & Star Health subtotal gap.",
    ]
    for idx, line in enumerate(insights):
        r_dash = 46 + idx
        ws_dash.merge_cells(start_row=r_dash, start_column=13, end_row=r_dash, end_column=22)
        c = ws_dash.cell(r_dash, 13, line)
        c.font = Font(name="Calibri", size=9, color="1E293B")
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
        for cc in range(13, 23):
            ws_dash.cell(r_dash, cc).fill = PatternFill("solid", fgColor=CARD_BG if idx % 2 == 0 else "F8FAFC")
            ws_dash.cell(r_dash, cc).border = CARD_BORDER

    ws_dash.page_setup.orientation = ws_dash.ORIENTATION_LANDSCAPE
    ws_dash.page_setup.paperSize = ws_dash.PAPERSIZE_A3
    ws_dash.sheet_properties.pageSetUpPr.fitToPage = True
    ws_dash.page_setup.fitToWidth = 1
    ws_dash.page_setup.fitToHeight = 1

    # ------------------------------------------------------------------
    # TAB 3: Validation_Audit
    # ------------------------------------------------------------------
    ws_val = wb.create_sheet("Validation_Audit")
    vh, ve = write_df_block(ws_val, df_val, start_row=1, start_col=1, title="Automated Reconciliation & Accounting Identity Audit")
    status_col = list(df_val.columns).index("status") + 1
    for r in range(vh + 1, ve + 1):
        sc = ws_val.cell(r, status_col)
        if sc.value == "PASS":
            sc.fill = PatternFill("solid", fgColor=GREEN_BG)
            sc.font = Font(name="Calibri", size=9.5, bold=True, color=ACCENT_GREEN)
        else:
            sc.fill = PatternFill("solid", fgColor=AMBER_BG)
            sc.font = Font(name="Calibri", size=9.5, bold=True, color="B9770E")
    for col_idx in range(1, len(df_val.columns) + 1):
        ws_val.column_dimensions[get_column_letter(col_idx)].width = 24 if col_idx < len(df_val.columns) else 65
    ws_val.freeze_panes = f"A{vh + 1}"

    wb.save(OUT_XLSX)
    print(f"Dashboard saved successfully to: {OUT_XLSX}")


if __name__ == "__main__":
    main()
