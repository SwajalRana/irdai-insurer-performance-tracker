-- ============================================================================
-- IRDAI INDIAN INSURER PERFORMANCE TRACKER (FY 2015-16 to FY 2024-25)
-- 10 Analytical SQL Queries for Portfolio Evidence & Executive Dashboard
-- ============================================================================

-- @name: 01_industry_10yr_trend
-- Q1: How has India's Life vs. Non-Life insurance industry grown over 10 years,
--     and how has Private Sector market share shifted since FY 2015-16?
WITH life_yr AS (
    SELECT
        p.fiscal_year,
        SUM(p.total_premium_cr) AS life_total_cr,
        SUM(CASE WHEN d.sector = 'Private' THEN p.total_premium_cr ELSE 0 END) AS life_private_cr
    FROM fact_life_premium p
    JOIN dim_insurer d ON p.insurer_id = d.insurer_id
    GROUP BY p.fiscal_year
),
nonlife_yr AS (
    SELECT
        p.fiscal_year,
        SUM(p.gross_direct_premium_cr) AS nonlife_total_cr,
        SUM(CASE WHEN d.sector = 'Private' THEN p.gross_direct_premium_cr ELSE 0 END) AS nonlife_private_cr
    FROM fact_nonlife_premium p
    JOIN dim_insurer d ON p.insurer_id = d.insurer_id
    GROUP BY p.fiscal_year
)
SELECT
    l.fiscal_year,
    ROUND(l.life_total_cr, 2) AS life_premium_cr,
    ROUND(l.life_private_cr * 100.0 / NULLIF(l.life_total_cr, 0), 2) AS life_private_share_pct,
    ROUND(n.nonlife_total_cr, 2) AS nonlife_premium_cr,
    ROUND(n.nonlife_private_cr * 100.0 / NULLIF(n.nonlife_total_cr, 0), 2) AS nonlife_private_share_pct,
    ROUND(l.life_total_cr + n.nonlife_total_cr, 2) AS combined_industry_cr
FROM life_yr l
JOIN nonlife_yr n ON l.fiscal_year = n.fiscal_year
ORDER BY l.fiscal_year;


-- @name: 02_top10_life_insurers_growth
-- Q2: Which are the Top 10 Life Insurers in FY 2024-25 by Total Premium,
--     what is their market share, and how much did they grow over 5 years (vs FY 2019-20)?
WITH fy25 AS (
    SELECT insurer_id, total_premium_cr AS prem_24_25
    FROM fact_life_premium
    WHERE fiscal_year = '2024-25'
),
fy20 AS (
    SELECT insurer_id, total_premium_cr AS prem_19_20
    FROM fact_life_premium
    WHERE fiscal_year = '2019-20'
),
industry AS (
    SELECT SUM(prem_24_25) AS total_mkt FROM fy25
)
SELECT
    RANK() OVER (ORDER BY a.prem_24_25 DESC) AS market_rank,
    d.canonical_name,
    d.sector,
    ROUND(a.prem_24_25, 2) AS premium_2024_25_cr,
    ROUND(b.prem_19_20, 2) AS premium_2019_20_cr,
    ROUND(a.prem_24_25 * 100.0 / i.total_mkt, 2) AS market_share_pct,
    ROUND((a.prem_24_25 - b.prem_19_20) * 100.0 / NULLIF(b.prem_19_20, 0), 1) AS growth_5yr_pct
FROM fy25 a
JOIN dim_insurer d ON a.insurer_id = d.insurer_id
LEFT JOIN fy20 b ON a.insurer_id = b.insurer_id
CROSS JOIN industry i
WHERE a.prem_24_25 > 0
ORDER BY market_rank
LIMIT 10;


-- @name: 03_life_new_business_vs_renewal_mix
-- Q3: For active Life Insurers in FY 2024-25, what share of premium comes from
--     New Business vs. Renewal Policies?
SELECT
    d.canonical_name,
    d.sector,
    ROUND(p.total_premium_cr, 2) AS total_premium_cr,
    ROUND(p.new_business_premium_cr, 2) AS new_business_cr,
    ROUND(p.renewal_premium_cr, 2) AS renewal_cr,
    ROUND(p.new_business_premium_cr * 100.0 / NULLIF(p.total_premium_cr, 0), 2) AS new_business_mix_pct,
    ROUND(p.renewal_premium_cr * 100.0 / NULLIF(p.total_premium_cr, 0), 2) AS renewal_mix_pct
FROM fact_life_premium p
JOIN dim_insurer d ON p.insurer_id = d.insurer_id
WHERE p.fiscal_year = '2024-25'
  AND p.total_premium_cr > 0
ORDER BY p.total_premium_cr DESC;


-- @name: 04_life_death_claim_settlement
-- Q4: How reliably do Life Insurers settle individual death claims in FY 2024-25
--     (both by Claim Count Settlement Ratio and Benefit Amount Paid Ratio)?
SELECT
    d.canonical_name,
    d.sector,
    CAST(c.total_claims_policies AS INTEGER) AS total_claims,
    CAST(c.paid_policies AS INTEGER) AS claims_paid,
    CAST(c.repudiated_policies + c.rejected_policies AS INTEGER) AS claims_repudiated_or_rejected,
    ROUND(c.paid_policies * 100.0 / NULLIF(c.total_claims_policies, 0), 2) AS claim_settlement_count_pct,
    ROUND(c.paid_cr * 100.0 / NULLIF(c.total_claims_cr, 0), 2) AS claim_settlement_amount_pct,
    ROUND((c.repudiated_policies + c.rejected_policies) * 100.0 / NULLIF(c.total_claims_policies, 0), 2) AS repudiation_rejection_pct
FROM fact_life_death_claims c
JOIN dim_insurer d ON c.insurer_id = d.insurer_id
WHERE c.fiscal_year = '2024-25'
  AND c.total_claims_policies >= 100
ORDER BY claim_settlement_count_pct DESC, total_claims DESC;


-- @name: 05_life_persistency_drop_off
-- Q5: Which Life Insurers retain customers best from Year 1 (13th month) to
--     Year 5 (61st month) in FY 2024-25, and where is the steepest drop-off?
SELECT
    d.canonical_name,
    d.sector,
    ROUND(p.persistency_13m_pct, 2) AS persistency_13m_pct,
    ROUND(p.persistency_37m_pct, 2) AS persistency_37m_pct,
    ROUND(p.persistency_61m_pct, 2) AS persistency_61m_pct,
    ROUND(p.persistency_13m_pct - p.persistency_61m_pct, 2) AS drop_13m_to_61m_pts
FROM fact_life_persistency p
JOIN dim_insurer d ON p.insurer_id = d.insurer_id
WHERE p.fiscal_year = '2024-25'
  AND p.persistency_13m_pct IS NOT NULL
ORDER BY p.persistency_13m_pct DESC;


-- @name: 06_nonlife_segment_yoy_growth
-- Q6: How have Non-Life segments (Public General, Private General, Stand-Alone Health)
--     grown year-over-year, and who gained market share from FY 2015-16 to FY 2024-25?
WITH seg_yr AS (
    SELECT
        p.fiscal_year,
        CASE
            WHEN d.segment = 'Stand-Alone Health' THEN 'Stand-Alone Health (SAHI)'
            WHEN d.segment = 'Specialized' THEN 'Specialized (AIC/ECGC)'
            ELSE d.sector || ' General'
        END AS insurer_group,
        SUM(p.gross_direct_premium_cr) AS gdp_cr
    FROM fact_nonlife_premium p
    JOIN dim_insurer d ON p.insurer_id = d.insurer_id
    GROUP BY p.fiscal_year, insurer_group
),
with_share AS (
    SELECT
        fiscal_year,
        insurer_group,
        gdp_cr,
        SUM(gdp_cr) OVER (PARTITION BY fiscal_year) AS year_total_cr,
        LAG(gdp_cr) OVER (PARTITION BY insurer_group ORDER BY fiscal_year) AS prev_yr_cr
    FROM seg_yr
)
SELECT
    fiscal_year,
    insurer_group,
    ROUND(gdp_cr, 2) AS gross_direct_premium_cr,
    ROUND(gdp_cr * 100.0 / NULLIF(year_total_cr, 0), 2) AS segment_share_pct,
    ROUND((gdp_cr - prev_yr_cr) * 100.0 / NULLIF(prev_yr_cr, 0), 2) AS yoy_growth_pct
FROM with_share
ORDER BY fiscal_year, gross_direct_premium_cr DESC;


-- @name: 07_nonlife_underwriting_profit_vs_loss
-- Q7: Which Non-Life & Health insurers actually make an underwriting profit vs. loss,
--     looking at FY 2024-25 Combined Ratio and 7-year cumulative underwriting P&L?
WITH uw_7yr AS (
    SELECT
        insurer_id,
        SUM(net_earned_premium_cr) AS cum_7yr_nep_cr,
        SUM(underwriting_profit_loss_cr) AS cum_7yr_uw_pnl_cr
    FROM fact_nonlife_underwriting
    GROUP BY insurer_id
),
uw_25 AS (
    SELECT *
    FROM fact_nonlife_underwriting
    WHERE fiscal_year = '2024-25'
)
SELECT
    d.canonical_name,
    d.segment,
    d.sector,
    ROUND(u.net_earned_premium_cr, 2) AS nep_24_25_cr,
    ROUND(u.claims_incurred_net_cr * 100.0 / NULLIF(u.net_earned_premium_cr, 0), 1) AS claims_ratio_pct,
    ROUND(u.commission_and_expenses_cr * 100.0 / NULLIF(u.net_earned_premium_cr, 0), 1) AS expense_ratio_pct,
    ROUND((u.claims_incurred_net_cr + u.commission_and_expenses_cr) * 100.0 / NULLIF(u.net_earned_premium_cr, 0), 1) AS combined_ratio_pct,
    ROUND(u.underwriting_profit_loss_cr, 2) AS uw_pnl_24_25_cr,
    ROUND(c.cum_7yr_uw_pnl_cr, 2) AS cum_7yr_uw_pnl_cr
FROM uw_25 u
JOIN dim_insurer d ON u.insurer_id = d.insurer_id
JOIN uw_7yr c ON u.insurer_id = c.insurer_id
WHERE u.net_earned_premium_cr > 100
ORDER BY u.underwriting_profit_loss_cr DESC;


-- @name: 08_solvency_regulatory_watchlist
-- Q8: Which insurers breached IRDAI's minimum 1.50 Solvency Ratio floor at fiscal year-end
--     between FY 2019-20 and FY 2024-25, and how do insurers compare as of March 2025?
SELECT
    d.canonical_name,
    d.segment,
    d.sector,
    s.fiscal_year,
    ROUND(s.solvency_ratio, 2) AS march_solvency_ratio,
    CASE
        WHEN s.solvency_ratio < 1.50 THEN 'BREACH (< 1.50)'
        WHEN s.solvency_ratio < 1.75 THEN 'Watchlist (1.50 - 1.74)'
        ELSE 'Healthy (>= 1.75)'
    END AS regulatory_status
FROM fact_solvency s
JOIN dim_insurer d ON s.insurer_id = d.insurer_id
WHERE s.is_fy_end = 1
  AND s.fiscal_year >= '2019-20'
  AND (s.solvency_ratio < 1.75 OR s.fiscal_year = '2024-25')
ORDER BY s.fiscal_year DESC, s.solvency_ratio ASC;


-- @name: 09_grievance_resolution_24_25
-- Q9: Which Life and Non-Life insurers had the highest customer complaint volume
--     in FY 2024-25, and what % of total grievances did they resolve?
SELECT
    d.canonical_name,
    d.segment,
    d.sector,
    CAST(g.opening_balance AS INTEGER) AS opening_pending,
    CAST(g.actual_complaints AS INTEGER) AS new_complaints,
    CAST(g.opening_balance + g.actual_complaints AS INTEGER) AS total_to_resolve,
    CAST(g.resolved AS INTEGER) AS resolved_complaints,
    CAST(g.closing_balance AS INTEGER) AS closing_pending,
    ROUND(g.resolved * 100.0 / NULLIF(g.opening_balance + g.actual_complaints, 0), 2) AS resolution_rate_pct
FROM fact_grievances g
JOIN dim_insurer d ON g.insurer_id = d.insurer_id
WHERE g.fiscal_year = '2024-25'
  AND (g.opening_balance + g.actual_complaints) >= 500
ORDER BY total_to_resolve DESC
LIMIT 20;


-- @name: 10_life_top10_executive_scorecard
-- Q10: Multi-Table Executive Scorecard for Top 10 Life Insurers (FY 2024-25):
--      Combines Market Size, Claim Settlement, 13m Persistency, Solvency, and Grievance Resolution.
SELECT
    d.canonical_name,
    d.sector,
    ROUND(p.total_premium_cr, 2) AS total_premium_cr,
    ROUND(p.new_business_premium_cr, 2) AS new_business_cr,
    ROUND(c.paid_policies * 100.0 / NULLIF(c.total_claims_policies, 0), 2) AS death_claim_settlement_pct,
    ROUND(per.persistency_13m_pct, 2) AS persistency_13m_pct,
    ROUND(per.persistency_61m_pct, 2) AS persistency_61m_pct,
    ROUND(sol.solvency_ratio, 2) AS mar25_solvency,
    CAST(gr.actual_complaints AS INTEGER) AS fy25_complaints,
    ROUND(gr.resolved * 100.0 / NULLIF(gr.opening_balance + gr.actual_complaints, 0), 2) AS grievance_resolved_pct
FROM fact_life_premium p
JOIN dim_insurer d ON p.insurer_id = d.insurer_id
LEFT JOIN fact_life_death_claims c
    ON p.insurer_id = c.insurer_id AND p.fiscal_year = c.fiscal_year
LEFT JOIN fact_life_persistency per
    ON p.insurer_id = per.insurer_id AND p.fiscal_year = per.fiscal_year
LEFT JOIN fact_solvency sol
    ON p.insurer_id = sol.insurer_id AND sol.quarter_label = 'Mar 2025'
LEFT JOIN fact_grievances gr
    ON p.insurer_id = gr.insurer_id AND p.fiscal_year = gr.fiscal_year
WHERE p.fiscal_year = '2024-25'
  AND p.total_premium_cr > 0
ORDER BY p.total_premium_cr DESC
LIMIT 10;
