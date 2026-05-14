-- ============================================================
-- financial_queries.sql
-- Core analytical queries for FP&A reporting
-- Author: Shree Hari Stalin
-- Project: Automated Financial Reporting System
-- ============================================================


-- ── 1. Monthly P&L Summary: Budget vs Actual (Company-wide) ──────────────────
CREATE VIEW IF NOT EXISTS vw_monthly_pnl AS
SELECT
    r.year,
    r.month,
    r.budget_revenue                                        AS budget_revenue,
    r.actual_revenue                                        AS actual_revenue,
    ROUND(r.actual_revenue - r.budget_revenue, 2)          AS revenue_variance,
    ROUND((r.actual_revenue - r.budget_revenue)
          / r.budget_revenue * 100, 2)                     AS revenue_variance_pct,
    SUM(b.amount)                                          AS total_budget_opex,
    SUM(a.amount)                                          AS total_actual_opex,
    ROUND(SUM(a.amount) - SUM(b.amount), 2)                AS opex_variance,
    ROUND((SUM(a.amount) - SUM(b.amount))
          / SUM(b.amount) * 100, 2)                        AS opex_variance_pct,
    ROUND(r.actual_revenue - SUM(a.amount), 2)             AS actual_ebitda,
    ROUND(r.budget_revenue - SUM(b.amount), 2)             AS budget_ebitda
FROM fact_revenue r
JOIN fact_budget  b ON b.year = r.year AND b.month = r.month
JOIN fact_actuals a ON a.year = r.year AND a.month = r.month
                    AND a.dept_id = b.dept_id AND a.cat_id = b.cat_id
GROUP BY r.year, r.month, r.budget_revenue, r.actual_revenue;


-- ── 2. Department Variance Report ────────────────────────────────────────────
CREATE VIEW IF NOT EXISTS vw_dept_variance AS
SELECT
    b.year,
    b.month,
    d.dept_name,
    ROUND(SUM(b.amount), 2)                                AS budget_opex,
    ROUND(SUM(a.amount), 2)                                AS actual_opex,
    ROUND(SUM(a.amount) - SUM(b.amount), 2)                AS variance,
    ROUND((SUM(a.amount) - SUM(b.amount))
          / SUM(b.amount) * 100, 2)                        AS variance_pct,
    CASE
        WHEN (SUM(a.amount) - SUM(b.amount)) / SUM(b.amount) > 0.05 THEN 'OVER BUDGET'
        WHEN (SUM(a.amount) - SUM(b.amount)) / SUM(b.amount) < -0.05 THEN 'UNDER BUDGET'
        ELSE 'ON TRACK'
    END                                                    AS status
FROM fact_budget  b
JOIN fact_actuals a ON a.year = b.year AND a.month = b.month
                    AND a.dept_id = b.dept_id AND a.cat_id = b.cat_id
JOIN dim_department d ON d.dept_id = b.dept_id
GROUP BY b.year, b.month, d.dept_name;


-- ── 3. Cost Category Breakdown ────────────────────────────────────────────────
CREATE VIEW IF NOT EXISTS vw_category_breakdown AS
SELECT
    b.year,
    b.month,
    c.cat_name,
    ROUND(SUM(b.amount), 2)                                AS budget_amount,
    ROUND(SUM(a.amount), 2)                                AS actual_amount,
    ROUND(SUM(a.amount) - SUM(b.amount), 2)                AS variance,
    ROUND((SUM(a.amount) - SUM(b.amount))
          / SUM(b.amount) * 100, 2)                        AS variance_pct
FROM fact_budget  b
JOIN fact_actuals a ON a.year = b.year AND a.month = b.month
                    AND a.dept_id = b.dept_id AND a.cat_id = b.cat_id
JOIN dim_cost_category c ON c.cat_id = b.cat_id
GROUP BY b.year, b.month, c.cat_name;


-- ── 4. YTD Cumulative Summary ─────────────────────────────────────────────────
CREATE VIEW IF NOT EXISTS vw_ytd_summary AS
SELECT
    year,
    month,
    ROUND(SUM(budget_revenue) OVER (PARTITION BY year ORDER BY month), 2)  AS ytd_budget_revenue,
    ROUND(SUM(actual_revenue) OVER (PARTITION BY year ORDER BY month), 2)  AS ytd_actual_revenue,
    ROUND(SUM(total_budget_opex) OVER (PARTITION BY year ORDER BY month), 2) AS ytd_budget_opex,
    ROUND(SUM(total_actual_opex) OVER (PARTITION BY year ORDER BY month), 2) AS ytd_actual_opex,
    ROUND(SUM(actual_ebitda) OVER (PARTITION BY year ORDER BY month), 2)   AS ytd_actual_ebitda,
    ROUND(SUM(budget_ebitda) OVER (PARTITION BY year ORDER BY month), 2)   AS ytd_budget_ebitda
FROM vw_monthly_pnl;


-- ── 5. Top Overspend Alert: Dept x Category ───────────────────────────────────
-- (run directly, not a view — used for alert flagging in Python)
-- SELECT
--     d.dept_name,
--     c.cat_name,
--     ROUND(SUM(b.amount), 2)                            AS ytd_budget,
--     ROUND(SUM(a.amount), 2)                            AS ytd_actual,
--     ROUND(SUM(a.amount) - SUM(b.amount), 2)            AS ytd_variance,
--     ROUND((SUM(a.amount) - SUM(b.amount))
--           / SUM(b.amount) * 100, 2)                    AS variance_pct
-- FROM fact_budget  b
-- JOIN fact_actuals a ON a.dept_id = b.dept_id AND a.cat_id = b.cat_id
--                     AND a.year = b.year AND a.month = b.month
-- JOIN dim_department   d ON d.dept_id = b.dept_id
-- JOIN dim_cost_category c ON c.cat_id  = b.cat_id
-- GROUP BY d.dept_name, c.cat_name
-- HAVING variance_pct > 10
-- ORDER BY ytd_variance DESC
-- LIMIT 10;
