-- Ohio public universities: IPEDS student success metrics (SQLite)
-- Tables: institutions, retention (EF Part D), graduation (DRVGR)

-- Q1. Statewide first-year retention, weighted by cohort size (not a simple average)
SELECT year - 1 AS entering_fall,
       ROUND(100.0 * SUM(RET_NMF) / SUM(RRFTCTA), 1) AS state_retention_pct,
       SUM(RRFTCTA) AS students_in_cohort
FROM retention GROUP BY year ORDER BY year;

-- Q2. Entering first-time, full-time cohort growth, Fall 2018 -> Fall 2024
SELECT short,
       MAX(CASE WHEN year = 2018 THEN GRCOHRT END) AS fall_2018,
       MAX(CASE WHEN year = 2024 THEN GRCOHRT END) AS fall_2024,
       ROUND(100.0 * (MAX(CASE WHEN year = 2024 THEN GRCOHRT END)
                    - MAX(CASE WHEN year = 2018 THEN GRCOHRT END))
                    / MAX(CASE WHEN year = 2018 THEN GRCOHRT END), 1) AS pct_change
FROM retention GROUP BY short ORDER BY pct_change DESC;

-- Q3. Cohort-matched link: Fall 2018 cohort's first-year retention vs. its 6-year graduation rate
SELECT r.short, r.RET_PCF AS retention_fall2018_cohort, g.GBA6RTT AS grad6_fall2018_cohort
FROM retention r JOIN graduation g ON g.UNITID = r.UNITID
WHERE r.year = 2019 AND g.year = 2024 ORDER BY grad6_fall2018_cohort DESC;

-- Q4. On-time (4-year) vs. 6-year bachelor's completion, Fall 2018 cohort
SELECT short, GBA4RTT AS grad4, GBA6RTT AS grad6, GBA6RTT - GBA4RTT AS gap_pts
FROM graduation WHERE year = 2024 ORDER BY gap_pts DESC;

-- Q5. Equity gaps, Fall 2018 cohort: Pell vs. neither Pell nor Subsidized Loan
SELECT short, PGBA6RT AS pell, NRBA6RT AS no_pell_no_loan, NRBA6RT - PGBA6RT AS pell_gap,
       GBA6RTT AS grad6
FROM graduation WHERE year = 2024 ORDER BY pell_gap DESC;
