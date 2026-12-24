-- Inputs for luck_and_forecast.py. Core range only, because limited releases arrive in bursts.
CREATE OR REPLACE TABLE store_core AS
SELECT account, chain = 'Hy-Vee' AS is_hyvee,
       coalesce(sum(dollars) FILTER (is_beam AND range_type = 'Core' AND period = 'before'), 0) AS beam_before,
       coalesce(sum(dollars) FILTER (is_beam AND range_type = 'Core' AND period = 'now'), 0) AS beam_now,
       coalesce(sum(dollars) FILTER (period = 'before'), 0) AS all_before, coalesce(sum(dollars) FILTER (period = 'now'), 0) AS all_now,
       coalesce(sum(dollars) FILTER (is_beam AND range_type = 'Core' AND sold_on BETWEEN '2024-10-01' AND '2025-09-30'), 0) AS beam_year_before,
       coalesce(sum(dollars) FILTER (is_beam AND range_type = 'Core' AND sold_on BETWEEN '2025-10-01' AND '2026-09-30'), 0) AS beam_year_now,
       coalesce(sum(dollars) FILTER (sold_on BETWEEN '2024-10-01' AND '2025-09-30'), 0) AS all_year_before,
       coalesce(sum(dollars) FILTER (sold_on BETWEEN '2025-10-01' AND '2026-09-30'), 0) AS all_year_now
FROM sales WHERE sold_on BETWEEN '2024-10-01' AND '2026-09-30' GROUP BY ALL ORDER BY account;

-- Core share by supplier at Hy-Vee and elsewhere. Each product counts under its latest supplier in both years.
CREATE OR REPLACE TABLE suppliers AS
WITH v AS (SELECT item_no, max_by(vendor_no, sold_on) AS vendor_no FROM raw GROUP BY 1),
     n AS (SELECT vendor_no, max_by(vendor, sold_on) AS supplier FROM raw GROUP BY 1),
     t AS (SELECT chain = 'Hy-Vee' AS h, period, sum(dollars) AS total FROM sales WHERE period IS NOT NULL GROUP BY ALL),
     s AS (SELECT v.vendor_no, chain = 'Hy-Vee' AS h, period, sum(dollars) AS d FROM sales JOIN v USING (item_no)
           WHERE period IS NOT NULL AND range_type = 'Core' GROUP BY ALL)
SELECT n.supplier, sum(d) FILTER (h AND period = 'before') AS hyvee_before, sum(d) FILTER (h AND period = 'now') AS hyvee_now,
       sum(d / total) FILTER (h AND period = 'before') AS hyvee_share_before, sum(d / total) FILTER (h AND period = 'now') AS hyvee_share_now,
       sum(d / total) FILTER (NOT h AND period = 'before') AS other_share_before, sum(d / total) FILTER (NOT h AND period = 'now') AS other_share_now
FROM s JOIN t USING (h, period) JOIN n USING (vendor_no)
GROUP BY n.supplier HAVING hyvee_before >= 500000 ORDER BY hyvee_share_now / hyvee_share_before;

CREATE OR REPLACE TABLE core_monthly AS
SELECT month, sum(dollars) FILTER (is_beam AND range_type = 'Core') AS beam_core, sum(dollars) AS market,
       count(DISTINCT sold_on) AS trading_days
FROM sales GROUP BY month ORDER BY month;
