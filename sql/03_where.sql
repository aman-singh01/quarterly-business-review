-- Where the change happened. Every table covers all Jim Beam sales, so each adds up to the same total.
CREATE OR REPLACE TABLE by_chain AS
SELECT chain, sum(dollars) FILTER (is_beam AND period = 'before') AS beam_before,
       sum(dollars) FILTER (is_beam AND period = 'now') AS beam_now,
       sum(dollars) FILTER (period = 'before') AS all_before, sum(dollars) FILTER (period = 'now') AS all_now
FROM sales WHERE period IS NOT NULL GROUP BY chain ORDER BY beam_now - beam_before;

CREATE OR REPLACE TABLE by_range AS
SELECT range_type, sum(dollars_before) AS dollars_before, sum(dollars_now) AS dollars_now FROM product GROUP BY 1;

CREATE OR REPLACE TABLE by_account AS
SELECT account, store_name, city, county, chain,
       coalesce(sum(dollars) FILTER (is_beam AND period = 'before'), 0) AS beam_before,
       coalesce(sum(dollars) FILTER (is_beam AND period = 'now'), 0) AS beam_now,
       coalesce(sum(dollars) FILTER (period = 'before'), 0) AS all_before,
       coalesce(sum(dollars) FILTER (period = 'now'), 0) AS all_now
FROM sales WHERE period IS NOT NULL GROUP BY ALL HAVING beam_before > 0 OR beam_now > 0;

CREATE OR REPLACE TABLE quarterly AS
SELECT qtr, sum(dollars) FILTER (is_beam) AS beam, sum(dollars) AS market,
       sum(dollars) FILTER (is_beam) / sum(dollars) AS share,
       sum(dollars) FILTER (is_beam AND range_type = 'Core') AS beam_core,
       count(DISTINCT account) FILTER (is_beam) AS accounts
FROM sales WHERE qtr < '2026-10-01' GROUP BY qtr ORDER BY qtr;

-- Accounts that stock each large core product, and what one account buys.
CREATE OR REPLACE TABLE reach AS
SELECT item_no, item, ml, count(DISTINCT account) FILTER (period = 'before') AS accounts_before,
       count(DISTINCT account) FILTER (period = 'now') AS accounts_now,
       sum(dollars) FILTER (period = 'before') AS dollars_before, sum(dollars) FILTER (period = 'now') AS dollars_now
FROM sales WHERE is_beam AND range_type = 'Core' AND period IS NOT NULL
GROUP BY ALL HAVING sum(dollars) FILTER (period = 'before') >= 75000 ORDER BY dollars_before DESC;

-- Straight bourbon by product whoever supplies it, so a brand that changed supplier is not a gain.
CREATE OR REPLACE TABLE bourbon AS
SELECT item_no, item, ml, bool_or(is_beam) AS is_beam,
       coalesce(sum(dollars) FILTER (period = 'before'), 0) AS dollars_before,
       coalesce(sum(dollars) FILTER (period = 'now'), 0) AS dollars_now
FROM sales WHERE category = 'STRAIGHT BOURBON WHISKIES' AND period IS NOT NULL
GROUP BY item_no, item, ml ORDER BY dollars_now - dollars_before DESC;

-- Jim Beam's share of what Hy-Vee and everyone else buys, by quarter.
CREATE OR REPLACE TABLE hyvee_share AS
SELECT qtr, chain = 'Hy-Vee' AS is_hyvee, sum(dollars) FILTER (is_beam) AS beam,
       coalesce(sum(dollars) FILTER (is_beam AND range_type = 'Core'), 0) AS beam_core, sum(dollars) AS all_sales
FROM sales WHERE qtr < '2026-10-01' GROUP BY 1, 2 ORDER BY 1, 2;

-- Did it continue? October and November, after the quarter reviewed.
CREATE OR REPLACE TABLE after_quarter AS
SELECT chain = 'Hy-Vee' AS is_hyvee,
       sum(dollars) FILTER (sold_on BETWEEN '2025-10-01' AND '2025-11-30') AS beam_2025,
       sum(dollars) FILTER (sold_on BETWEEN '2026-10-01' AND '2026-11-30') AS beam_2026
FROM sales WHERE is_beam GROUP BY 1 ORDER BY 1;

CREATE OR REPLACE TABLE limited AS
SELECT CASE WHEN item LIKE '%BOOKERS%' THEN 'Booker''s'
            WHEN regexp_matches(item, 'PRIVATE SELECT|SINGLE BARREL SELECT|BARREL BUY') THEN 'Barrel picks'
            ELSE 'Gift packs and other releases' END AS limited_group,
       sum(dollars_before) AS dollars_before, sum(dollars_now) AS dollars_now
FROM product WHERE range_type = 'Limited' GROUP BY 1 ORDER BY 2 DESC;

-- Regular products stocked by fewer accounts outside Hy-Vee (kept separate so the what-if does not count Hy-Vee twice).
CREATE OR REPLACE TABLE listings AS
SELECT item_no, item, ml, count(DISTINCT account) FILTER (period = 'before') AS accounts_before,
       count(DISTINCT account) FILTER (period = 'now') AS accounts_now,
       sum(dollars) FILTER (period = 'now') / nullif(count(DISTINCT account) FILTER (period = 'now'), 0) AS dollars_per_account
FROM sales WHERE is_beam AND range_type = 'Core' AND chain <> 'Hy-Vee' AND period IS NOT NULL
GROUP BY ALL HAVING sum(dollars) FILTER (period = 'before') >= 50000 AND accounts_now < accounts_before
ORDER BY (accounts_before - accounts_now) * dollars_per_account DESC LIMIT 10;

-- Straight bourbon at Hy-Vee: who grew while Jim Beam fell.
CREATE OR REPLACE TABLE hyvee_bourbon AS
SELECT item, ml, is_beam, coalesce(sum(dollars) FILTER (period = 'before'), 0) AS dollars_before,
       coalesce(sum(dollars) FILTER (period = 'now'), 0) AS dollars_now
FROM sales WHERE chain = 'Hy-Vee' AND category = 'STRAIGHT BOURBON WHISKIES' AND period IS NOT NULL
GROUP BY ALL ORDER BY dollars_now - dollars_before DESC;
