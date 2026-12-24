-- One row per invoice line, typed. `raw` is a view over the state's CSV files (see run_analysis.py).
CREATE OR REPLACE TABLE stores AS
WITH latest AS (
    SELECT store_no, max_by(store_name, sold_on) AS store_name, upper(max_by(store_city, sold_on)) AS city,
           max_by(zip, sold_on) AS zip, max_by(county, sold_on) AS county,
           upper(max_by(store_address, sold_on)) AS address, min(sold_on) AS first_sale, max(sold_on) AS last_sale
    FROM raw GROUP BY store_no)
SELECT *, regexp_extract(address, '^[0-9]+') AS house_no,
       -- "375 SOUTH JORDAN CREEK PARKWAY" and "375 S JORDAN CREEK PKWY" must match.
       list_reduce([['\bSOUTH\b', 'S'], ['\bNORTH\b', 'N'], ['\bEAST\b', 'E'], ['\bWEST\b', 'W'],
                    ['\bPARKWAY\b', 'PKWY'], ['\bSTREET\b', 'ST'], ['\bAVENUE\b', 'AVE'], ['\bROAD\b', 'RD'],
                    ['\bDRIVE\b', 'DR'], ['\bHIGHWAY\b', 'HWY'], ['\b(STE|SUITE|UNIT)\b.*$', ''], ['[^A-Z0-9]', '']],
                   lambda a, r: [regexp_replace(a[1], r[1], r[2], 'g'), ''], [address, ''])[1] AS address_key
FROM latest;

-- Trap: a store that gets a new account number looks like a lost customer. Link old to new when the new
-- number starts 30 days before to 180 days after the old one stops, and either the cleaned address matches,
-- or the house number and postcode match and the store name is nearly the same.
CREATE OR REPLACE TABLE renumbered AS
SELECT o.store_no AS old_no, min_by(n.store_no, n.first_sale) AS new_no
FROM stores o JOIN stores n
  ON o.city = n.city AND o.store_no <> n.store_no
 AND (o.address_key = n.address_key
      OR (o.house_no <> '' AND o.house_no = n.house_no AND o.zip = n.zip
          AND jaro_winkler_similarity(upper(o.store_name), upper(n.store_name)) > 0.88))
WHERE n.first_sale > o.first_sale
  AND n.first_sale > o.last_sale - INTERVAL 30 DAY
  AND n.first_sale <= o.last_sale + INTERVAL 180 DAY
GROUP BY o.store_no;

CREATE OR REPLACE TABLE accounts AS
WITH RECURSIVE hop AS (
    SELECT store_no, store_no AS current_no, 0 AS k FROM stores
    UNION ALL
    SELECT h.store_no, r.new_no, h.k + 1 FROM hop h JOIN renumbered r ON h.current_no = r.old_no WHERE h.k < 5
), last_no AS (SELECT store_no, max_by(current_no, k) AS account FROM hop GROUP BY store_no)
SELECT l.store_no, l.account, s.store_name, s.city, s.county,
       CASE WHEN upper(s.store_name) LIKE 'HY-VEE%' THEN 'Hy-Vee'
            WHEN upper(s.store_name) LIKE 'FAREWAY%' THEN 'Fareway'
            WHEN upper(s.store_name) LIKE 'CASEY%' THEN 'Casey''s'
            WHEN upper(s.store_name) LIKE 'KWIK%' THEN 'Kwik Star / Kwik Spirits'
            WHEN upper(s.store_name) LIKE 'COSTCO%' THEN 'Costco'
            WHEN upper(s.store_name) LIKE 'SAM''S%' THEN 'Sam''s Club'
            WHEN upper(s.store_name) LIKE 'WAL-MART%' OR upper(s.store_name) LIKE 'WALMART%' THEN 'Walmart'
            WHEN upper(s.store_name) LIKE 'TARGET%' THEN 'Target'
            ELSE 'Independent or other' END AS chain
FROM last_no l JOIN stores s ON s.store_no = l.account;

-- Each product keeps its latest name, size and category in every period. A product is "limited" when the
-- state files it under temporary and specialty packages, or its name marks an allocated or barrel-pick release.
CREATE OR REPLACE TABLE items AS
WITH i AS (
    SELECT item_no, max_by(item, sold_on) AS item, max_by(ml, sold_on) AS ml, max_by(category, sold_on) AS category
    FROM raw GROUP BY item_no)
SELECT *, CASE WHEN category = 'TEMPORARY & SPECIALTY PACKAGES'
                 OR regexp_matches(item, '^HA |BOOKERS|LITTLE BOOK|PRIVATE SELECT|SINGLE BARREL SELECT|BARREL BUY')
               THEN 'Limited' ELSE 'Core' END AS range_type
FROM i;

-- The two quarters compared: July to September 2026 (now) and 2025 (before).
CREATE OR REPLACE TABLE sales AS
SELECT r.sold_on, date_trunc('month', r.sold_on)::DATE AS month, date_trunc('quarter', r.sold_on)::DATE AS qtr,
       CASE WHEN r.sold_on >= '2026-07-01' AND r.sold_on < '2026-10-01' THEN 'now'
            WHEN r.sold_on >= '2025-07-01' AND r.sold_on < '2025-10-01' THEN 'before' END AS period,
       a.account, a.store_name, a.city, a.county, a.chain, r.store_no,
       i.item_no, i.item, i.ml, i.category, i.range_type,
       r.vendor_no = '065' AS is_beam, r.bottles, r.dollars, r.liters
FROM raw r JOIN accounts a USING (store_no) JOIN items i USING (item_no);
