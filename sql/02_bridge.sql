-- Jim Beam Brands, one row per product with both quarters side by side.
CREATE OR REPLACE TABLE product AS
SELECT item_no, item, ml, category, range_type,
       coalesce(sum(liters)  FILTER (period = 'before'), 0) AS liters_before,
       coalesce(sum(liters)  FILTER (period = 'now'), 0)    AS liters_now,
       coalesce(sum(dollars) FILTER (period = 'before'), 0) AS dollars_before,
       coalesce(sum(dollars) FILTER (period = 'now'), 0)    AS dollars_now
FROM sales WHERE is_beam AND period IS NOT NULL
GROUP BY ALL HAVING dollars_before > 0 OR dollars_now > 0;

-- Split the change into parts that add up exactly.
--   volume : litres change of products sold in both quarters x last year's average price
--   mix    : the rest of the litres effect, because dearer or cheaper products moved more
--   price  : change in price per litre x litres sold now
--   came in / dropped out : products sold in only one of the two quarters
CREATE OR REPLACE TABLE bridge AS
WITH both_q AS (SELECT * FROM product WHERE liters_before > 0 AND liters_now > 0),
avg_price AS (SELECT sum(dollars_before) / sum(liters_before) AS p FROM both_q),
t AS (SELECT sum(liters_now - liters_before) * any_value(p) AS volume,
             sum((liters_now - liters_before) * dollars_before / liters_before) AS vol_and_mix,
             sum(dollars_now - liters_now * dollars_before / liters_before) AS price
      FROM both_q, avg_price)
SELECT (SELECT sum(dollars_before) FROM product) AS before,
       (SELECT -sum(dollars_before) FROM product WHERE liters_now <= 0) AS dropped_out,
       (SELECT sum(dollars_now) FROM product WHERE liters_before <= 0) AS came_in,
       volume, vol_and_mix - volume AS mix, price,
       (SELECT sum(dollars_now) FROM product) AS now
FROM t;
