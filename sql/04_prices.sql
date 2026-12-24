-- Did rivals get cheaper? First: does every store pay the same price for a product on the same day?
CREATE OR REPLACE TABLE same_price AS
SELECT count(*) AS product_days, count(*) FILTER (hi <= lo * 1.001) AS one_price
FROM (SELECT item_no, sold_on, min(dollars / bottles) AS lo, max(dollars / bottles) AS hi
      FROM sales WHERE period IS NOT NULL AND bottles > 0 AND dollars > 0
      GROUP BY item_no, sold_on HAVING count(DISTINCT account) > 1);

-- Each straight bourbon at Hy-Vee and elsewhere, with its price per bottle in both quarters.
CREATE OR REPLACE TABLE bourbon_prices AS
SELECT chain = 'Hy-Vee' AS is_hyvee, item_no, item, ml, range_type, is_beam,
       coalesce(sum(dollars) FILTER (period = 'before'), 0) AS dollars_before, coalesce(sum(dollars) FILTER (period = 'now'), 0) AS dollars_now,
       coalesce(sum(bottles) FILTER (period = 'before'), 0) AS bottles_before, coalesce(sum(bottles) FILTER (period = 'now'), 0) AS bottles_now
FROM (SELECT * EXCLUDE is_beam, bool_or(is_beam) OVER (PARTITION BY item_no) AS is_beam FROM sales
      WHERE category = 'STRAIGHT BOURBON WHISKIES' AND period IS NOT NULL)
GROUP BY ALL HAVING dollars_before > 0 OR dollars_now > 0;

-- Price change on the same bottles: this year's bottles at this year's price against last year's price.
CREATE OR REPLACE TABLE price_index AS
SELECT is_hyvee, is_beam, count(*) AS products, sum(dollars_before) AS dollars_before, sum(dollars_now) AS dollars_now,
       sum(bottles_now * dollars_before / bottles_before) AS now_at_old_price
FROM bourbon_prices WHERE bottles_before > 0 AND bottles_now > 0 AND range_type = 'Core' GROUP BY ALL ORDER BY 1 DESC, 2 DESC;

-- Where rivals' extra bourbon sales at Hy-Vee came from.
CREATE OR REPLACE TABLE rival_gain AS
SELECT CASE WHEN bottles_before <= 0 THEN 'New at Hy-Vee' WHEN bottles_now <= 0 THEN 'No longer bought'
            WHEN dollars_now / bottles_now < 0.995 * dollars_before / bottles_before THEN 'Price went down'
            WHEN dollars_now / bottles_now > 1.005 * dollars_before / bottles_before THEN 'Price went up'
            ELSE 'Same price' END AS price_group,
       count(*) AS products, sum(dollars_before) AS dollars_before, sum(dollars_now) AS dollars_now
FROM bourbon_prices WHERE is_hyvee AND NOT is_beam GROUP BY 1 ORDER BY sum(dollars_now - dollars_before) DESC;
