"""Run the SQL on the Iowa files and save every result table. Usage: python run_analysis.py <folder with the csv files>"""
import json
import sys
from pathlib import Path

import duckdb

from luck_and_forecast import backtest, luck

HERE = Path(__file__).parent
RAW = """CREATE OR REPLACE TABLE raw AS SELECT invoice_id, ordered_on::DATE AS sold_on, store_no, store_name, store_address,
 store_city, store_zip_code AS zip, county_name AS county, coalesce(category_name, 'UNKNOWN') AS category, vendor_number AS vendor_no, vendor_name AS vendor, item_no,
 im_desc AS item, bottle_volume_ml::DOUBLE AS ml, sales_bottles::DOUBLE AS bottles, sales_dollars::DOUBLE AS dollars,
 sales_liters::DOUBLE AS liters FROM read_csv('{}/**/*.csv', all_varchar = true, union_by_name = true)"""


def run(con):
    for f in sorted((HERE / "sql").glob("*.sql")):
        con.execute(f.read_text(encoding="utf-8"))


if __name__ == "__main__":
    con = duckdb.connect()
    con.execute("SET threads = 6")
    con.execute(RAW.format(Path(sys.argv[1]).as_posix()))
    run(con)
    order = {"product": "dollars_before DESC, item_no", "by_account": "beam_now - beam_before, account",
             "bourbon_prices": "is_hyvee DESC, dollars_now DESC, item_no"}
    for t in ["product", "bridge", "by_chain", "by_range", "by_account", "quarterly", "reach", "bourbon",
              "hyvee_share", "after_quarter", "limited", "listings", "hyvee_bourbon", "same_price", "bourbon_prices", "price_index", "rival_gain", "suppliers", "core_monthly"]:
        df = con.sql(f"FROM {t}" + (f" ORDER BY {order[t]}" if t in order else "")).df()
        df.to_csv(HERE / "results" / f"{t}.csv", index=False, float_format="%.6f")
    luck(con.sql("FROM store_core").df()).to_csv(HERE / "results" / "luck.csv", index=False, float_format="%.6f")
    core = con.sql("SELECT beam_core FROM quarterly ORDER BY qtr").df().beam_core.tolist()
    backtest(core).to_csv(HERE / "results" / "backtest.csv", index=False, float_format="%.6f")
    checks = con.sql("""SELECT (SELECT count(*) FROM raw) AS raw_lines, (SELECT count(*) FROM sales) AS joined_lines,
        (SELECT sum(dollars) FROM raw) AS raw_dollars, (SELECT sum(dollars) FROM sales) AS joined_dollars,
        (SELECT min(sold_on)::VARCHAR FROM raw) AS first_day, (SELECT max(sold_on)::VARCHAR FROM raw) AS last_day,
        (SELECT count(*) FROM renumbered) AS linked_accounts,
        (SELECT sum(dollars) FROM raw WHERE vendor_no = '065' AND sold_on BETWEEN '2025-07-01' AND '2025-09-30') AS beam_before,
        (SELECT sum(dollars) FROM raw WHERE vendor_no = '065' AND sold_on BETWEEN '2026-07-01' AND '2026-09-30') AS beam_now
        """).df().iloc[0].to_dict()
    (HERE / "results" / "checks.json").write_text(json.dumps(checks, indent=1, default=float))
    # Two related Tableau tables: a sales table and an account table joined on account.
    out = (HERE / "tableau").as_posix()
    con.execute(f"""COPY (SELECT month, account, range_type, CASE WHEN is_beam THEN 'Jim Beam Brands' ELSE 'Other suppliers' END AS supplier,
        CASE WHEN category = 'STRAIGHT BOURBON WHISKIES' THEN 'Straight bourbon' WHEN category LIKE '%WHISK%' OR category LIKE '%SCOTCH%'
             OR category LIKE '%BOURBON%' THEN 'Other whiskey' WHEN category LIKE '%TEQUILA%' THEN 'Tequila'
             WHEN category LIKE '%VODKA%' THEN 'Vodka' ELSE 'Everything else' END AS category_group,
        round(sum(dollars), 2) AS sales, round(sum(liters), 3) AS liters
        FROM sales WHERE month >= '2025-01-01' AND month < '2026-10-01' GROUP BY ALL ORDER BY ALL)
        TO '{out}/sales_monthly.csv' (HEADER)""")
    con.execute(f"""COPY (SELECT DISTINCT account, store_name, chain, city, county, 'Iowa' AS state FROM accounts
        WHERE account IN (SELECT account FROM sales WHERE month >= '2025-01-01') ORDER BY account) TO '{out}/accounts.csv' (HEADER)""")
    con.execute(f"COPY (SELECT * FROM product ORDER BY dollars_before DESC) TO '{out}/products.csv' (HEADER)")
