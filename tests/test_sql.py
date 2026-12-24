"""The SQL checked on a few made-up sales with known answers. No download needed."""
import sys
from pathlib import Path

import duckdb
import pandas as pd
import pytest

sys.path.insert(0, str(Path(__file__).parent.parent))
from luck_and_forecast import backtest, forecast, luck  # noqa: E402
from run_analysis import run  # noqa: E402

# invoice, date, store, name, address, city, zip, county, category, vendor, item, name, ml, bottles, dollars, liters
B, V = "STRAIGHT BOURBON WHISKIES", "AMERICAN VODKAS"
ROWS = [
    ("1", "2025-07-05", "1", "WALL SPIRITS", "10 SOUTH OAK PARKWAY", "AMES", "50010", "STORY", B, "065", "A", "BEAM A", 1000, 10, 200, 10),
    ("2", "2026-07-05", "9", "WALL SPIRITS", "10 S OAK PKWY", "AMES", "50010", "STORY", B, "065", "A", "BEAM A", 1000, 6, 132, 6),
    ("3", "2025-07-06", "2", "HY-VEE 2", "5 MAIN ST", "AMES", "50010", "STORY", V, "065", "C", "BEAM C", 1000, 10, 100, 10),
    ("4", "2026-07-06", "2", "HY-VEE 2", "5 MAIN ST", "AMES", "50010", "STORY", V, "065", "C", "BEAM C", 1000, 12, 120, 12),
    ("5", "2025-08-01", "2", "HY-VEE 2", "5 MAIN ST", "AMES", "50010", "STORY", B, "065", "L", "BOOKERS X", 750, 4, 80, 3),
    ("6", "2026-08-01", "2", "HY-VEE 2", "5 MAIN ST", "AMES", "50010", "STORY", B, "065", "N", "BEAM NEW", 1000, 1, 30, 1),
    ("7", "2026-08-02", "2", "HY-VEE 2", "5 MAIN ST", "AMES", "50010", "STORY", B, "999", "R", "RIVAL", 1000, 5, 90, 5),
    ("8", "2026-02-01", "1", "WALL SPIRITS", "10 SOUTH OAK PARKWAY", "AMES", "50010", "STORY", B, "999", "R", "RIVAL", 1000, 1, 18, 1),
    ("9", "2026-02-03", "9", "WALL SPIRITS", "10 S OAK PKWY", "AMES", "50010", "STORY", B, "999", "R", "RIVAL", 1000, 1, 18, 1),
    ("10", "2026-02-04", "3", "OTHER SHOP", "12 S OAK PKWY", "AMES", "50010", "STORY", B, "999", "R", "RIVAL", 1000, 1, 18, 1),
]


@pytest.fixture(scope="module")
def con():
    c = duckdb.connect()
    c.execute("""CREATE TABLE raw (invoice_id VARCHAR, sold_on DATE, store_no VARCHAR, store_name VARCHAR, store_address VARCHAR,
      store_city VARCHAR, zip VARCHAR, county VARCHAR, category VARCHAR, vendor_no VARCHAR, item_no VARCHAR, item VARCHAR,
      ml DOUBLE, bottles DOUBLE, dollars DOUBLE, liters DOUBLE)""")
    c.executemany(f"INSERT INTO raw VALUES ({','.join('?' * 16)})", ROWS)
    c.execute("ALTER TABLE raw ADD COLUMN vendor VARCHAR; UPDATE raw SET vendor = 'V' || vendor_no")
    run(c)
    return c


def test_bridge_parts(con):
    b = con.sql("FROM bridge").df().iloc[0]
    # A fell 4 litres at $20, C rose 2 litres at $10; average price last year was 300 / 20 = $15.
    assert (b.before, b.now) == (380, 282)
    assert (b.dropped_out, b.came_in) == (-80, 30)
    assert b.volume == pytest.approx(-30)
    assert b.mix == pytest.approx(-30)
    assert b.price == pytest.approx(12)
    assert b.before + b.dropped_out + b.came_in + b.volume + b.mix + b.price == pytest.approx(b.now)


def test_new_account_number_is_not_a_lost_customer(con):
    rows = con.sql("SELECT account, beam_before, beam_now FROM by_account WHERE store_name = 'WALL SPIRITS'").fetchall()
    assert rows == [("9", 200, 132)]


def test_neighbour_is_not_linked(con):
    assert con.sql("SELECT account FROM accounts WHERE store_no = '3'").fetchall() == [("3",)]


def test_limited_rule(con):
    assert dict(con.sql("SELECT item_no, range_type FROM items").fetchall()) == {"A": "Core", "C": "Core", "L": "Limited", "N": "Core", "R": "Core"}


def test_customer_table_adds_up(con):
    assert con.sql("SELECT sum(beam_before), sum(beam_now) FROM by_chain").fetchall() == [(380, 282)]


def test_price_index_separates_price_from_volume(con):
    # Product A sold 10 bottles at $20, then 6 at $22: a 10% price rise, whatever happened to volume.
    r = con.sql("SELECT dollars_now / now_at_old_price - 1 FROM price_index WHERE NOT is_hyvee AND is_beam").fetchall()
    assert r[0][0] == pytest.approx(0.10)


def test_forecast_uses_no_future_data():
    y = [100, 120, 110, 140, 90, 108, 99, 126, 81]
    assert forecast(y, 7, 1, 2) == pytest.approx(81)  # every quarter falls 10%, so the forecast is exact
    assert forecast(y[:8] + [999], 7, 1, 2) == pytest.approx(81)
    b = backtest(y)
    assert b[(b.method == "Growth of the last 2 quarters") & (b.ahead == 1)].error.abs().max() < 1e-9


def stores(after):
    n = 200
    return pd.DataFrame({"is_hyvee": [i % 2 == 0 for i in range(n)], **{f"beam_{p}": [100 + i % 7 for i in range(n)] for p in ("before", "year_before")},
                         **{f"beam_{p}": [(after if i % 2 == 0 else 1) * (100 + (i * 3) % 7) for i in range(n)] for p in ("now", "year_now")},
                         **{f"all_{p}": [1000.0] * n for p in ("before", "now", "year_before", "year_now")}})


def test_luck_check_finds_a_real_drop_and_ignores_noise():
    get = lambda f: luck(stores(f)).query("period == 'Quarter' and group == 'Difference'").iloc[0]  # noqa: E731
    assert get(0.8).high < 0
    assert get(1).low < 0 < get(1).high
