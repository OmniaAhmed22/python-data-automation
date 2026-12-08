"""
store_history.py - Lesson 04: Storing History

Saves today's exchange rates (from Lesson 02) and pricing results
(from Lesson 03) into one SQLite database, so every day adds new rows
and the old ones stay. Then prints a short history from the database.

Usage:
    python store_history.py
"""

import sqlite3
import sys
from pathlib import Path

import pandas as pd

# All paths are relative to this script's folder, so it works from anywhere
BASE = Path(__file__).resolve().parent
RATES_DIR = BASE.parent / "lesson-02-live-exchange-rates" / "output"
PRICING_DIR = BASE.parent / "lesson-03-pricing-calculations" / "output"
DB_PATH = BASE / "pricing_monitor.db"

PRICING_COLUMNS = [
    "product", "currency", "exchange_rate", "landed_cost", "selling_price",
    "margin", "recommended_price", "critical_rate", "status",
]

# The two tables. PRIMARY KEY = these columns together can't repeat,
# so one row per currency per day, and one row per product per day.
CREATE_TABLES = """
CREATE TABLE IF NOT EXISTS rates (
    date            TEXT NOT NULL,
    currency        TEXT NOT NULL,
    local_currency  TEXT NOT NULL,
    rate            REAL NOT NULL,
    PRIMARY KEY (date, currency)
);

CREATE TABLE IF NOT EXISTS pricing (
    date               TEXT NOT NULL,
    product            TEXT NOT NULL,
    currency           TEXT NOT NULL,
    exchange_rate      REAL,
    landed_cost        REAL,
    selling_price      REAL,
    margin             REAL,
    recommended_price  REAL,
    critical_rate      REAL,
    status             TEXT,
    PRIMARY KEY (date, product)
);
"""


# Step 1 - Find the newest file in a folder, and the date in its name
def latest_file(folder: Path, prefix: str, lesson: str) -> tuple[Path, str]:
    files = sorted(folder.glob(f"{prefix}_*.xlsx"))
    if not files:
        raise FileNotFoundError(f"No {prefix} file found in {folder}. Run {lesson} first.")
    latest = files[-1]
    day = latest.stem.replace(f"{prefix}_", "")   # "rates_2026-12-07" -> "2026-12-07"
    return latest, day


# Step 2 - Save one day of data. INSERT OR REPLACE: running twice on the
# same day updates that day's rows instead of adding duplicates.
def save_rates(conn: sqlite3.Connection, path: Path, day: str) -> int:
    df = pd.read_excel(path)
    rows = [(day, r.currency, r.local_currency, float(r.rate)) for r in df.itertuples()]
    conn.executemany(
        "INSERT OR REPLACE INTO rates (date, currency, local_currency, rate) VALUES (?, ?, ?, ?)",
        rows,
    )
    return len(rows)


def save_pricing(conn: sqlite3.Connection, path: Path, day: str) -> int:
    df = pd.read_excel(path)[PRICING_COLUMNS]
    df.insert(0, "date", day)
    rows = list(df.itertuples(index=False, name=None))
    conn.executemany(
        "INSERT OR REPLACE INTO pricing VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
        rows,
    )
    return len(rows)


# Step 3 - Ask the database questions with SQL
def print_history(conn: sqlite3.Connection) -> None:
    days = conn.execute("SELECT COUNT(DISTINCT date) FROM rates").fetchone()[0]
    print(f"\nHistory: {days} day(s) stored in {DB_PATH.name}")

    # How did each currency move from the first stored day to the last?
    rates = pd.read_sql_query(
        "SELECT date, currency, rate FROM rates ORDER BY currency, date", conn
    )
    print("\nExchange rates (first day -> last day):")
    for currency, rows in rates.groupby("currency"):
        first, last = rows["rate"].iloc[0], rows["rate"].iloc[-1]
        change = (last - first) / first
        print(f"  {currency}: {first:>8,.2f} -> {last:>8,.2f}   ({change:+.1%})")

    # Margin of every product, day by day
    margins = pd.read_sql_query(
        "SELECT date, product, margin, status FROM pricing ORDER BY product, date", conn
    )
    print("\nMargin by day:")
    for product, rows in margins.groupby("product"):
        print(f"  {product}")
        for _, r in rows.iterrows():
            print(f"    {r['date']}   {r['margin']:>6.1%}   {r['status']}")


def main():
    try:
        rates_file, rates_day = latest_file(RATES_DIR, "rates", "Lesson 02")
        pricing_file, pricing_day = latest_file(PRICING_DIR, "pricing", "Lesson 03")
    except FileNotFoundError as e:
        sys.exit(f"Error: {e}")

    if rates_day != pricing_day:
        print(f"Warning: rates are from {rates_day} but pricing is from {pricing_day}. "
              "Run Lesson 03 again after Lesson 02.")

    # "with conn" saves (commits) everything at the end, or nothing if an error happens
    conn = sqlite3.connect(DB_PATH)
    try:
        with conn:
            conn.executescript(CREATE_TABLES)
            n_rates = save_rates(conn, rates_file, rates_day)
            n_pricing = save_pricing(conn, pricing_file, pricing_day)
        print(f"[1/2] Rates:   {n_rates} rows from {rates_file.name}")
        print(f"[2/2] Pricing: {n_pricing} rows from {pricing_file.name}")

        print_history(conn)
    except KeyError as e:
        sys.exit(f"Error: column {e} not found. Run Lesson 03 again to make a new pricing file.")
    finally:
        conn.close()

    print("\nDone")


if __name__ == "__main__":
    main()