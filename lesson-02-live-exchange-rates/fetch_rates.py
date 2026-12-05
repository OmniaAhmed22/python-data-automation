"""
fetch_rates.py - Lesson 02: Live Exchange Rates

Fetches today's exchange rates from the Frankfurter API:
how much one unit of each foreign currency costs in your local currency.

    1 USD = ? EGP
    1 EUR = ? EGP
    1 CNY = ? EGP

Saves them to an Excel file named with today's date.

Usage:
    python fetch_rates.py
    python fetch_rates.py --local SAR --foreign USD EUR CNY
"""

import argparse
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd
import requests

API_URL = "https://api.frankfurter.dev/v2/rates"

# Change these to your currency and the currencies you buy in
DEFAULT_LOCAL = "EGP"
DEFAULT_FOREIGN = ["USD", "EUR", "CNY"]


# Step 1 - Request: the rate of ONE foreign currency in the local currency
def fetch_rate(foreign: str, local: str, timeout: int = 30) -> dict:
    # requests builds the URL from the params dict:
    # https://api.frankfurter.dev/v2/rates?base=USD&quotes=EGP
    params = {"base": foreign, "quotes": local}
    response = requests.get(API_URL, params=params, timeout=timeout)
    print(f"      GET {response.url}")
    response.raise_for_status()

    data = response.json()          # a list with one object
    if not data:
        raise ValueError(f"No rate returned for {foreign} -> {local}")
    return data[0]


# Step 2 - Loop: fetch every currency and build a DataFrame
def fetch_all(foreign_list: list[str], local: str) -> pd.DataFrame:
    print(f"[1/2] Fetching {len(foreign_list)} rates -> {local}")
    fetched_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    rows = []
    for foreign in foreign_list:
        item = fetch_rate(foreign, local)
        rows.append({
            "date": item["date"],            # date of the rate (from the API)
            "currency": item["base"],        # foreign currency
            "local_currency": item["quote"], # local currency
            "rate": item["rate"],            # 1 currency = rate local_currency
            "fetched_at": fetched_at,        # when the script ran
        })

    return pd.DataFrame(rows)


# Step 3 - Save: Excel file named with today's date
def save_excel(df: pd.DataFrame, out_dir: Path) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    today = datetime.now().strftime("%Y-%m-%d")
    out_path = out_dir / f"rates_{today}.xlsx"

    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="rates")
        ws = writer.sheets["rates"]
        for i, col in enumerate(df.columns, start=1):
            width = max([len(str(col))] + [len(str(v)) for v in df[col]])
            ws.column_dimensions[ws.cell(1, i).column_letter].width = width + 2
        ws.freeze_panes = "A2"

    print(f"[2/2] Saved: {out_path}")
    return out_path


def main():
    parser = argparse.ArgumentParser(description="Live exchange rates -> Excel")
    parser.add_argument("--local", default=DEFAULT_LOCAL,
                        help="your local currency (default: EGP)")
    parser.add_argument("--foreign", nargs="+", default=DEFAULT_FOREIGN,
                        help="currencies you buy in (default: USD EUR CNY)")
    parser.add_argument("--out", default="output", help="output folder")
    args = parser.parse_args()

    local = args.local.upper()
    foreign_list = [c.upper() for c in args.foreign]

    try:
        df = fetch_all(foreign_list, local)
        save_excel(df, Path(args.out))
    except requests.RequestException as e:
        sys.exit(f"API error: {e}")
    except ValueError as e:
        sys.exit(f"Data error: {e}")

    print()
    print(df[["currency", "local_currency", "rate"]].to_string(index=False))
    print("Done")


if __name__ == "__main__":
    main()