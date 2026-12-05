"""
pricing_monitor.py - Lesson 03: Pricing Calculations

Reads the latest exchange rates saved by Lesson 02 and a products file,
then calculates for every product:

    landed cost, margin, recommended price, critical exchange rate, status

Usage:
    python pricing_monitor.py
    python pricing_monitor.py --products my_products.csv
"""

import argparse
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd

# All paths are relative to this script's folder, so it works from anywhere
BASE = Path(__file__).resolve().parent
DEFAULT_PRODUCTS = BASE / "products.csv"
DEFAULT_RATES_DIR = BASE.parent / "lesson-02-live-exchange-rates" / "output"
DEFAULT_OUT_DIR = BASE / "output"

REQUIRED_COLUMNS = [
    "product", "currency", "unit_price", "freight_per_unit", "duty_rate",
    "fixed_cost_per_unit", "selling_price", "target_margin", "min_margin",
]


# Step 1 - Rates: load the newest rates file saved by Lesson 02
def load_latest_rates(rates_dir: Path) -> tuple[dict, str]:
    files = sorted(rates_dir.glob("rates_*.xlsx"))
    if not files:
        raise FileNotFoundError(
            f"No rates file found in {rates_dir}. "
            "Run Lesson 02 first: python fetch_rates.py"
        )
    latest = files[-1]   # file names contain YYYY-MM-DD, so the last one is the newest

    df = pd.read_excel(latest)
    rates = dict(zip(df["currency"], df["rate"]))   # {"USD": 53.984, "EUR": 58.47, ...}
    local = df["local_currency"].iloc[0]
    rates[local] = 1.0   # products bought in your local currency need no conversion

    print(f"[1/4] Rates: {latest.name} (local currency: {local})")
    return rates, local


# Step 2 - Products: load and check the products file
def load_products(path: Path) -> pd.DataFrame:
    df = pd.read_csv(path)

    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        raise ValueError(f"Missing columns in {path.name}: {', '.join(missing)}")

    df["currency"] = df["currency"].str.strip().str.upper()   # " usd" -> "USD"
    print(f"[2/4] Products: {len(df)} rows from {path.name}")
    return df


# Step 3 - Calculate: all the pricing math, column by column
def calculate_pricing(products: pd.DataFrame, rates: dict) -> pd.DataFrame:
    df = products.copy()

    # 1) Exchange rate for each product's supplier currency
    df["exchange_rate"] = df["currency"].map(rates)
    unknown = df.loc[df["exchange_rate"].isna(), "currency"].unique()
    if len(unknown) > 0:
        raise ValueError(
            f"No exchange rate for: {', '.join(unknown)}. "
            "Add the currency in Lesson 02 with --foreign."
        )

    # 2) Cost per unit in the supplier's currency (price + freight)
    df["cif_per_unit"] = df["unit_price"] + df["freight_per_unit"]

    # 3) The same cost in your local currency
    df["cif_local"] = df["cif_per_unit"] * df["exchange_rate"]

    # 4) Customs duty (calculated on the CIF value)
    df["customs_duty"] = df["cif_local"] * df["duty_rate"]

    # 5) Landed cost = what one unit really costs you, in your warehouse
    df["landed_cost"] = df["cif_local"] + df["customs_duty"] + df["fixed_cost_per_unit"]

    # 6) Profit and margin at the current selling price
    df["gross_profit"] = df["selling_price"] - df["landed_cost"]
    df["margin"] = df["gross_profit"] / df["selling_price"]

    # 7) The price you need to charge to reach your target margin
    df["recommended_price"] = df["landed_cost"] / (1 - df["target_margin"])

    # 8) Critical rate: if the exchange rate goes above this,
    #    the margin falls below min_margin
    cost_per_1_rate = df["cif_per_unit"] * (1 + df["duty_rate"])
    df["critical_rate"] = (
        df["selling_price"] * (1 - df["min_margin"]) - df["fixed_cost_per_unit"]
    ) / cost_per_1_rate

    # 9) Status: each line can overwrite the one before it,
    #    so the worst case comes last
    df["status"] = "OK"
    df.loc[df["margin"] < df["target_margin"], "status"] = "BELOW TARGET"
    df.loc[df["margin"] < df["min_margin"], "status"] = "ALERT"
    df.loc[df["margin"] < 0, "status"] = "LOSS"

    # Round for readability, after all the math is done
    round_cols = ["cif_local", "customs_duty", "landed_cost", "gross_profit",
                  "recommended_price", "critical_rate"]
    df[round_cols] = df[round_cols].round(2)
    df["margin"] = df["margin"].round(4)

    print(f"[3/4] Calculated pricing for {len(df)} products")
    return df


# Step 4 - Save: Excel file named with today's date
def save_excel(df: pd.DataFrame, out_dir: Path) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    today = datetime.now().strftime("%Y-%m-%d")
    out_path = out_dir / f"pricing_{today}.xlsx"

    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="pricing")
        ws = writer.sheets["pricing"]

        # Column widths
        for i, col in enumerate(df.columns, start=1):
            width = max([len(str(col))] + [len(str(v)) for v in df[col]])
            ws.column_dimensions[ws.cell(1, i).column_letter].width = min(width + 2, 40)

        # Show margin as a percentage (the cell still holds the number 0.2316)
        margin_col = list(df.columns).index("margin") + 1
        for row in range(2, len(df) + 2):
            ws.cell(row, margin_col).number_format = "0.0%"

        ws.freeze_panes = "A2"

    print(f"[4/4] Saved: {out_path}")
    return out_path


# Print every number behind each product's status
def print_report(df: pd.DataFrame) -> None:
    for _, row in df.iterrows():
        print()
        print(f"{row['product']} ({row['currency']})")
        print(f"  Landed cost:    {row['landed_cost']:>10,.2f}")
        print(f"  Selling price:  {row['selling_price']:>10,.2f}"
              f"   ->  Recommended: {row['recommended_price']:,.2f}")
        print(f"  Margin:         {row['margin']:>10.1%}"
              f"   (target {row['target_margin']:.0%}, min {row['min_margin']:.0%})")
        print(f"  Exchange rate:  {row['exchange_rate']:>10,.2f}"
              f"   (critical: {row['critical_rate']:,.2f})")
        print(f"  Status:         {row['status']}")


def main():
    parser = argparse.ArgumentParser(description="Pricing calculations from live exchange rates")
    parser.add_argument("--products", default=str(DEFAULT_PRODUCTS), help="products CSV file")
    parser.add_argument("--rates-dir", default=str(DEFAULT_RATES_DIR),
                        help="folder with the rates files from Lesson 02")
    parser.add_argument("--out", default=str(DEFAULT_OUT_DIR), help="output folder")
    args = parser.parse_args()

    try:
        rates, local = load_latest_rates(Path(args.rates_dir))
        products = load_products(Path(args.products))
        result = calculate_pricing(products, rates)
        save_excel(result, Path(args.out))
    except (FileNotFoundError, ValueError) as e:
        sys.exit(f"Error: {e}")
    except PermissionError as e:
        sys.exit(f"Cannot write the Excel file. Is it open? Close it and try again. ({e})")

    print_report(result)

    flagged = (result["status"] != "OK").sum()
    print(f"\n{flagged} of {len(result)} products need attention (prices in {local})")
    print("Done")


if __name__ == "__main__":
    main()