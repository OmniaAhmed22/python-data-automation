# Lesson 03 - Pricing Calculations

Use the exchange rates from Lesson 02 to calculate, for every product you import: landed cost, margin, recommended price, the critical exchange rate, and a status flag.

This is the core calculation of the Pricing Monitor.

## What you'll learn

- Reading CSV and Excel files with pandas
- Finding the newest file in a folder
- Calculating new columns from existing columns (vectorized math)
- Setting values with conditions (`df.loc`)
- Validating input data and showing clear error messages
- Formatting numbers in Excel

## Run it

- Install: `pip install -r requirements.txt`
- Run Lesson 02 first: `python ../lesson-02-live-exchange-rates/fetch_rates.py`
- Run: `python pricing_monitor.py`
- Output: `output/pricing_YYYY-MM-DD.xlsx`