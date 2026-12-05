# Lesson 02 - Live Exchange Rates

Fetch today's real exchange rates for the currencies a business imports with, priced in your local currency, and save a dated Excel snapshot.

This is the first building block of the Pricing Monitor.

## What you'll learn

- Working with a live API whose data changes every day
- Sending query parameters with `requests` (`params=`)
- Making several API calls in a loop
- Adding a timestamp column to track when data was fetched
- Saving dated files instead of overwriting the same one
- Making a script configurable from the command line (`argparse`)

## Run it

- Install: `pip install -r requirements.txt`
- Run: `python fetch_rates.py`
- Your currency: `python fetch_rates.py --local SAR --foreign USD EUR CNY`
- Output: `output/rates_YYYY-MM-DD.xlsx`

Data source: [Frankfurter API](https://frankfurter.dev) (free, no API key).