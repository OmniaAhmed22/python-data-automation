# Lesson 04 - Storing History

Save the daily exchange rates (Lesson 02) and pricing results (Lesson 03) into one SQLite database, so every run adds a new day and the history keeps growing.

## What you'll learn

- What a database is, and why it beats many Excel files
- Creating tables with SQL (`CREATE TABLE`)
- `PRIMARY KEY`: one row per currency (or product) per day
- Saving rows with `INSERT OR REPLACE`
- Asking questions with `SELECT`, `ORDER BY`
- Reading SQL results into pandas

## Run it

- Run Lesson 02, then Lesson 03 first
- Run: `python store_history.py`
- Output: `pricing_monitor.db`