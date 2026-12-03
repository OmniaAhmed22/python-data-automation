# Lesson 01 - API to Excel

Fetch JSON data from a REST API, flatten it into a table with pandas, and save it as a formatted Excel file.

## What you'll learn

- Sending HTTP GET requests with `requests`
- Reading JSON responses
- Flattening nested JSON with `pd.json_normalize`
- Exporting to Excel with `openpyxl`
- Committing and pushing results with git

## Run it

- Install: `pip install -r requirements.txt`
- Run: `python api_to_excel.py --no-push`
- Output: `output/data.xlsx`