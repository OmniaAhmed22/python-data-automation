"""
api_to_excel.py
---------------
1) Requests data from an API
2) Converts it into a table (pandas DataFrame)
3) Saves the table as an Excel file
4) Uploads the file to GitHub (git add / commit / push)

Usage:
    python api_to_excel.py
    python api_to_excel.py --url https://jsonplaceholder.typicode.com/posts --out data/posts.xlsx
    python api_to_excel.py --no-push        # without uploading to GitHub

Before uploading: the folder you run the script from must be a git repo
linked to GitHub (git clone, or git init + git remote add origin ...).
"""

import argparse
import subprocess
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd
import requests

DEFAULT_URL = "https://jsonplaceholder.cypress.io/users"


# ---------- 1) Fetch the data ----------
def fetch_data(url: str, timeout: int = 30):
    print(f"[1/4] Fetching: {url}")
    response = requests.get(url, timeout=timeout)
    response.raise_for_status()          # Stop if the status code is not 2xx (e.g. 404 or 500)
    return response.json()


# ---------- 2) Convert to a table ----------
def to_table(data) -> pd.DataFrame:
    # If the API returns a dict with a list inside (e.g. {"results": [...]}), take the first list
    if isinstance(data, dict):
        lists = [v for v in data.values() if isinstance(v, list)]
        data = lists[0] if lists else [data]

    # json_normalize flattens nested fields: address.city becomes its own column
    df = pd.json_normalize(data, sep=".")
    print(f"[2/4] Table: {df.shape[0]} rows x {df.shape[1]} columns")
    return df


# ---------- 3) Save as Excel ----------
def save_excel(df: pd.DataFrame, out_path: Path) -> Path:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="data")
        ws = writer.sheets["data"]
        # Fit column widths to their content (max 50) and freeze the header row
        for i, col in enumerate(df.columns, start=1):
            width = max([len(str(col))] + [len(str(v)) for v in df[col].head(200)])
            ws.column_dimensions[ws.cell(1, i).column_letter].width = min(width + 2, 50)
        ws.freeze_panes = "A2"
    print(f"[3/4] Saved: {out_path}")
    return out_path


# ---------- 4) Upload to GitHub ----------
def git(*args):
    """Run a git command and return its output; raise RuntimeError if it fails."""
    result = subprocess.run(["git", *args], capture_output=True, text=True)
    if result.returncode != 0:
        raise RuntimeError(f"git {' '.join(args)} failed:\n{result.stderr.strip()}")
    return result.stdout.strip()


def push_to_github(file_path: Path, branch: str | None = None):
    print("[4/4] Pushing to GitHub ...")
    git("rev-parse", "--is-inside-work-tree")        # Make sure we are inside a git repo
    git("add", str(file_path))

    # If the file has not changed, there is nothing to commit
    if not git("status", "--porcelain", str(file_path)):
        print("      No changes to commit.")
        return

    msg = f"Update {file_path.name} ({datetime.now():%Y-%m-%d %H:%M})"
    git("commit", "-m", msg)
    branch = branch or git("rev-parse", "--abbrev-ref", "HEAD")
    git("push", "origin", branch)
    print(f"      Pushed to origin/{branch}")


def main():
    parser = argparse.ArgumentParser(description="API -> table -> Excel -> GitHub")
    parser.add_argument("--url", default=DEFAULT_URL, help="API endpoint (JSON)")
    parser.add_argument("--out", default="output/data.xlsx", help="Excel file path")
    parser.add_argument("--branch", default=None, help="Branch to push (default: current)")
    parser.add_argument("--no-push", action="store_true", help="Skip GitHub upload")
    args = parser.parse_args()

    try:
        data = fetch_data(args.url)
        df = to_table(data)
        out = save_excel(df, Path(args.out))
        if not args.no_push:
            push_to_github(out, args.branch)
    except requests.RequestException as e:       # Network or API problem
        sys.exit(f"API error: {e}")
    except RuntimeError as e:                     # Git problem
        sys.exit(f"Git error: {e}")

    print("Done ✅")


if __name__ == "__main__":
    main()