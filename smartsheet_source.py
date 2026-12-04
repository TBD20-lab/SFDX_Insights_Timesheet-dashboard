"""Fetch the master sheet from Smartsheet through its API and save it as an .xlsx with the
same column headers, so the rest of the build works unchanged.

Environment variables (GitHub secrets):
  SMARTSHEET_TOKEN      API access token                        (required)
  SMARTSHEET_SHEET_ID   numeric sheet id                        (required)
  SMARTSHEET_API_BASE   only if your account is not on the US region:
                        https://api.smartsheet.eu/2.0  or  https://api.smartsheet.au/2.0
"""
import datetime as dt
import json
import os
import urllib.error
import urllib.request
from pathlib import Path

import pandas as pd


def _get(url, token):
    req = urllib.request.Request(url, headers={"Authorization": f"Bearer {token}", "Accept": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=90) as r:
            return json.load(r)
    except urllib.error.HTTPError as e:
        hint = {401: "token is wrong or expired", 403: "token has no access to this sheet",
                404: "sheet id not found (or wrong region: set SMARTSHEET_API_BASE)"}.get(e.code, "")
        raise SystemExit(f"Smartsheet API error {e.code}: {hint}. {e.read().decode('utf-8', 'ignore')[:200]}")


def _cell(c):
    v, d = c.get("value"), c.get("displayValue")
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return v                       # numbers stay numbers
    return d if d not in (None, "") else v   # text / contact names / dates as displayed


def sheet_to_frame(sheets: list[dict]) -> pd.DataFrame:
    cols = {c["id"]: c["title"].strip() for c in sheets[0]["columns"]}
    rows = []
    for sh in sheets:
        for r in sh["rows"]:
            rows.append({cols[c["columnId"]]: _cell(c) for c in r.get("cells", []) if c["columnId"] in cols})
    return pd.DataFrame(rows, columns=[cols[c["id"]] for c in sheets[0]["columns"]])


def download_sheet(dest: Path):
    """Save the sheet to `dest` (.xlsx). Returns the sheet's last-modified datetime."""
    token = os.environ["SMARTSHEET_TOKEN"].strip()
    sid = os.environ["SMARTSHEET_SHEET_ID"].strip()
    base = (os.environ.get("SMARTSHEET_API_BASE") or "https://api.smartsheet.com/2.0").rstrip("/")
    pages, page = [], 1
    while True:
        j = _get(f"{base}/sheets/{sid}?pageSize=5000&page={page}", token)
        pages.append(j)
        if page >= j.get("totalPages", 1):
            break
        page += 1
    df = sheet_to_frame(pages)
    df.to_excel(dest, index=False)
    mod = pages[0].get("modifiedAt")
    return dt.datetime.fromisoformat(mod.replace("Z", "+00:00")).replace(tzinfo=None) if mod else None
