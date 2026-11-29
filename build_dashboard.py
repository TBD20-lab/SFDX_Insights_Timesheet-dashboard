#!/usr/bin/env python3
"""
SmartFleetDX Insights - Report Allocation Timesheet
Dashboard builder  (BIA GROUP)

What it does
------------
1. Reads the "Master sheet - Report Allocation" Excel file
   (a local path, e.g. your OneDrive/SharePoint-synced folder, or a download link)
2. Cleans the rows and encrypts them with your dashboard password (AES-256-GCM)
3. Writes ONE self-contained, publishable file:  docs/index.html

Run it every time you update the Excel (or schedule it - see README.md):

    python build_dashboard.py
    python build_dashboard.py --source "C:/Users/you/BIA GROUP/Master sheet.xlsx"
    python build_dashboard.py --source "https://<tenant>.sharepoint.com/:x:/s/..."

All business settings (hours, 60% limit, column names, country map positions)
live in config.json - you rarely need to edit this script itself.
"""
from __future__ import annotations

import argparse
import base64
import datetime as dt
import getpass
import hashlib
import json
import math
import os
import sys
import urllib.request
from pathlib import Path

import pandas as pd
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

HERE = Path(__file__).resolve().parent
PBKDF2_ITERATIONS = 250_000  # must match template.html


# --------------------------------------------------------------------------- #
# Config
# --------------------------------------------------------------------------- #
def load_config(path: Path) -> dict:
    with open(path, encoding="utf-8") as f:
        return json.load(f)


# --------------------------------------------------------------------------- #
# Source file
# --------------------------------------------------------------------------- #
def fetch_source(source: str, workdir: Path) -> Path:
    """Return a local .xlsx path. Accepts a local path or an http(s) link."""
    if source.lower().startswith(("http://", "https://")):
        url = source
        if "download=1" not in url and "sharepoint.com" in url:
            url += ("&" if "?" in url else "?") + "download=1"
        target = workdir / "_downloaded_source.xlsx"
        print(f"Downloading {url[:80]}...")
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=60) as r, open(target, "wb") as out:
            out.write(r.read())
        return target
    p = Path(source).expanduser()
    if not p.is_absolute():
        p = (HERE / p).resolve()
    if not p.exists():
        sys.exit(f"Source file not found: {p}")
    return p


# --------------------------------------------------------------------------- #
# Read + clean
# --------------------------------------------------------------------------- #
def clean_str(v):
    if v is None or (isinstance(v, float) and math.isnan(v)):
        return None
    s = str(v).strip()
    return s or None


def clean_num(v):
    try:
        f = float(v)
    except (TypeError, ValueError):
        return None
    return None if math.isnan(f) else round(f, 4)


def read_rows(xlsx: Path, cfg: dict) -> list[dict]:
    sheet = cfg.get("sheet_name") or 0
    df = pd.read_excel(xlsx, sheet_name=sheet)
    df.columns = [str(c).strip() for c in df.columns]
    cols = cfg["columns"]

    missing = [v for v in cols.values() if v not in df.columns]
    if missing:
        sys.exit(
            "These columns from config.json were not found in the sheet: "
            f"{missing}\nColumns present: {list(df.columns)}"
        )

    text_fields = ["platform", "site", "customer", "contract", "report", "country",
                   "frequency", "status", "submission", "pic", "remarks"]
    num_fields = ["fleet", "actual", "target", "weekly", "weekly_target",
                  "monthly", "monthly_target"]

    rows = []
    for _, r in df.iterrows():
        row = {k: clean_str(r[cols[k]]) for k in text_fields if k in cols}
        row.update({k: clean_num(r[cols[k]]) for k in num_fields if k in cols})
        # skip completely empty lines
        if not row.get("site") and not row.get("report"):
            continue
        row["status"] = (row.get("status") or "Unknown").title()
        if row["status"].startswith("Paus"):
            row["status"] = "Pause"
        # Treat placeholder contract values as "not set"
        if row.get("contract") and row["contract"].strip().lower() in ("none", "n/a", "-"):
            row["contract"] = None
        rows.append(row)
    return rows


# --------------------------------------------------------------------------- #
# Encrypt + render
# --------------------------------------------------------------------------- #
def encrypt(payload: bytes, password: str) -> dict:
    salt, iv = os.urandom(16), os.urandom(12)
    key = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt,
                              PBKDF2_ITERATIONS, dklen=32)
    ct = AESGCM(key).encrypt(iv, payload, None)  # ciphertext || 16-byte tag
    b64 = lambda b: base64.b64encode(b).decode()
    return {"salt": b64(salt), "iv": b64(iv), "ct": b64(ct), "iter": PBKDF2_ITERATIONS}


def logo_data_uri(path: Path | None) -> str:
    if not path or not path.exists():
        return ""
    mime = {".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg",
            ".svg": "image/svg+xml", ".webp": "image/webp"}.get(path.suffix.lower())
    if not mime:
        return ""
    return f"data:{mime};base64," + base64.b64encode(path.read_bytes()).decode()


def find_logo(cfg: dict, cli_logo: str | None) -> Path | None:
    if cli_logo:
        return Path(cli_logo).expanduser()
    for name in ("logo.png", "logo.svg", "logo.jpg", "logo.jpeg", "logo.webp"):
        p = HERE / cfg.get("logo_dir", "assets") / name
        if p.exists():
            return p
    return None


# --------------------------------------------------------------------------- #
def build_html(xlsx: Path, password: str, cfg: dict, logo: Path | None = None,
               modified: dt.datetime | None = None) -> tuple[str, int]:
    """Core builder (also used by the Azure Function). Returns (html, row_count)."""
    rows = read_rows(xlsx, cfg)
    now = dt.datetime.now()
    modified = modified or dt.datetime.fromtimestamp(xlsx.stat().st_mtime)
    payload = {
        "rows": rows,
        "settings": {
            "weekly_hours": cfg["work_hours_per_week"],
            "monthly_hours": cfg.get("work_hours_per_month")
                             or round(cfg["work_hours_per_week"] * 52 / 12, 1),
            "limit": cfg["allocation_limit"],
            "non_person_pics": cfg.get("non_person_pics", []),
        },
        "geo": cfg["country_positions"],
        "meta": {
            "source_modified": modified.strftime("%d %b %Y"),
            "built": now.strftime("%d %b %Y %H:%M") + " UTC" if os.environ.get("AZURE_FUNCTIONS_ENVIRONMENT") or os.environ.get("FUNCTIONS_WORKER_RUNTIME") else now.strftime("%d %b %Y %H:%M"),
            "row_count": len(rows),
        },
    }
    enc = encrypt(json.dumps(payload, ensure_ascii=False).encode("utf-8"), password)
    html = (HERE / "template.html").read_text(encoding="utf-8")
    html = (html.replace("__TITLE__", cfg["title"])
                .replace("__LOGO__", logo_data_uri(logo))
                .replace("__PAYLOAD__", json.dumps(enc)))
    return html, len(rows)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--config", default=str(HERE / "config.json"))
    ap.add_argument("--source", help="Excel path or download link (overrides config.json)")
    ap.add_argument("--password", help="Dashboard password (else env SFDX_PASSWORD, else prompt)")
    ap.add_argument("--logo", help="Logo image path (default: assets/logo.png|svg|jpg)")
    ap.add_argument("--out", help="Output html (default from config.json)")
    args = ap.parse_args()

    cfg = load_config(Path(args.config))
    xlsx = fetch_source(args.source or cfg["source"], HERE)
    password = args.password or os.environ.get("SFDX_PASSWORD") or getpass.getpass("Dashboard password: ")
    if len(password) < 8:
        sys.exit("Please use a password of at least 8 characters (a short passphrase is ideal).")

    logo = find_logo(cfg, args.logo)
    html, n = build_html(xlsx, password, cfg, logo)
    out = Path(args.out or HERE / cfg.get("output", "docs/index.html"))
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(html, encoding="utf-8")
    print(f"OK  {n} report rows  ->  {out}")
    if not logo:
        print("Note: no logo found - drop your logo at assets/logo.png and re-run.")


if __name__ == "__main__":
    main()
