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
import re
import sys
import urllib.request
import xml.etree.ElementTree as ET
import zipfile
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
    if s.upper() in ("#VALUE!", "#N/A", "#REF!", "#NAME?", "#DIV/0!", "#NULL!", "#NUM!", "#SPILL!", "#CALC!"):
        return None  # Excel error cells
    return s or None


def clean_num(v):
    try:
        f = float(v)
    except (TypeError, ValueError):
        return None
    return None if math.isnan(f) else round(f, 4)



# --------------------------------------------------------------------------- #
# Excel "data type" cells (e.g. Geography -> Country) are stored as rich values.
# pandas/openpyxl only see "#VALUE!", so we read the display text ourselves.
# --------------------------------------------------------------------------- #
_M = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_R = "{http://schemas.microsoft.com/office/spreadsheetml/2017/richdata}"
_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"


def _col_index(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def rich_value_texts(xlsx: Path, sheet) -> dict:
    """Return {(excel_row, col_index0): display_text} for rich-value (data type) cells."""
    out: dict = {}
    try:
        z = zipfile.ZipFile(xlsx)
        names = set(z.namelist())
        if "xl/metadata.xml" not in names or "xl/richData/rdrichvalue.xml" not in names:
            return out

        # locate the worksheet xml
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        sheets = list(wb.find(_M + "sheets"))
        if isinstance(sheet, int):
            sh = sheets[sheet]
        else:
            sh = next(x for x in sheets if x.get("name") == sheet)
        rels = {r.get("Id"): r.get("Target") for r in ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
        target = rels[sh.get(_REL)]
        path = target.lstrip("/") if target.startswith("/") else "xl/" + target

        # rich value structures + values
        structs = [[k.get("n") for k in s_] for s_ in ET.fromstring(z.read("xl/richData/rdrichvaluestructure.xml"))]
        rvs = list(ET.fromstring(z.read("xl/richData/rdrichvalue.xml")))

        def rv_text(i):
            rv = rvs[i]
            keys = structs[int(rv.get("s"))]
            kids = list(rv)
            for want in ("_DisplayString", "Text"):
                if want in keys and keys.index(want) < len(kids):
                    return (kids[keys.index(want)].text or "").strip() or None
            return None

        # cell vm (1-based) -> valueMetadata -> futureMetadata -> rich value index
        meta = ET.fromstring(z.read("xl/metadata.xml"))
        fut = [int(e.get("i")) for bk in meta.find(_M + "futureMetadata") for e in bk.iter(_R + "rvb")]
        vmeta = [int(next(iter(bk)).get("v")) for bk in meta.find(_M + "valueMetadata")]

        sheet_xml = z.read(path).decode("utf-8")
        for m in re.finditer(r'<c r="([A-Z]+)(\d+)"[^>]*?\bvm="(\d+)"', sheet_xml):
            col, row, vm = m.group(1), int(m.group(2)), int(m.group(3))
            txt = rv_text(fut[vmeta[vm - 1]])
            if txt:
                out[(row, _col_index(col))] = txt
    except Exception as e:  # never break the dashboard because of this
        print(f"Note: could not read Excel data-type cells ({e})")
    return out


def read_rows(xlsx: Path, cfg: dict) -> list[dict]:
    sheet = cfg.get("sheet_name") or 0
    df = pd.read_excel(xlsx, sheet_name=sheet)
    df.columns = [str(c).strip() for c in df.columns]
    cols = cfg["columns"]

    # Excel data-type cells (e.g. Country as "Geography") -> real text
    overrides = rich_value_texts(xlsx, sheet)
    if overrides:
        df = df.astype(object)
        for (xl_row, c0), txt in overrides.items():
            if 0 <= xl_row - 2 < len(df) and c0 < df.shape[1]:
                df.iat[xl_row - 2, c0] = txt

    OPTIONAL = {"pic_backup"}            # included when present, never required
    cols = {k: v for k, v in cols.items() if k not in OPTIONAL or v in df.columns}
    missing = [v for v in cols.values() if v not in df.columns]
    if missing:
        sys.exit(
            "These columns from config.json were not found in the sheet: "
            f"{missing}\nColumns present: {list(df.columns)}"
        )

    text_fields = ["platform", "site", "customer", "contract", "report", "country",
                   "frequency", "status", "submission", "pic", "pic_backup", "remarks"]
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
    aliases = {k.lower(): v for k, v in cfg.get("country_aliases", {}).items()}
    for r in rows:
        if r.get("country"):
            r["country"] = aliases.get(r["country"].lower(), r["country"])
    return fill_blanks(rows)


def fill_blanks(rows: list[dict]) -> list[dict]:
    """Fill empty Country / Contract Type cells (e.g. merged or left-blank cells) from other
    lines of the same site + customer, then of the same site, then of the same customer."""
    for field in ("country", "contract"):
        by_pair, by_site, by_cust = {}, {}, {}
        for r in rows:
            v = r.get(field)
            if v and v != "All":
                by_pair.setdefault((r.get("site"), r.get("customer")), v)
                by_site.setdefault(r.get("site"), v)
                by_cust.setdefault(r.get("customer"), v)
        for r in rows:
            if not r.get(field):
                r[field] = (by_pair.get((r.get("site"), r.get("customer")))
                            or by_site.get(r.get("site"))
                            or by_cust.get(r.get("customer")))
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
LAST_ENC = None   # encrypted payload of the last build (also written to data.json)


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
    global LAST_ENC
    enc = LAST_ENC = encrypt(json.dumps(payload, ensure_ascii=False).encode("utf-8"), password)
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
    (out.parent / "data.json").write_text(json.dumps(LAST_ENC), encoding="utf-8")
    print(f"OK  {n} report rows  ->  {out}")
    if not logo:
        print("Note: no logo found - drop your logo at assets/logo.png and re-run.")


if __name__ == "__main__":
    main()
