"""Used by the GitHub automation: download Excel -> build docs/index.html."""
import os, sys, tempfile
from pathlib import Path
import build_dashboard as bd
import sp_download

HERE = Path(__file__).resolve().parent
cfg = bd.load_config(HERE / "config.json")
password = os.environ.get("DASHBOARD_PASSWORD", "")
if len(password) < 8:
    sys.exit("DASHBOARD_PASSWORD secret is missing or shorter than 8 characters")
with tempfile.TemporaryDirectory() as tmp:
    xlsx = Path(tmp) / "master.xlsx"
    modified = sp_download.download_excel(xlsx)
    html, n = bd.build_html(xlsx, password, cfg, bd.find_logo(cfg, None), modified)
out = HERE / "docs" / "index.html"
out.parent.mkdir(exist_ok=True)
out.write_text(html, encoding="utf-8")
import json
(out.parent / "data.json").write_text(json.dumps(bd.LAST_ENC), encoding="utf-8")   # used by the Refresh button
print(f"Dashboard built: {n} report rows")
