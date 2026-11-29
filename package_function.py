#!/usr/bin/env python3
"""Creates sfdx-function.zip (ready to deploy to Azure). Re-run after you change
template.html, config.json, build_dashboard.py or the logo."""
import zipfile
from pathlib import Path
H = Path(__file__).resolve().parent
files = {
    "function_app.py": H/"azure_function/function_app.py",
    "host.json": H/"azure_function/host.json",
    "requirements.txt": H/"azure_function/requirements.txt",
    "build_dashboard.py": H/"build_dashboard.py",
    "sp_download.py": H/"sp_download.py",
    "template.html": H/"template.html",
    "config.json": H/"config.json",
}
for p in (H/"assets").glob("logo.*"):
    files[f"assets/{p.name}"] = p
with zipfile.ZipFile(H/"sfdx-function.zip", "w", zipfile.ZIP_DEFLATED) as z:
    for name, path in files.items():
        z.write(path, name)
print("Created sfdx-function.zip with:", ", ".join(files))
