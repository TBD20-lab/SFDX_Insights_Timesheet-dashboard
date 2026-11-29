"""Download the master Excel from SharePoint (used by the automatic refresh jobs).

Two ways, chosen by environment variables:
  Option 1  EXCEL_SHARE_LINK                      -> SharePoint "Anyone with the link" URL
  Option 2  TENANT_ID, CLIENT_ID, CLIENT_SECRET,
            EXCEL_FILE_URL                        -> Microsoft Graph (Entra app registration)
"""
import base64
import datetime as dt
import json
import os
import urllib.parse
import urllib.request
from pathlib import Path


def _http(url, headers=None, data=None, timeout=90):
    req = urllib.request.Request(url, headers=headers or {"User-Agent": "Mozilla/5.0"}, data=data)
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read()


def share_id(url: str) -> str:
    """Microsoft Graph 'shares' encoding of a sharing URL."""
    return "u!" + base64.urlsafe_b64encode(url.encode()).decode().rstrip("=")


def download_excel(dest: Path):
    """Fetch the workbook to `dest`. Returns the file's last-modified datetime (or None)."""
    link = os.environ.get("EXCEL_SHARE_LINK") or None
    if link:  # Option 1
        if "download=1" not in link:
            link += ("&" if "?" in link else "?") + "download=1"
        dest.write_bytes(_http(link))
        return None

    tenant, client, secret = (os.environ[k] for k in ("TENANT_ID", "CLIENT_ID", "CLIENT_SECRET"))
    token = json.loads(_http(
        f"https://login.microsoftonline.com/{tenant}/oauth2/v2.0/token",
        headers={"Content-Type": "application/x-www-form-urlencoded"},
        data=urllib.parse.urlencode({
            "client_id": client, "client_secret": secret,
            "scope": "https://graph.microsoft.com/.default", "grant_type": "client_credentials",
        }).encode()))["access_token"]
    sid = share_id(os.environ["EXCEL_FILE_URL"])
    item = json.loads(_http(
        f"https://graph.microsoft.com/v1.0/shares/{sid}/driveItem"
        "?$select=name,lastModifiedDateTime,@microsoft.graph.downloadUrl",
        headers={"Authorization": f"Bearer {token}"}))
    dest.write_bytes(_http(item["@microsoft.graph.downloadUrl"]))  # pre-authenticated URL
    return dt.datetime.fromisoformat(item["lastModifiedDateTime"].replace("Z", "+00:00"))
