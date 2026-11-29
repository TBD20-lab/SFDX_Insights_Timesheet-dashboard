"""Download the master Excel for the automatic refresh jobs.

Works with (set as a GitHub secret):
  EXCEL_SHARE_LINK   a Google Drive / Google Sheets link set to "Anyone with the link - Viewer"
                     or a SharePoint "Anyone with the link" URL
  (or, SharePoint with an app registration: TENANT_ID, CLIENT_ID, CLIENT_SECRET, EXCEL_FILE_URL)
"""
import base64
import datetime as dt
import http.cookiejar
import json
import os
import re
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

UA = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120 Safari/537.36"}


def _http(url, headers=None, data=None, timeout=90):
    # keeps cookies: some share links redirect through a cookie-setting page
    opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(http.cookiejar.CookieJar()))
    req = urllib.request.Request(url, headers=headers or UA, data=data)
    with opener.open(req, timeout=timeout) as r:
        return r.read()


def share_id(url: str) -> str:
    """Microsoft Graph 'shares' encoding of a sharing URL."""
    return "u!" + base64.urlsafe_b64encode(url.encode()).decode().rstrip("=")


def google_file_id(link: str):
    """Return the Google file id if `link` is a Google Drive / Docs link, else None."""
    if not re.search(r"(drive|docs)\.google\.com", link):
        return None
    m = re.search(r"/d/([A-Za-z0-9_-]{15,})", link) or re.search(r"[?&]id=([A-Za-z0-9_-]{15,})", link)
    return m.group(1) if m else None


def _is_xlsx(content: bytes) -> bool:
    return content.startswith(b"PK")  # a real .xlsx is a zip file


def _save_excel(dest: Path, content: bytes, what="link"):
    if not _is_xlsx(content):
        hint = content[:200].decode("utf-8", "replace").replace("\n", " ")
        raise RuntimeError(
            f"The downloaded file is not an Excel workbook. The {what} most likely asks for a sign-in: "
            "set sharing to 'Anyone with the link - Viewer' and copy the link again into the "
            f"EXCEL_SHARE_LINK secret. (Received {len(content)} bytes starting with: {hint})")
    dest.write_bytes(content)


def download_excel(dest: Path):
    """Fetch the workbook to `dest`. Returns the file's last-modified datetime (or None)."""
    link = (os.environ.get("EXCEL_SHARE_LINK") or "").strip() or None
    if link:
        gid = google_file_id(link)
        if gid:  # Google Drive (uploaded .xlsx) first, then Google Sheets export
            candidates = [
                f"https://drive.google.com/uc?export=download&id={gid}&confirm=t",
                f"https://docs.google.com/spreadsheets/d/{gid}/export?format=xlsx",
            ]
            last = b""
            for url in candidates:
                try:
                    last = _http(url)
                except urllib.error.HTTPError as e:
                    last = f"HTTP {e.code}".encode()
                    continue
                if _is_xlsx(last):
                    dest.write_bytes(last)
                    return None
            _save_excel(dest, last, "Google link")
            return None
        # SharePoint "Anyone" link
        if "download=1" not in link:
            link += ("&" if "?" in link else "?") + "download=1"
        _save_excel(dest, _http(link))
        return None

    tenant, client, secret = (os.environ[k] for k in ("TENANT_ID", "CLIENT_ID", "CLIENT_SECRET"))
    token = json.loads(_http(
        f"https://login.microsoftonline.com/{tenant}/oauth2/v2.0/token",
        headers={"Content-Type": "application/x-www-form-urlencoded"},
        data=urllib.parse.urlencode({
            "client_id": client, "client_secret": secret,
            "scope": "https://graph.microsoft.com/.default", "grant_type": "client_credentials",
        }).encode()))["access_token"]
    sid = share_id(os.environ["EXCEL_FILE_URL"].strip())
    item = json.loads(_http(
        f"https://graph.microsoft.com/v1.0/shares/{sid}/driveItem"
        "?$select=name,lastModifiedDateTime,@microsoft.graph.downloadUrl",
        headers={"Authorization": f"Bearer {token}"}))
    _save_excel(dest, _http(item["@microsoft.graph.downloadUrl"]))
    return dt.datetime.fromisoformat(item["lastModifiedDateTime"].replace("Z", "+00:00"))
