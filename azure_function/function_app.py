"""
Azure Function: keeps the SmartFleetDX dashboard up to date automatically.

  * refresh_dashboard_timer : runs every 30 minutes
  * refresh_now             : open its URL in a browser to force a refresh

Each run: download the Excel from SharePoint -> build the encrypted dashboard
-> upload it as index.html to the Azure Storage static website ($web).

App settings (Azure portal > Function App > Environment variables):
  DASHBOARD_PASSWORD          dashboard password (8+ characters)
  WEBSITE_STORAGE_CONNECTION  connection string of the storage account that hosts the website
  --- and ONE of these two ways to reach the Excel: ---
  EXCEL_SHARE_LINK            SharePoint "Anyone with the link" URL           (Option 1)
  TENANT_ID, CLIENT_ID, CLIENT_SECRET, EXCEL_FILE_URL                         (Option 2, Graph)
"""
import logging
import os
import tempfile
from pathlib import Path

import azure.functions as func
from azure.storage.blob import BlobServiceClient, ContentSettings

import build_dashboard as bd
import sp_download

app = func.FunctionApp(http_auth_level=func.AuthLevel.FUNCTION)


def refresh() -> str:
    here = Path(__file__).parent
    cfg = bd.load_config(here / "config.json")
    password = os.environ["DASHBOARD_PASSWORD"]
    if len(password) < 8:
        raise ValueError("DASHBOARD_PASSWORD must be at least 8 characters")
    with tempfile.TemporaryDirectory() as tmp:
        xlsx = Path(tmp) / "master.xlsx"
        modified = sp_download.download_excel(xlsx)
        html, n = bd.build_html(xlsx, password, cfg, bd.find_logo(cfg, None), modified)
    svc = BlobServiceClient.from_connection_string(os.environ["WEBSITE_STORAGE_CONNECTION"])
    svc.get_blob_client("$web", "index.html").upload_blob(
        html.encode("utf-8"), overwrite=True,
        content_settings=ContentSettings(content_type="text/html; charset=utf-8",
                                         cache_control="no-cache"))
    msg = f"Dashboard refreshed: {n} report rows published."
    logging.info(msg)
    return msg


@app.timer_trigger(schedule="0 */30 * * * *", arg_name="timer", run_on_startup=True)
def refresh_dashboard_timer(timer: func.TimerRequest) -> None:
    refresh()


@app.route(route="refresh_now", methods=["GET"])
def refresh_now(req: func.HttpRequest) -> func.HttpResponse:
    try:
        return func.HttpResponse(refresh())
    except Exception as e:  # show the reason on screen to make troubleshooting easy
        logging.exception("refresh failed")
        return func.HttpResponse(f"Refresh failed: {e}", status_code=500)
