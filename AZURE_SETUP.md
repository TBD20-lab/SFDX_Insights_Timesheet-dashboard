# Make the dashboard refresh by itself (Azure setup, step by step)

**End result:** you edit the Excel on SharePoint as usual. Within 30 minutes the dashboard web page updates on its own. Managers open one web address and type the password. Nothing to run on your computer.

```
Excel on SharePoint --(every 30 min)--> Azure Function (downloads + rebuilds) --> Azure Storage website  --> managers
```

Cost: a few dollars per month at most (the function runs 48 times a day for a few seconds each).
Time needed: about 45 minutes the first time.
Screen names in the Azure portal change slightly over time. If a label differs, look for the closest match.

---

## Before you start: choose how Azure will read your Excel

Azure has to be allowed to open your Excel file on SharePoint. Pick ONE:

| | Option 1: "Anyone with the link" | Option 2: App registration (more secure) |
|---|---|---|
| Effort | 2 minutes, no IT needed | 15 minutes + **one approval from your IT admin** |
| How | The Excel gets a secret view-only link | Azure signs in as a small "robot" account |
| Catch | Anyone holding the (long, secret) link could open the Excel. Many companies have this switched off. | Admin must approve the permission |

**Try Option 1 first.** If SharePoint does not offer "Anyone with the link", use Option 2.

Have a notepad open. You will collect a few values (marked 📋) to paste later.

---

## Part 1: Create the place that hosts the web page (Storage Account)

1. Go to **portal.azure.com** and sign in with your company email.
2. In the top search bar type **Storage accounts** and open it. Click **+ Create**.
3. Fill in:
   - **Subscription:** your company subscription
   - **Resource group:** click *Create new*, name it `rg-sfdx-dashboard`
   - **Storage account name:** something unique, lowercase letters and numbers only, e.g. `sfdxinsights2026`
   - **Region:** the one closest to you
   - **Performance:** Standard. **Redundancy:** Locally-redundant storage (LRS)
4. Click **Review + create**, then **Create**. Wait for "Deployment complete", then **Go to resource**.
5. In the left menu open **Settings > Configuration**. Make sure **Allow Blob anonymous access** is **Enabled**. Click **Save** if you changed it.
   (The static website needs this. The data inside is still encrypted by your password. If it is greyed out, your IT has locked it. Ask them to allow it for this one storage account.)
6. In the left menu open **Data management > Static website**. Choose **Enabled**. In *Index document name* type `index.html`. Click **Save**.
7. 📋 Copy the **Primary endpoint**, a web address like `https://sfdxinsights2026.z13.web.core.windows.net/`. **This is the dashboard address you will give to managers.**
8. In the left menu open **Security + networking > Access keys**. Click **Show** next to *key1 > Connection string* and 📋 copy it (starts with `DefaultEndpointsProtocol=https;...`). Treat this like a password.

---

## Part 2: Create the Function App (the "robot" that refreshes the dashboard)

1. Portal search bar: **Function App**, then **+ Create**.
2. Choose hosting **Flex Consumption** (if you see only "Consumption", choose that). Click **Select**.
3. Fill in:
   - **Resource group:** `rg-sfdx-dashboard` (the same one)
   - **Function app name:** e.g. `sfdx-refresh-bia` (must be unique; 📋 note it)
   - **Region:** same as before
   - **Runtime stack:** Python. **Version:** 3.11
   - Leave everything else on default.
4. **Review + create**, then **Create**. Wait for it to finish, then **Go to resource**.

### Add the settings
5. In the left menu open **Settings > Environment variables** (older portals: *Configuration*). On the **App settings** tab click **+ Add** for each of the following:

| Name | Value |
|---|---|
| `DASHBOARD_PASSWORD` | the password managers will type (8+ characters, a long passphrase is best) |
| `WEBSITE_STORAGE_CONNECTION` | the connection string from Part 1, step 8 |

Then add the settings for the option you chose in Part 3. When done click **Apply**, then **Confirm**.

---

## Part 3: Let Azure read the Excel

### Option 1: "Anyone with the link"
1. In SharePoint open the Excel file. Click **Share**, then the gear/"Link settings".
2. Choose **Anyone with the link** and **Can view** (not edit). Click **Apply**, then **Copy link**.
3. In the Function App's App settings (Part 2, step 5) add: `EXCEL_SHARE_LINK` = the link. Apply.

### Option 2: App registration
1. Portal search: **Microsoft Entra ID**. Left menu **App registrations > + New registration**.
2. Name: `sfdx-dashboard-reader`. Supported account types: *this organizational directory only*. Click **Register**.
3. 📋 Copy **Application (client) ID** and **Directory (tenant) ID** from the Overview page.
4. Left menu **Certificates & secrets > New client secret**. Description `dashboard`, expiry 24 months, **Add**. 📋 Copy the secret **Value** now. It is shown only once. Note the expiry date: you must make a new one before then.
5. Left menu **API permissions > Add a permission > Microsoft Graph > Application permissions**. Search `Files.Read.All`, tick it, **Add permissions**.
6. Click **Grant admin consent for <your company>**. If the button is greyed out or errors, **send this to your IT admin**:
   > Please grant admin consent for the Microsoft Graph application permission *Files.Read.All* on the app registration "sfdx-dashboard-reader" (Entra ID > App registrations). It is used only to read one read-only Excel file for a reporting dashboard. If you prefer least privilege, we can scope it with Sites.Selected to just the one SharePoint site.
7. In SharePoint copy the Excel file's web address (Share > Copy link, or the browser address bar).
8. In the Function App's App settings add these four and Apply:

| Name | Value |
|---|---|
| `TENANT_ID` | Directory (tenant) ID |
| `CLIENT_ID` | Application (client) ID |
| `CLIENT_SECRET` | the secret Value |
| `EXCEL_FILE_URL` | the SharePoint link to the Excel |

---

## Part 4: Put the code in the Function App

(Optional first: put your logo at `assets/logo.png` in the project folder and run `python package_function.py` to rebuild `sfdx-function.zip` with the logo. Without it, a text "SmartFleetDX" title is shown.)

1. In the portal top bar click the **Cloud Shell** icon (`>_`). Choose **Bash**. If asked about storage, pick *No storage account required*, choose your subscription, and Apply.
2. In the Cloud Shell toolbar click **Manage files > Upload** and pick **sfdx-function.zip**.
3. Paste this (replace `sfdx-refresh-bia` with your function app name) and press Enter:
   ```
   az functionapp deployment source config-zip --resource-group rg-sfdx-dashboard --name sfdx-refresh-bia --src sfdx-function.zip --build-remote true
   ```
4. Wait 3-5 minutes until it says the deployment succeeded.
5. In the portal, open your Function App > **Functions**. You should see **refresh_dashboard_timer** and **refresh_now**. (Refresh the page if the list is empty.)

---

## Part 5: Test it

1. Function App > Functions > **refresh_now** > **Get function URL** > copy the *default (Function key)* URL and open it in a new browser tab.
   It should say **"Dashboard refreshed: 112 report rows published."**
   If it says "Refresh failed: ...", see Troubleshooting below.
2. Open the **Primary endpoint** address from Part 1, step 7. You should see the password screen. Type your password. The dashboard appears.
3. Done. From now on it updates every 30 minutes by itself.

---

## Daily life
- **Update the Excel as usual.** The dashboard follows within 30 minutes. For an instant update, open the `refresh_now` URL.
- **Change the password:** Function App > Environment variables > edit `DASHBOARD_PASSWORD` > Apply. Takes effect at the next refresh. Tell managers the new one.
- **Share with managers:** send the Primary endpoint address, and send the password separately (a different message).
- **Change the look or the 60% rule:** edit `template.html` or `config.json`, run `python package_function.py`, upload the new zip in Cloud Shell and run the same deploy command again.
- **Change how often it refreshes:** in `function_app.py` the text `0 */30 * * * *` means every 30 minutes (`0 0 * * * *` = hourly).
- **Option 2 only:** calendar a reminder before the client secret expires, then make a new secret and update `CLIENT_SECRET`.

## Troubleshooting
| Symptom | Likely cause and fix |
|---|---|
| Dashboard address shows an error such as "PublicAccessNotPermitted" | Part 1, step 5: enable *Allow Blob anonymous access* on the storage account |
| `Refresh failed: HTTP Error 401/403` using Option 1 | The link is not "Anyone", or sharing is blocked by IT. Use Option 2. |
| `Refresh failed: HTTP Error 403` using Option 2 | Admin consent not granted yet (Part 3, step 6) |
| `Refresh failed: HTTP Error 401` at the login step | Wrong `TENANT_ID` / `CLIENT_ID` / `CLIENT_SECRET`, or the secret expired |
| `KeyError: 'DASHBOARD_PASSWORD'` (or another name) | That app setting is missing. Add it and click Apply. |
| "These columns ... were not found" | A column header was renamed in Excel. Update `columns` in `config.json` and redeploy. |
| Functions list is empty after deploy | Wait a minute and refresh. If still empty: Function App > Log stream or *Diagnose and solve problems*. |
| Dashboard did not change | Hard-refresh the browser (Ctrl+F5). Check the "dashboard refreshed" time under the title. |
| Storage connection error | `WEBSITE_STORAGE_CONNECTION` is wrong, or key access is disabled by IT policy |

## Good to know
- The password is not just a login screen: the numbers are encrypted inside the page, so they cannot be read without it. Use a long passphrase, because anyone can download the page and try passwords offline.
- If someone leaves the company, change the password.
- Anything you can reach through Azure with your company email also works for a colleague, so consider adding a second person as owner of the resource group in case you are away.
