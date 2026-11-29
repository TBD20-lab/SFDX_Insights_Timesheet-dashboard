# Automatic refresh WITHOUT Azure (free, using GitHub)

**End result:** you edit the Excel on SharePoint as usual. About once an hour GitHub downloads it, rebuilds the dashboard and republishes it at a web address like `https://<your-name>.github.io/sfdx-dashboard/`. Managers open it and type the password. You never run Python.

```
Excel on SharePoint --(hourly)--> GitHub Actions (downloads + rebuilds) --> GitHub Pages website --> managers
```

Cost: free. Time: about 30 minutes the first time.

**Check first:** your company may have a rule about hosting company data outside its own systems. The numbers are AES-encrypted by your password inside the page, and the Excel itself is never stored on GitHub, but a quick OK from IT/management is wise. GitHub Pages on a free account requires a **public** repository (the code is public, the data is not).

---

## Step 0: let GitHub read your Excel (pick ONE)

**Option 1 - "Anyone with the link" (2 minutes, no IT needed)**
SharePoint > open the Excel > **Share** > link settings > **Anyone with the link** > **Can view** > Apply > **Copy link**. 📋 Keep it.
(If "Anyone" is not offered, IT has disabled it: use Option 2.)

**Option 2 - Entra app registration (needs one IT approval, but NO Azure subscription)**
Follow AZURE_SETUP.md, **Part 3, Option 2** (app registration + Files.Read.All + admin consent). 📋 Keep the four values: tenant ID, client ID, client secret, and the Excel's SharePoint link.

---

## Step 1: Create a GitHub account
Go to **github.com** > **Sign up** (a personal email is fine).

## Step 2: Create the repository
1. Click **+** (top right) > **New repository**.
2. Name: `sfdx-dashboard`. Visibility: **Public**. Do not tick any boxes. Click **Create repository**.

## Step 3: Upload the project
1. Unzip **sfdx-github.zip** on your computer.
2. On the new repository page click **uploading an existing file**.
3. Open the unzipped folder, select **everything inside** (including the `.github` folder, which may look hidden: on Windows tick *View > Hidden items*; on Mac press Cmd+Shift+.) and drag it into the browser. Wait until the upload finishes. Click **Commit changes**.
4. Check the repo shows the folder `.github/workflows` with `refresh.yml` inside. If it is missing: **Add file > Create new file**, type the name `.github/workflows/refresh.yml` (typing the slashes creates the folders), paste the contents of that file, and commit.
5. Optional: add your logo. **Add file > Upload files** > put it in a folder named `assets`, called `logo.png`.

## Step 4: Add the secrets (passwords stay hidden)
Repository **Settings > Secrets and variables > Actions > New repository secret**. Add each (name exactly as shown):

| Name | Value |
|---|---|
| `DASHBOARD_PASSWORD` | the password managers will type (8+ characters, long passphrase best) |
| `EXCEL_SHARE_LINK` | *(Option 1 only)* the SharePoint link |
| `TENANT_ID`, `CLIENT_ID`, `CLIENT_SECRET`, `EXCEL_FILE_URL` | *(Option 2 only)* the four values |

## Step 5: Switch on the website
**Settings > Pages**. Under *Build and deployment > Source* choose **GitHub Actions**.

## Step 6: Run it the first time
1. Click the **Actions** tab. If asked, click *"I understand my workflows, enable them"*.
2. Choose **Refresh dashboard** on the left > **Run workflow** > **Run workflow**.
3. Wait 1-3 minutes until it shows a green tick. (Red cross? Click it to read why, and see Troubleshooting.)
4. Go to **Settings > Pages**: it shows *"Your site is live at https://..."*. Open it, type the password. 🎉

From now on it refreshes by itself every hour. For an instant refresh: Actions > Refresh dashboard > Run workflow.

---

## Daily life
- Update the Excel as usual. The dashboard follows within about an hour.
- **Change the password:** Settings > Secrets > `DASHBOARD_PASSWORD` > update, then Run workflow.
- **Change look / 60% rule:** edit `template.html` or `config.json` on GitHub (pencil icon) and commit. It republishes automatically.
- **Change frequency:** edit `.github/workflows/refresh.yml`, the line `cron: "17 * * * *"` (hourly). `"17 */3 * * *"` = every 3 hours.

## Troubleshooting
| Symptom | Fix |
|---|---|
| Red cross, "DASHBOARD_PASSWORD secret is missing" | Step 4: add the secret (exact name) |
| Red cross, `HTTP Error 401/403` (Option 1) | Link is not "Anyone with the link". Re-copy it, or use Option 2 |
| Red cross, `HTTP Error 403` (Option 2) | Admin consent not granted yet |
| Red cross at the "deploy" step, Pages error | Step 5: set Pages source to **GitHub Actions**, then re-run |
| Website shows 404 | Wait a few minutes after the first successful run |
| Dashboard did not change | Ctrl+F5; check the "dashboard refreshed" time under the title |
| "Scheduled workflow disabled" email from GitHub | GitHub pauses schedules after 60 days with no repo activity. Click **Enable workflow** in the Actions tab (or edit any file) |

## Zero-hosting fallback
You can also just email or Teams the generated `docs/index.html` file. It opens directly from the computer with the same password. But you must rebuild and resend it after each update.
