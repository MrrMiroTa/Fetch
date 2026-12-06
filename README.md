# Electrician Work Tracker — OneDrive mini web app

This is a small dashboard for the `Plan Electrician.xlsx` workbook in **Personal OneDrive**. It reads the current workbook from a OneDrive sharing link. It does **not** import or store a workbook copy in the website. The backend downloads the workbook into memory when refreshing and parses its first visible worksheet. The Personal OneDrive connector resolves short `1drv.ms` links, tries the direct download route first, follows approved Microsoft file-host redirects (including `microsoftpersonalcontent.com`), and keeps the older OneDrive API route only as a final fallback.

## Workbook columns

The first worksheet must contain these headers in row 1:

- `No`
- `Date`
- `Electrician`
- `User`
- `New Install`
- `Maintenance`
- `Reinstall`
- `Province`

## Important: deploy the full project

Do **not** deploy only `electrician-dashboard.html`, and do not use GitHub Pages or another static-only host for this connected version. The browser sends a POST request to `/api/data`; the backend in `api/data.js` must run on the same website host. A static-only host commonly returns HTTP 405 because it cannot run that POST endpoint.

Use the complete project folder/repository containing:

- `public/index.html` (the dashboard page)
- `api/data.js` (Vercel serverless API)
- `lib/workbook.js` (Excel reader)
- `package.json`
- `vercel.json`

## 1. Create a OneDrive view link

1. Open the workbook in OneDrive.
2. Choose **Share** → **Link settings**.
3. Select **Anyone with the link** and **Can view**.
4. In the link settings, make sure **Block download** is off if that option is shown.
5. Apply settings and copy the link.
6. Test the copied link in a private/incognito browser window that is not signed in to Microsoft. It must let you download the `.xlsx` file, not only open the Excel web viewer.

An Anyone link allows anyone holding it to view the workbook. Do not use it for confidential data. An organization-only or sign-in-required link needs Microsoft sign-in and Microsoft Graph permissions, which are not part of this simple connector.

## 2. Run locally on Windows

Install Node.js 20 or newer. Extract this ZIP, open PowerShell in the project folder, and run:

```powershell
npm install
npm start
```

Open <http://localhost:3000>, paste the OneDrive sharing link, and press **Connect OneDrive**. The link is saved in that browser's local storage.

You can check that the backend is running by opening <http://localhost:3000/api/data>. It should return a JSON message saying the API is online. That GET is only a health check; the dashboard uses POST to read the workbook.

## 3. Deploy to Vercel (important)

Vercel must deploy the **project folder itself**. The `api` folder must be directly inside the configured Root Directory—not one level deeper.

The correct layout is:

```text
project-root/
  package.json
  vercel.json
  api/
    data.js
    health.js
  lib/
    workbook.js
  public/
    index.html
```

Steps:

1. Push the contents of this project folder to a GitHub repository. Do not upload only `electrician-dashboard.html` and do not commit `.env`.
2. In Vercel, import that repository.
3. In **Project Settings → Build and Deployment**, set **Root Directory** to the folder shown above—the folder containing `package.json` and `api/`. If the repository contains this project inside a subfolder, select that subfolder.
4. Use **Framework Preset: Other** and leave the Build Command blank (no build step is needed). Keep the Output Directory as `public` (Vercel's default for an Other project when a `public/` folder exists), because `public/index.html` is the dashboard.
5. Keep the default Install Command (`npm install`) so dependencies listed in the root `package.json` are installed.
6. Deploy or redeploy after changing the Root Directory.
7. Open `https://YOUR-DOMAIN/api/health`. It must return JSON with `"success": true` and `"service": "electrician-onedrive-mini"`.
8. Then open `https://YOUR-DOMAIN/api/data`. A GET request should return the API-online health message. The dashboard uses POST on the same endpoint to read the workbook.

If `/api/health` displays the website HTML, a Vercel 404/405 page, or a platform page instead of JSON, stop there: the function is not deployed at the configured project root. Check Root Directory and redeploy. If `/api/health` works but Connect still returns 405, send the deployed website URL and the HTTP response details so the API route can be diagnosed.

Vercel discovers Node.js functions placed in the root `api/` directory. See the [Vercel Node.js Functions documentation](https://vercel.com/docs/functions/runtimes/node-js).

## Auto refresh

After connecting, the browser asks the backend for the latest workbook every 30 seconds. The backend has a 15-second in-memory cache. This is polling, not an instant OneDrive push notification, so a saved change should normally appear on the next poll (typically within 30–45 seconds).

## Troubleshooting

- **HTTP 405 on Connect:** the full backend was not deployed, or the site is hosted on a static-only service. Deploy this entire project to Vercel (or run it with `npm start`); do not deploy the standalone HTML file.
- **HTTP 401 / sign-in required:** the connector now tries Personal OneDrive direct-download routes before the legacy API. Some newer Personal OneDrive links still return an interactive sign-in page instead of anonymous file bytes. First test the link in a private/incognito window. If it opens only for a signed-in account, a Microsoft account OAuth connector (Microsoft identity platform + Graph) is required; changing the view permission alone will not make the server's anonymous download work.
- **HTML instead of Excel:** OneDrive returned its web viewer rather than the `.xlsx` download. Check that downloading is allowed and that the link opens the file without sign-in in a private/incognito window.
- **Missing columns:** check that the first visible sheet has all eight headers above in row 1.
- **File too large:** the connector allows up to 30 MB per workbook.

## Security

- The workbook is read-only from this app; it is never modified.
- The sharing link is stored in the browser's local storage and sent to the backend only when connecting or refreshing.
- The API only accepts HTTPS Personal OneDrive links and restricts redirects to approved Microsoft/OneDrive file-host domains.
- Anyone who can access the dashboard can see the workbook rows returned by the API. Add dashboard authentication before using it with sensitive staff or customer information.

## Signed-in access with Microsoft Graph (fixes HTTP 401 on Personal links)

Some Personal OneDrive links open in a private window but refuse a server-side anonymous download (HTTP 401). The connector can instead read the file with your own Microsoft account.

1. Go to https://entra.microsoft.com > App registrations > New registration.
   - Supported account types: **Personal Microsoft accounts only** (or "any directory and personal accounts").
   - Leave Redirect URI empty.
2. Open the app > Authentication > **Allow public client flows = Yes** > Save.
3. API permissions > Add > Microsoft Graph > Delegated > **Files.Read** (and offline_access).
4. Copy the **Application (client) ID**, then run locally:
   `MS_CLIENT_ID=<id> node scripts/get-refresh-token.js` (PowerShell: `$env:MS_CLIENT_ID="<id>"; node scripts/get-refresh-token.js`)
   and sign in with the account that owns the workbook.
5. In Vercel > Settings > Environment Variables add `MS_CLIENT_ID` and `MS_REFRESH_TOKEN`, then redeploy.
6. Keep pasting the same OneDrive sharing link in the dashboard. When these variables exist the server uses Graph first and the anonymous routes only as a fallback.

Refresh tokens expire after about 90 days of inactivity; if you see "Microsoft sign-in failed", run the script again and update `MS_REFRESH_TOKEN`.

## Easiest: paste an Embed link (no setup)

1. Open OneDrive (onedrive.live.com), select the workbook, and choose **Embed** in the top menu.
2. Click **Generate**, then copy only the URL inside `src="..."` (it starts with `https://onedrive.live.com/embed?...`).
3. Paste that URL into the dashboard. The server rewrites it to the download endpoint.
