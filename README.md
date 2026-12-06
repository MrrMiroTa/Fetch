# Electrician Work Tracker — OneDrive mini web app

This is a small dashboard for the `Plan Electrician.xlsx` workbook. It reads the current workbook directly from a OneDrive sharing link. It does **not** import or store a workbook copy in the website. The backend downloads the workbook into memory when refreshing and parses its first visible worksheet.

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
4. Ensure downloading is allowed (Block download off).
5. Apply settings and copy the link.

An Anyone link allows anyone holding it to view the workbook. Do not use it for confidential data. An organization-only or sign-in-required link needs Microsoft sign-in and Microsoft Graph permissions, which are not part of this simple connector.

## 2. Run locally on Windows

Install Node.js 20 or newer. Extract this ZIP, open PowerShell in the project folder, and run:

```powershell
npm install
npm start
```

Open <http://localhost:3000>, paste the OneDrive sharing link, and press **Connect OneDrive**. The link is saved in that browser's local storage.

You can check that the backend is running by opening <http://localhost:3000/api/data>. It should return a JSON message saying the API is online. That GET is only a health check; the dashboard uses POST to read the workbook.

## 3. Deploy to Vercel

1. Upload the **complete project folder** to a GitHub repository (all files listed above).
2. In Vercel, import that repository as a new project.
3. Keep the project root set to the folder containing `package.json`, `api/`, `lib/`, `public/`, and `vercel.json`.
4. Deploy. Vercel should detect `api/data.js` as a serverless function and serve `public/index.html` as the site.
5. Open the deployed website, paste the OneDrive view-only sharing link, and connect.

After deployment, open `https://YOUR-DOMAIN/api/data`. It should show the API-online JSON message. If that URL returns a platform 404/405 page, the API folder was not deployed or the Vercel project root is pointing at the wrong folder.

## Auto refresh

After connecting, the browser asks the backend for the latest workbook every 30 seconds. The backend has a 15-second in-memory cache. This is polling, not an instant OneDrive push notification, so a saved change should normally appear on the next poll (typically within 30–45 seconds).

## Troubleshooting

- **HTTP 405 on Connect:** the full backend was not deployed, or the site is hosted on a static-only service. Deploy this entire project to Vercel (or run it with `npm start`); do not deploy the standalone HTML file.
- **HTTP 401 / sign-in required:** the sharing link is not anonymous. Create an Anyone link or implement Microsoft sign-in with Graph.
- **HTML instead of Excel:** the link did not provide the `.xlsx` download. Check that downloading is allowed and that this is a workbook share link.
- **Missing columns:** check that the first visible sheet has all eight headers above in row 1.
- **File too large:** the connector allows up to 30 MB per workbook.

## Security

- The workbook is read-only from this app; it is never modified.
- The sharing link is stored in the browser's local storage and sent to the backend only when connecting or refreshing.
- The API only accepts HTTPS OneDrive and SharePoint links and restricts redirect hosts.
- Anyone who can access the dashboard can see the workbook rows returned by the API. Add dashboard authentication before using it with sensitive staff or customer information.
