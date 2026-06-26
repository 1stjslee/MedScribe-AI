# MediScribe AI — Prototype

Quick prototype that records speech in browser, transcribes via Web Speech API, categorizes text, and uploads transcripts to SharePoint using Microsoft Graph (client credentials).

Setup

1. Install dependencies:

```
npm install
```

2. Create a `.env` file in the project root with the following values if you want automatic SharePoint upload:

```
TENANT_ID=your-tenant-id
CLIENT_ID=your-app-client-id
CLIENT_SECRET=your-app-client-secret
SHAREPOINT_SITE_ID=your-site-id
SHAREPOINT_FOLDER_PATH=Mediscribe
PORT=3000
```

Notes on SharePoint

- The server uses client credentials flow and requires an Azure AD app with Application permissions to Microsoft Graph to upload files to the site drive. See Microsoft Graph docs for details.

Client-side upload with MSAL (delegated auth)

- You can also upload directly from the browser using MSAL.js and delegated permissions. This lets a signed-in user upload to SharePoint without storing secrets on the server.
- Steps:
	1. Register an app in Azure AD (App registrations → New registration). Choose "Single tenant" or as needed. Add a Redirect URI of type SPA: `http://localhost:3000` (or your deployed origin).
	2. Under API Permissions, add Microsoft Graph delegated permissions: `Sites.ReadWrite.All` and `User.Read`. Click "Grant admin consent" if your tenant requires it.
	3. In the project, copy `public/msal-config.js` from `public/msal-config.js` and fill `clientId` and `authority` (tenant id). Also set `graphSiteId` to your SharePoint site id and optional `graphFolderPath`.
	4. Open the app in Chrome/Edge: the UI shows Sign In / Sign Out controls. After signing in, use "Upload to SharePoint (Client)" to upload the current transcript.

Notes & security

- Client upload requires user consent; users will be prompted to sign in. Do not place client secrets in browser files.
- If you need unattended server-side uploads (no user sign-in), use the server approach with client credentials (see server `.env.example`).

Run

```
npm start

# then open http://localhost:3000 in Chrome or Edge
```
