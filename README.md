# Combined License Dashboard (Zoho + Microsoft 365)

## What this is
- `backend/` — Express API that pulls license/seat data from Zoho Mail and Microsoft Graph, normalizes it, caches it, and serves it.
- `frontend/index.html` — Standalone dashboard (no build step). Open it in a browser, or host it anywhere.

Ships with mock data switched ON so it runs immediately. Flip one setting to go live.

## Quick start (mock data, 2 minutes)
```bash
cd backend
npm install
npm start
```
Then open `frontend/index.html` in your browser. You'll see sample Zoho + Microsoft numbers.

## Going live with real data

### 1. Microsoft 365 — Azure AD app registration
1. Go to portal.azure.com → **Azure Active Directory** → **App registrations** → **New registration**.
2. Name it (e.g. "License Dashboard"), single tenant, no redirect URI needed.
3. Under **API permissions** → **Add a permission** → **Microsoft Graph** → **Application permissions** → add `Organization.Read.All`.
4. Click **Grant admin consent** (needs Global Admin).
5. Under **Certificates & secrets** → **New client secret** → copy the value immediately (shown once).
6. Copy your **Tenant ID**, **Client ID**, and the secret into `backend/.env`.

### 2. Zoho — API console app
1. Go to api-console.zoho.com → **Add Client** → **Server-based Applications**.
2. Set a redirect URI (can be `https://localhost` for a one-time token grab).
3. Note the **Client ID** and **Client Secret**.
4. Generate a refresh token (one-time): visit the Zoho OAuth consent URL with scope
   `ZohoMail.organization.accounts.READ`, authorize, exchange the returned `code` for a refresh token via `POST {accounts-domain}/oauth/v2/token`.
5. Find your **Organization ID (zoid)** in Zoho Mail admin console → Organization Details.
6. Put client ID, secret, refresh token, and org ID into `backend/.env`.

### 3. Activate live mode
Copy `.env.example` to `.env`, fill in the values above, then set:
```
USE_MOCK_DATA=false
```
Restart the backend. The dashboard now shows real numbers and refreshes hourly (also refreshable on demand from the UI).

## Deploying for real use
- Backend: any Node host (Render, Railway, a small VM, an internal server). Keep `.env` out of version control.
- Frontend: can be served as a static file from the same host, or anywhere (S3, Netlify, an internal portal) — just set `window.LICENSE_API_BASE` at the top of `index.html` to your backend's public URL.
- Lock down the dashboard with basic auth or put it behind your VPN/SSO, since it shows org-wide license counts.

---

## Sent Items not syncing with dual delivery — why, and how to fix it

This isn't a software bug to "build a fix" for — it's how dual delivery (mail forwarding/routing copies between Zoho and Microsoft) works structurally. Here's what's actually happening and the real fixes:

**Why it happens:**
Dual delivery typically works by having one platform (say Microsoft) route/forward a copy of incoming mail to Zoho, or vice versa, often via connectors, transport rules, or journaling. When a user **sends** an email from Outlook, Exchange logs it in that user's *Sent Items* — but Zoho never "sees" that send event; it only sees whatever arrives via the dual-delivery routing, which is normally inbound mail flow, not outbound. So Zoho's mailbox copy never gets a matching Sent Items entry, because nothing told it "this message was sent by the user," only "this message exists."

**Real fixes, in order of how clean they are:**

1. **IMAP/EWS-based Sent Items sync tool** (most reliable): Use a sync utility that explicitly copies the Sent folder between the two mailboxes via IMAP (Zoho supports IMAP; Microsoft via Graph API or EWS). Tools like **CodeTwo**, **Mailbox Migration tools with "Sent Items sync"**, or a custom scheduled script using:
   - Microsoft Graph: `GET /me/mailFolders/SentItems/messages` (or app-only with `Mail.Read`)
   - Zoho Mail API: `POST /api/accounts/{accountId}/messages` to insert into Zoho's Sent folder
   
   A scheduled job polls one side's Sent folder for new items since the last run and pushes them into the other's Sent folder via API. This is a buildable script — I can write it if you confirm you want it.

2. **BCC-to-self trick at send time**: Configure an Outlook/Exchange transport rule that BCCs every outbound message to a Zoho mailbox alias, and a corresponding Zoho rule that auto-files messages from that alias into Sent (via a sieve/filter rule rather than Inbox). Less clean, but no extra infrastructure.

3. **Check if your dual-delivery tool already has Sent-sync as a toggle.** Several dual-delivery/coexistence tools (used during migrations) have a "sync sent items" checkbox that's off by default — worth checking your current tool's settings before building anything custom.

If you want, I can write the actual Sent Items sync script (option 1) as a third component of this project — it would slot in as `backend/services/sentItemsSync.js` with a scheduled job, same pattern as the license pollers.

## Sent Items sync — now included (backend/services/sentItemsSync.js)

This runs automatically every 5 minutes once configured: it checks Zoho's Sent folder for anything new, and copies it into the matching Microsoft mailbox's Sent Items.

### How it works
1. Polls each mapped Zoho account's Sent folder for messages newer than the last successful sync (tracked in `backend/sync-state/sent-items-sync-state.json`, created automatically).
2. Downloads the raw MIME for each new message.
3. Imports that MIME directly into the corresponding Microsoft mailbox's Sent Items folder via Graph.
4. Saves progress so it never re-imports the same message twice.

### Setup
1. **Map your mailboxes.** Open `backend/services/sentItemsSync.js` and fill in `MAILBOX_MAP`:
   ```js
   const MAILBOX_MAP = [
     { zohoAccountId: '60001234567', msUserPrincipalName: 'jane@yourcompany.com' },
     { zohoAccountId: '60001234999', msUserPrincipalName: 'sam@yourcompany.com' },
   ];
   ```
   - Find a Zoho `accountId` in Zoho Mail admin console under that user's account details, or via `GET {api_domain}/api/accounts`.
   - `msUserPrincipalName` is just that person's Microsoft 365 sign-in address.

2. **Permissions needed:**
   - Zoho: same OAuth app as the license dashboard, scope `ZohoMail.messages.READ` and `ZohoMail.folders.READ` added to your existing Zoho client.
   - Microsoft: your existing Azure AD app needs the application permission `Mail.ReadWrite` (admin-consented), in addition to `Organization.Read.All`.

3. **That's it.** With `.env` filled in and `USE_MOCK_DATA=false`, the cron job in `server.js` runs the sync every 5 minutes. You can also trigger it on demand:
   ```bash
   curl -X POST http://localhost:4000/api/sent-items-sync/run
   ```

### Notes and limits
- This is one-directional (Zoho → Microsoft), matching your scenario. To mirror Microsoft-sent mail back into Zoho too, the same pattern works in reverse — ask if you want that added.
- Runs per-mailbox, so it scales to as many users as you list in `MAILBOX_MAP`. For larger orgs, move that mapping into a small database table instead of a hardcoded array.
- If a message fails to import (e.g. transient API error), it's skipped and retried next cycle — it won't get stuck or duplicate.
- Attachments are preserved automatically since the whole raw MIME is copied, not just text.

## Login & Role-Based Access (RBAC)

The dashboard now requires sign-in. Two roles:
- **admin** — full access: view dashboard, trigger manual refresh, trigger Sent Items sync, manage users
- **viewer** — read-only: can see the dashboard, cannot trigger any actions

### First login
On first startup, if no users exist yet, a default admin account is created automatically and printed once in the server logs:
```
username: admin
password: ChangeMe123!   (or whatever you set DEFAULT_ADMIN_PASSWORD to in .env)
```
**Log in once, then add your real accounts and either delete this default account or change its password.**

Set a strong `JWT_SECRET` in `.env` before going live — this signs the login tokens. Any long random string works:
```bash
openssl rand -hex 32
```
Paste that into `JWT_SECRET=` in `.env`.

### Managing users
There's no UI for this yet — manage users via API calls (as an admin, using your login token):

**Add a user:**
```bash
curl -X POST http://localhost:4000/api/users \
  -H "Authorization: Bearer YOUR_ADMIN_TOKEN" \
  -H "Content-Type: application/json" \
  -d '{"username":"jane","password":"SomeStrongPassword!","role":"viewer"}'
```

**List users:**
```bash
curl http://localhost:4000/api/users -H "Authorization: Bearer YOUR_ADMIN_TOKEN"
```

**Remove a user:**
```bash
curl -X DELETE http://localhost:4000/api/users/jane -H "Authorization: Bearer YOUR_ADMIN_TOKEN"
```

To get `YOUR_ADMIN_TOKEN`, log in once via the dashboard, open browser dev tools → Application/Storage → Local Storage → copy the `token` value from `licenseConsoleAuth`. Or call `/api/login` directly with curl and copy the token from the response.

Users are stored in `backend/users.json` (passwords hashed with bcrypt, never stored in plain text). Keep this file out of version control.

## Creating mailboxes from the dashboard (new)

Admins now see a **"Provision new mailbox"** panel at the bottom of the dashboard. Fill in name, email addresses for each platform, and a temporary password, check which platform(s) to create the account in, and submit — it calls Zoho's account-creation API and/or Microsoft Graph's user-creation API in one go and shows you the raw result from each.

**Extra permission needed:** add `User.ReadWrite.All` (application, admin-consented) to your existing Azure AD app, in addition to `Mail.ReadWrite` and `Organization.Read.All`.

**Zoho field names:** the request sent to Zoho follows their documented account-creation schema (`primaryEmailAddress`, `password`, `firstName`, `lastName`, `displayName`). If your Zoho plan responds with a field-mismatch error, check Zoho's current API docs for your account type and adjust `backend/services/zoho.js` → `createUser()` accordingly — Zoho occasionally varies this between Mail-only and Zoho One plans.

## Bidirectional Sent Items sync (now both directions)

Originally this only mirrored Zoho → Microsoft. Now it runs both ways automatically:
- Every 5 minutes: Zoho → Microsoft
- Every 5 minutes (offset by 2 min): Microsoft → Zoho

Both directions use the same `MAILBOX_MAP` in `backend/services/sentItemsSync.js` — no extra config needed beyond what you already set up.

**Loop protection:** every message copied by this tool gets a hidden marker header (`X-License-Dashboard-Synced`). When either sync direction scans a Sent folder, it skips anything already carrying that marker — so a message synced Zoho→Microsoft won't bounce back to Zoho, and vice versa.

**Admin manual triggers:** two buttons on the dashboard — "Sync Sent Items: Zoho → Microsoft" and "Sync Sent Items: Microsoft → Zoho" — or via curl:
```bash
curl -X POST http://localhost:4000/api/sent-items-sync/run -H "Authorization: Bearer YOUR_ADMIN_TOKEN"
curl -X POST http://localhost:4000/api/sent-items-sync/run-reverse -H "Authorization: Bearer YOUR_ADMIN_TOKEN"
```

**One thing to verify for your Zoho plan:** the Microsoft→Zoho import call uses `POST /api/accounts/{accountId}/messages/import` with `Content-Type: message/rfc822`. Some Zoho account types expose this slightly differently (e.g. nested under `/folders/{folderId}/messages/import`). If the first reverse sync logs an error, check Zoho's current Mail API docs for the exact import path for your plan and adjust `importIntoZohoSent()` in `sentItemsSync.js`.



