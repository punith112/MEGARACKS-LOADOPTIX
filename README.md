# MEGARACKS LoadOptix V1.4.0

Offline-first rack, outer 5-ply carton and truck loading planner with editable fleet dimensions, interactive 2D/3D views, customer/document metadata, local plans, exports, login and optional Google Sheets synchronization.

## GitHub Pages

1. Open **Settings → Pages** in this repository.
2. Under **Build and deployment**, choose **Deploy from a branch**.
3. Choose **main**, **/ (root)**, then **Save**.
4. Open `https://punith112.github.io/MEGARACKS-LOADOPTIX/` after GitHub finishes deployment.

The repository contains the login-protected release, not the no-login preview. The initial plaintext password is deliberately excluded from GitHub and is supplied separately in `START_HERE.txt` with the private package.

## Google Sheets backend

1. Open <https://script.google.com>, create a **New project**, and replace its code with `Google_Apps_Script.gs`.
2. Save, select `setup`, and click **Run**. Approve the requested Google permissions.
3. `setup()` creates one **MEGARACKS LoadOptix Data** spreadsheet in your Google Drive and reuses its ID on later runs. It contains Vehicles, Products, Plans, Users and Audit_Log tabs. Run `getWorkbookInfo` if you need its URL again.
4. Choose **Deploy → New deployment → Web app**. Set **Execute as: Me** and **Who has access: Anyone**, then deploy and copy the real `/exec` URL.
5. In `index.html`, paste that URL between the quotes in `HARDCODED_APPS_SCRIPT_URL` near the start of the main app script. Commit the updated HTML. Alternatively, use the app's Cloud dialog on each browser.
6. Sign out and sign in again. Cloud login then verifies passwords server-side against the Users tab; Cloud push/pull shares the same workbook across devices.
7. Change the initial admin password before shared use: edit the placeholder inside `changeAdminPassword`, run it once, then immediately remove the plaintext password from the code. Deploy a **New version** afterwards.
8. After **every** later Apps Script edit, use **Deploy → Manage deployments → Edit → New version → Deploy** on the same deployment. Saving alone does not update the live web app.

## Access model

- Hosted static mode reads `auth-config.json` without cache on every login. This is a basic access gate, not server-grade secrecy, because a static site must expose its verifier.
- Apps Script mode is recommended for teams: salted SHA-256 password hashes, eight-hour server sessions, roles, throttling, write locks and audit records.
- Passwords are not saved in localStorage. Browser drafts and named plans remain device/browser-local until Cloud push is used.
- `START_HERE.txt`, plaintext credentials and test files must never be committed.

## Performance and offline use

The HTML embeds Three.js and WOFF2 fonts; there are no CDN requests. `sw.js` caches only the application shell for repeat visits/offline reopening. It does not intercept `auth-config.json` or Google Apps Script traffic.

## Planning limits

Rectangular bounding-box simulation checks collisions, permitted rotations, support area, non-stackable items and payload. It does not certify axle loads, carton crush strength, lashing, centre of gravity or legal transport safety. Confirm final loading with packaging and transport teams.
