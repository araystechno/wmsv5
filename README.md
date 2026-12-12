# Import WMS V5 — GitHub Pages + Worker + GAS/Sheets

V5 separates the static PWA frontend from the existing GAS + Google Sheets backend:

```text
Browser → GitHub Pages → Cloudflare Worker → GAS Web App API → Core.gs → Google Sheets
```

The Worker is a thin CORS/API proxy, not a business backend. GAS keeps the stock rules, role checks, audit history and Sheets repository. The frontend is built from `src/` and published by the GitHub Actions workflow.

**Prototype status:** source package prepared and local tests/build/syntax checks passed. It has not been pushed to GitHub or connected to a real GAS deployment, spreadsheet, or Cloudflare account. This is an experimental deployment form of V1, not a replacement for V1–V4.

## Target repository

This package is prepared for `https://github.com/araystechno/wmsv5`. The Pages origin for that project is `https://araystechno.github.io` (the `/wmsv5/` path is not part of the origin). The Worker configuration already uses this allowed origin; update it if you use a custom Pages domain.

## Files

- `src/` — shared ERP UI: login, dashboard, master data, PO/import/shipment, GR/QC, stock-out, opname/adjustment and reports.
- `gas/` — GAS API entry point, shared Core, Sheets adapter, manifest and a small API landing page.
- `worker/` — Cloudflare Worker that handles CORS and forwards the API call server-to-server.
- `scripts/build_pages.py` — bundles the shared UI into a static PWA in `site/`.
- `.github/workflows/deploy-pages.yml` — builds and publishes `site/` to GitHub Pages.

## Security gates — complete before publishing the API

1. **Use a separate copy of the V1 spreadsheet for the first test.** V1 and V5 are separate Apps Script projects and their `ScriptLock`s do not coordinate. Do not operate both as writers to the same workbook.
2. The GAS API must be reachable without a Google login by Cloudflare. The manifest is set to `Execute as: USER_DEPLOYING` and `ANYONE_ANONYMOUS` for that reason. This makes the web-app URL publicly reachable; every `doPost` checks a proxy secret before dispatching any method, and the Worker never sends that secret to the browser. If your Workspace policy prohibits anonymous web apps, stop and use an approved authenticated proxy instead.
3. Generate a random secret of at least 32 characters (for example, `openssl rand -hex 32`). Set the same value as Script Property `WMS_V5_PROXY_SECRET` and Cloudflare Worker Secret `WMS_PROXY_SECRET`. **Never put it in this repository, GitHub variables, frontend, or chat.**
4. `setupWms` creates well-known bootstrap accounts. Before deploying the Worker or exposing login, set four temporary Script Properties with distinct passwords of at least 12 characters: `WMS_V5_ROTATE_PASSWORD_ADMIN`, `WMS_V5_ROTATE_PASSWORD_SUPERVISOR`, `WMS_V5_ROTATE_PASSWORD_GUDANG`, and `WMS_V5_ROTATE_PASSWORD_QC`. Run `rotateBootstrapPasswordsFromEditor` from the Apps Script Editor. It commits salted password hashes and audit entries, then deletes those four temporary properties. The helper is deliberately not in the public API allowlist.
5. Configure Cloudflare rate limiting and monitoring. CORS is not authentication; the WMS login/session/role checks remain mandatory.

## Deploy steps

### 1) GAS + Sheets backend

1. Create a **copy** of the V1 spreadsheet for testing and a standalone Apps Script project.
2. Add all files from `gas/` to that Apps Script project. Set Script Property `WMS_SPREADSHEET_ID` to the copy's ID and set `WMS_V5_PROXY_SECRET` as described above.
3. Run `setupWms` manually from the Apps Script Editor for a fresh workbook; review tabs and headers. Do not expose `setupWms` through any public endpoint.
4. Set the four temporary bootstrap-password properties, then run `rotateBootstrapPasswordsFromEditor` manually. Confirm it reports success and the temporary properties are gone.
5. Deploy as a Web app: **Execute as: Me** / **Anyone, even anonymous**. Copy the `/exec` deployment URL. Keep only this one V5 GAS project as an active writer for the test workbook.

### 2) Cloudflare Worker

1. Edit `worker/wrangler.toml`: set `GAS_WEBAPP_URL` to the GAS `/exec` URL. Keep `ALLOWED_ORIGINS` restricted to the exact frontend origin.
2. From `worker/`, run:

   ```bash
   npx wrangler login
   npx wrangler secret put WMS_PROXY_SECRET
   npx wrangler deploy
   ```

   Enter the same proxy secret used in Apps Script. Save the deployed Worker origin (for example `https://import-wms-v5-gas-proxy.<account>.workers.dev`).

3. `GET /health` checks Worker configuration only, not access to GAS/Sheets. Verify the actual end-to-end route with login after the frontend is deployed.

### 3) GitHub Pages frontend

1. In GitHub repository settings, choose **Pages → Build and deployment → GitHub Actions**.
2. Add repository **variable** `WMS_API_BASE` with the Worker origin. This is public configuration, not a secret.
3. Push to `main` or run **Deploy Import WMS V5 GitHub Pages** manually. The workflow builds `site/` and deploys it.
4. Open `https://araystechno.github.io/wmsv5/`. The service worker caches only the static shell; transactions still require a network connection.

To build manually:

```bash
WMS_API_BASE=https://YOUR-WORKER.workers.dev python3 scripts/build_pages.py
```

## Add this package to the empty GitHub repository

After downloading/extracting the package into a local clone of the target repo:

```bash
git add .
git commit -m "Add Import WMS V5 GitHub Pages and GAS API"
git push -u origin main
```

GitHub authentication must be configured locally. Do not put a personal access token in a remote URL or commit it to the repository.

## Technical notes

- `gas/Code.gs` accepts only a fixed API method allowlist. `setupWms`, bootstrap password rotation and `repairBootstrapPasswordKdf` are not public API methods.
- The proxy secret is held only in Apps Script Script Properties and Cloudflare Worker Secrets. The session token still flows from browser to Worker and GAS in the API body over HTTPS.
- Worker CORS allows only the configured origin, but direct non-browser clients can spoof `Origin`; rely on API authentication, secrets and rate limiting, not on CORS as a security boundary.
- Sheets quotas, row limits and global write serialization still apply. The Worker solves transport/CORS only; it does not turn Sheets into a transactional database or increase concurrent GAS writes.
