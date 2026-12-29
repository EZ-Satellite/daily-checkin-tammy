# Tammy's Check-in

A phone-first web app (installable on iPhone via Share > Add to Home Screen) that logs daily check-ins straight into an Excel tracker in OneDrive through Microsoft Graph.

- No server and no database: the app runs in the browser and writes to the workbook directly.
- Permissions: `Files.ReadWrite` only (OneDrive files). Revoke at https://account.live.com/consent/Manage.
- The spreadsheet is chosen in the app after sign-in. Each day is read using the nearest heading row above it; labels and grouping live in `fields.js`.
- Offline: saves made without a connection are kept on the phone and synced later.
- Demo mode with sample data: add `?demo` to the URL, or leave `clientId` empty in `config.js`.

## Files
- `config.js` – client ID, default tab name, version
- `fields.js` – how each column is shown
- `sheet.js` – parses the sheet layout (pure functions)
- `data.js` – Microsoft Graph backend and demo backend
- `app.js`, `app.css`, `index.html` – the UI
- `sw.js` – offline cache. Bump `VERSION` on every release so phones update.
