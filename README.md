# MatchLedger — Bank & Invoice Reconciliation for Google Sheets™

Production-ready Google Workspace™ Editor Add-on built by **Pedro Carvalho Apps** (`dayinportugal@gmail.com`) at **€0 infrastructure cost**.

## Structure

- `src/appsscript.json` — V8 manifest with minimal OAuth scopes (`spreadsheets.currentonly`, `script.container.ui`) — no external requests.
- `src/engine.js` — Pure JS 5-pass reconciliation engine (EU/US amount & date parser, exact/ref match, fee-tolerance match, fuzzy counterparty + vendor alias match, split/batch payment detection, suspect duplicate detection, Free 50-row cap vs Pro unlimited).
- `src/Code.js` — Apps Script menu, sidebar bridge, 1-click sample data generator, native Sheets output formatting, and offline Gumroad license-key activation (no network calls).
- `src/Sidebar.html` — Native Google Sheets™ Material 3 300px sidebar (Reconcile, Rules, License tabs).
- `tests/engine.test.js` — 18 unit tests using Node's built-in `node:test` runner (zero external dependencies).
- `docs/` — GitHub Pages product, documentation, privacy policy, terms, and support site.
- `marketplace/assets/` — `128x128` & `32x32` app icons and three `1280x800` Google Workspace™ Marketplace screenshots.

## Run Unit Tests

```bash
node --test tests/engine.test.js
```

---
Google Sheets™ and Google Workspace™ are trademarks of Google LLC.
