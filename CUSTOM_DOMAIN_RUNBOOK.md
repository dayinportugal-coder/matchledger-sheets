# MatchLedger — Custom Domain Activation Runbook

Target domain: `https://matchledger.dayinportugal.com/`

This runbook is the 3-step activation checklist to run **only after Pedro approves** the push and the Netlify DNS CNAME record. Nothing below has been executed yet: no push, no DNS change, no Netlify change, no Google Cloud change.

Prepared locally (already done, committed on local `main`):

- `docs/CNAME` contains exactly `matchledger.dayinportugal.com`.
- Canonical links, `og:url`, JSON-LD `url` / `mainEntityOfPage`, `sitemap.xml` and `robots.txt` in `docs/` now point to `https://matchledger.dayinportugal.com/`.
- `<meta name="google-site-verification">`, the **Google API Usage & Compliance** section, the Google Sheets™ / Google Workspace™ trademark notices and the EUR pricing are unchanged.
- Links to the B2B App Hub (`https://dayinportugal-coder.github.io/`) and to the other apps are unchanged, because they are not MatchLedger pages.

---

## Step 1 — Push the prepared commit (requires Pedro's approval)

```bash
cd /workspace/matchledger-sheets && git push origin main
```

GitHub Pages publishes from the `docs/` folder of `main`, so the `docs/CNAME` file sets the custom domain automatically.

## Step 2 — Netlify DNS CNAME + Enforce HTTPS (0 deploys / 0 Netlify credits)

1. Open Netlify DNS: https://app.netlify.com/teams/dayinportugal/dns/dayinportugal.com
2. Add a DNS record:
   - **Type:** `CNAME`
   - **Name:** `matchledger`
   - **Value:** `dayinportugal-coder.github.io`
   - **TTL:** default
3. In GitHub Pages settings for `dayinportugal-coder/matchledger-sheets` (https://github.com/dayinportugal-coder/matchledger-sheets/settings/pages), confirm the custom domain shows `matchledger.dayinportugal.com` and, once the DNS check passes, tick **Enforce HTTPS**. The certificate can take a few minutes to be issued.
4. Verify all three URLs return HTTP 200 over valid HTTPS:

```bash
curl -I https://matchledger.dayinportugal.com/
curl -I https://matchledger.dayinportugal.com/privacy.html
curl -I https://matchledger.dayinportugal.com/terms.html
dig +short CNAME matchledger.dayinportugal.com
```

Expected: `HTTP/2 200` on each URL, no certificate error, and the CNAME resolves to `dayinportugal-coder.github.io`. Also confirm the homepage still shows the **Google API Usage & Compliance** section.

## Step 3 — Google Cloud OAuth Branding, then Verification Center

1. Open OAuth Branding: https://console.cloud.google.com/auth/branding?project=749629339286
2. Under **Authorized domains**, add `dayinportugal.com`.
3. Update the app URLs (keep only the names **Pedro Carvalho** / **Day in Portugal** and the contact email `dayinportugal@gmail.com`):
   - **Application home page:** `https://matchledger.dayinportugal.com/`
   - **Application privacy policy link:** `https://matchledger.dayinportugal.com/privacy.html`
   - **Application terms of service link:** `https://matchledger.dayinportugal.com/terms.html`
4. Click **Save**, then **Ver problemas** (View issues), then **Pedir nova verificação** (Request re-verification).
5. Once Branding passes, open the Verification Center: https://console.cloud.google.com/auth/verification?project=749629339286
6. Click **Prepare for verification** / **Submit for verification**. Data Access is already saved with the scopes `spreadsheets.currentonly` and `script.container.ui`, and the demo video `https://youtu.be/RMBAS554Bzw`.

---

## Known follow-up (outside `docs/`, not changed)

`src/appsscript.json` still references `https://dayinportugal-coder.github.io/matchledger-sheets/` in `logoUrl` and `openLinkUrlPrefixes`. GitHub Pages redirects the old project URL to the custom domain, so this does not block Branding, but it can be updated to `https://matchledger.dayinportugal.com/` in a later Apps Script deployment if desired.
