# MailExport

**Take your correspondence with you.**

MailExport is a small, local-first browser utility for exporting messages from a selected folder in a personal Microsoft mailbox. It is an independent project by Matthew Koppen, released under the MIT licence. Microsoft and Cloudflare do not endorse this project.

Hosted app: https://mailexport.matthewkoppen.com/

## What it does

- Exports individual messages as EML files into a ZIP archive.
- Includes a CSV index, JSON manifest and SHA-256 checksums.
- Optionally extracts separate attachment copies and a printable textual HTML transcript (print to PDF using your browser).
- Offers synthetic sample data with no Microsoft sign-in or mailbox access.

## Try it

Choose **Try with sample data**, select the sample folder, build and download the archive.

For actual mail, use an application registration that you control in Microsoft Entra. It must support personal Microsoft accounts, use a Single-page application (SPA) redirect matching the exact URL displayed by MailExport, and request only delegated Microsoft Graph `Mail.Read`. Do not create a secret, enable implicit grants or add application permissions. Use MFA on the administrative account. Enter the application (client) ID, not a password or secret. Sign in directly with Microsoft and read its consent screen; decline unexpected permissions. No shared application identity is supplied.

Microsoft's registration and configuration guide: https://learn.microsoft.com/en-us/graph/auth-register-app-v2

Registering a redirect on a hosted origin means trusting that origin's delivered code. For greater control, run your own verified copy locally. Read [PRIVACY.md](PRIVACY.md) first. Disconnect locally and revoke app consent in your Microsoft account when finished. Local disconnect is not immediate provider-side access-token invalidation.

## Run locally

Requires Python 3 and a modern browser. From the repository root:

```sh
python serve.py
```

Open exactly http://localhost:8765/ on the same device. The server binds to loopback; do not expose it over a LAN, tunnel or public host. Try sample data first. If using your own app registration for local access, use the exact localhost SPA redirect, not the hosted URL; remove it when no longer needed. Stop the server with Ctrl+C.

## Deploy your own static copy

Deploy only the six runtime assets in `app/` (index.html, app.js, auth.js, core.js, demo.js, style.css) plus the self-hosted `assets/fonts/` directory (including licence files) and `_headers` on Cloudflare Pages. Other hosts must implement equivalent response headers. Use HTTPS, owner-controlled publishing with MFA, no analytics or unrelated scripts, no optional request log exports, and verify served bytes and security headers. Do not upload tests, development servers, credentials or mail archives. The app is intentionally noindex; the portfolio case study is the discovery page. Noindex is not an access control.

## Testing

The runtime has no third-party JavaScript dependencies. Tests use synthetic data and mocked requests, not real account credentials. Node.js 24 and Python 3 were used in release packaging validation.

```sh
node --test tests/core.test.mjs tests/resilience.test.mjs tests/security.test.mjs tests/resource.test.mjs tests/harness-node.test.mjs test_ui.mjs
python tests/verify_zip.py
python test_server.py
```

The Node suite creates synthetic ZIPs in tests/. For the visual candidate, run `node tests/browser-staged.test.cjs` from the repository root to exercise exact static assets and response headers with synthetic intercepted Microsoft requests. Verify the browser archive using `python tests/verify_zip.py tests/browser-sample.zip`. Do not commit generated ZIPs. A separate optional browser test uses Playwright (1.66.0 used in the predecessor device acceptance); install it and its Chromium browser in a trusted desktop environment and run `node tests/browser.test.cjs`. The test explicitly enables Chromium sandbox; do not bypass it. `python serve_task8.py` runs a synthetic-only browser harness at localhost:8766 with connect-src none. Stop the other server first.

## Limits and security

See [PRIVACY.md](PRIVACY.md), [SECURITY.md](SECURITY.md), [ASSURANCE.md](ASSURANCE.md) and [CHANGELOG.md](CHANGELOG.md). This is an early release, not a certified security product, mailbox backup service or forensic acquisition tool. Keep originals.

[MIT licence](LICENSE).
