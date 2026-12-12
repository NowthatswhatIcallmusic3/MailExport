# Changelog

## 0.1.7 RC1 — visual alignment candidate

- Reskin only; self-hosted font assets, local font CSP allowance, and version metadata (including the export manifest version).
- Authentication, permissions, data handling, export code and privacy text unchanged. Not yet released.

## 0.1.6 — initial public release, December 2026

- Browser-local selected-folder EML export, index, manifest and checksums, optional attachment and transcript outputs.
- Authorization code + PKCE with delegated Mail.Read only, temporary authorization state and memory-only access token.
- Bounded export, metadata and transcript costs; safe filenames, escaped transcript text, guarded CSV and cancellation.
- Targeted hardening: recognize full-width formula starters and NUL; disable Cancel during the non-cancellable OAuth exchange.
- Production HTTPS and synthetic-mailbox acceptance completed; public wording and documentation updated, no change to the export or authentication logic.
