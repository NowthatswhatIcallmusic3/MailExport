# Release assurance — v0.1.6

Owner: Matthew Koppen. Release plan approved 12 December 2026 (AEST).

The development and acceptance process used a proportionate risk-based review for a local-first, read-only personal utility. It is not a certification or independently audited service.

## Evidence

- v0.1.5 targeted acceptance on Windows and Android plus a controlled Microsoft synthetic mailbox export.
- Separate-context AI technical challenge (same model family, not an external auditor). Findings included CSV full-width formula initiators and a misleading Cancel control during token exchange; v0.1.6 remediated both. Other earlier fixes addressed stale archive links, token/scope validation, resource expansion, metadata accuracy and Unicode filenames.
- v0.1.6 developer automated tests (45), synthetic harness (10), loopback server and ZIP consistency checks passed. Review of the targeted delta passed.
- Hosted candidate: six static asset bytes verified against the exact candidate, HTTPS redirect and expected security headers confirmed. Optional application analytics disabled; owner confirmed no Logpush exports. Hosting account MFA and secured recovery codes evidenced.
- Production-origin controlled synthetic mailbox sign-in and export: two messages, seven archive files, six checksum records verified; EML, CSV, transcript and separate/embedded attachment consistency checked. Test consent revoked and test redirect removed afterwards.
- Public release packaging changes only visible release/privacy/configuration wording in index.html and the version badge text in app.js; export, auth, demo, CSS and response headers unchanged. No additional live mailbox test required for that copy-only delta.

## Residual risk

Risk remains from compromised host or browser, broad delegated mail-read scope, plaintext archives, unsafe attachments and spreadsheet behavior, non-forensic export, device/provider limits, publishing account compromise, callback/log disclosure and incomplete immediate token invalidation assurance. No unresolved high or critical risk was identified in the bounded assessment; this is not proof that vulnerabilities are absent. Host provider internal logging, actual all-network browser egress, spreadsheet execution and fixed process-memory ceilings were not independently established.

Owner accepted remaining risks for this scope, after documented mitigations and the final targeted checks. Public repo reporting and publishing controls are part of the release process. No personal data or private acceptance materials are included in this repository.

Release packaging validation: 46/46 Node test entries including the synthetic harness wrapper, ZIP/EML/attachment verification and local server checks passed. The release ZIP excludes all generated ZIPs and historic private test logs.
