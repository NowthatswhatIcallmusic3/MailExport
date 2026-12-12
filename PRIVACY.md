# Privacy and limitations

MailExport is a static browser application. It has no application backend, database, analytics script or third-party runtime script. It makes authenticated requests from your browser to Microsoft for a selected folder and constructs the archive locally. The host delivers the application assets and may process routine network/connection metadata, including callback URL data; provider internal logging and retention are not independently established. Microsoft handles sign-in, authorization and Graph requests under its own policies.

- Delegated Mail.Read permission authorizes whole-mailbox reading, even though the tool only requests selected-folder contents. Use only accounts and correspondence you are authorized to access.
- OAuth uses authorization code with S256 PKCE, temporary session state and a short-lived in-memory bearer token. There is no persistent token storage or refresh token request. Disconnect removes app state locally, not the provider grant or already issued tokens. Revoke consent separately; immediate token invalidation is not guaranteed.
- Downloaded ZIPs are unencrypted and may contain sensitive data. Secure storage, sharing and retention are your responsibility. EML, attachments and CSV are untrusted content; do not open untrusted attachments or enable spreadsheet formulas. Import CSV as text. Formula neutralization is not foolproof.
- Up to 1,000 messages and 75 MiB of export-file payload per run (ZIP headers add size). Transcript cap 16 MiB, additional response/metadata caps apply. Browser memory usage can exceed these limits. Choose smaller folders or disable optional content when necessary.
- Subfolders are separate. Linked cloud files are not downloaded. Microsoft supplies MIME representations of stored messages. The transcript is rendered as escaped text, not a replica of original email styling. Hashes check exported bytes, not authenticity, completeness over time or legal admissibility.
- MailExport does not modify or delete messages. It is not a substitute for retaining originals.

Microsoft privacy: https://privacy.microsoft.com/privacystatement
Cloudflare privacy: https://www.cloudflare.com/privacypolicy/

Version 0.1.6, 12 December 2026.
