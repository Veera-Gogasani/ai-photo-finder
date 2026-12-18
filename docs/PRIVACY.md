# Privacy & security notes

## Data flow
- **Authentication:** Microsoft Entra ID (OAuth 2.0 authorization-code flow with PKCE). Tokens are stored in the tab's `sessionStorage` and are discarded when the tab closes. There is no client secret.
- **Authorization:** delegated, read-only Graph scopes. Every request runs as the employee, so SharePoint enforces their existing permissions for listing, thumbnails and downloads.
- **Photos:** read directly from SharePoint into the employee's browser. They are never sent to any other server, and the app has no backend.
- **Biometrics:** face descriptors (128 numbers per face) are calculated in the browser. Descriptors of event photos are thrown away right after comparison. Only the employee's own reference descriptor is kept, in memory, until sign-out, tab close, or **Clear my face data**. Nothing is written to disk, local storage or a server.
- **Models:** face models are served from the app's own origin, not a third-party CDN.

## Repository hygiene
- No secrets in source: `.env*` and `public/config.json` are git-ignored, and real values live in deployment secrets.
- The SharePoint folder link is supplied only at deploy time.
- The dev-only mock (`src/dev/mock.ts`) is removed from production builds.

## Hardening (Docker/nginx)
- Content-Security-Policy that allows only `login.microsoftonline.com`, `graph.microsoft.com`, `*.sharepoint.com` and `*.svc.ms`
- `X-Frame-Options: DENY`, `Referrer-Policy: no-referrer`, `nosniff`, and a camera-only Permissions-Policy
- Non-root nginx

## Responsible use
- Similarity is not identity: results must be reviewed by the employee.
- Get HR/Legal approval and show an employee notice before launch (DPDP Act 2023, plus GDPR/BIPA for overseas staff).
- Do not use this tool to search for, or download photos of, other people without their consent.
