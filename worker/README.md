# Photo-folder API (Cloudflare Worker)

Lets AI Photo Finder load a **personal OneDrive** folder (and all sub-folders) automatically — employees need no download and no sign-in.

- The folder owner opens `https://<worker>.workers.dev/auth/start` once and signs in with the personal Microsoft account that owns the folder (read-only, `Files.Read`). No client secret is used (PKCE public client).
- The refresh token is stored in Workers KV (`APF_KV`). Only photos inside `FOLDER_PATH` are ever listed or served.
- Revoke any time: account.microsoft.com → Privacy → Apps and services.

Endpoints: `/api/status`, `/api/photos`, `/api/thumb/:id?size=medium|large|c1600x1600`, `/api/file/:id`.

Live URL: https://ai-photo-finder-api.gogasani2009.workers.dev (deployed by Cloudflare Workers Builds from this folder on every push to main).

Setup: create a KV namespace, bind it as `APF_KV`, set `MS_CLIENT_ID` (app registration for *personal Microsoft accounts*, redirect URI `https://<worker>/auth/callback` under *Mobile and desktop applications*, public client flows enabled), then set the GitHub Actions variable `PHOTO_API_URL` to the worker URL and redeploy the site.
