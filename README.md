# AI Photo Finder

Employees sign in with their company **Microsoft 365** account, upload a reference photo or take a selfie, and **AI Photo Finder** searches every photo in a SharePoint / OneDrive event folder and all its sub-folders (for example `VYBE 2026`). It shows every photo they are likely in, including group photos, and lets them download originals one by one or as a ZIP.

![Navy-and-white dashboard with three steps, live counters and a matching-photo gallery](docs/screenshot.png)

## Highlights

| Area | What it does |
|---|---|
| Sign-in | Official Microsoft 365 sign-in page (Microsoft Entra ID, OAuth 2.0 auth-code flow with PKCE). The app never sees passwords and has **no client secret**. |
| Permissions | Read-only, **delegated** Microsoft Graph permissions (`User.Read`, `Files.Read.All`, `Sites.Read.All`). Graph only returns what the signed-in employee can already open. SharePoint permissions are never bypassed, and a clear *Access denied* message is shown when access is missing. |
| Downloaded-folder mode | If Microsoft 365 sign-in isn't approved yet, employees can download the folder from OneDrive and pick it with **Browse folder** or **Select photos**. Photos are read on their device and never uploaded. |
| Folder scanning | Resolves the configured folder link, then walks the root folder and **every nested sub-folder**, following each `@odata.nextLink` page. It retries throttled requests (429/503) using `Retry-After`. Folder paths and file names are kept as they are, and nothing is modified or deleted. |
| Formats | JPG, JPEG, PNG, WEBP, HEIC/HEIF. HEIC photos are analysed using SharePoint's own JPEG previews. |
| Efficiency | Uses SharePoint thumbnails (up to 1600 px) for the gallery and for face detection. Originals are downloaded only when the employee downloads them. |
| Group photos | **Group-photo mode** looks at each photo whole and then in overlapping close-up tiles (2×2, or 3×3 for very large photos) at full detector resolution, then merges duplicates. In testing it found 15% more faces in a crowded image (faces about 30–40 px) and gave a closer match score. |
| Learning from feedback | Up to 3 reference photos (different angles). **✓ Me / ✕ Not me** on any result re-ranks instantly: confirmed faces become extra references, and rejected look-alikes are filtered out (the same idea as digiKam / Immich people tagging). |
| Results views | **Grid** or **List** (List adds the matched face crop, folder, match score and face count per photo). |
| Face matching | Runs **on the employee's device** (face-api / TensorFlow.js; models are served by the app itself). It finds every face in group photos, compares each one to the reference face, and sorts results into *Strong*, *Likely* and *Needs review*, with a similarity indicator and adjustable sensitivity. |
| Privacy | No face data is uploaded or stored. The reference face is kept only in memory and is cleared on sign-out, on tab close, or with **Clear my face data**. The employee must tick a consent box before searching. |
| Results | Professional gallery with thumbnail, file name, original folder location, similarity badge and checkbox. Also: preview with face boxes, single download, Select all, Deselect all, and **Download selected as ZIP** (original files, original folder structure). |
| Devices | Responsive layout. Works with Windows webcams, Android camera and iPhone camera (live camera, or the phone's native camera as a fallback). |

## Architecture

```
Employee browser (static SPA – React + Vite)
 ├─ MSAL.js ──────────────► login.microsoftonline.com   (sign-in, delegated tokens)
 ├─ Microsoft Graph ──────► graph.microsoft.com          (resolve folder, list children, thumbnails, download links)
 ├─ SharePoint CDN ───────► *.sharepoint.com / *.svc.ms  (thumbnail + original bytes, pre-authenticated, short-lived)
 └─ face-api (TF.js) ─────  runs locally; models in /models
```

There is no backend and no database, so there is nothing to patch and no place where photos or biometric data are stored. The app is a set of static files and can be hosted on GitHub Pages, Azure Static Web Apps, or the included Docker/nginx image.

## Quick start (developers)

```bash
npm install            # also copies face models into public/models
cp .env.example .env.local   # fill in tenant ID, client ID and folder link
npm run dev            # http://localhost:5173
npm test               # unit tests (URL parsing, recursion, pagination, throttling, matching, ZIP paths)
npm run build          # production build in dist/
```

**Demo without Microsoft 365:** run `npm run dev` and open `http://localhost:5173/?mock=1`. It loads a mock Graph with nested folders, paginated responses and sample group photos, so you can try the full flow. Mock mode exists only in development builds.

## Configuration

| Variable (build time) | Docker / runtime `config.json` | Required | Description |
|---|---|---|---|
| `VITE_ENTRA_TENANT_ID` | `ENTRA_TENANT_ID` | ✅ | Directory (tenant) ID |
| `VITE_ENTRA_CLIENT_ID` | `ENTRA_CLIENT_ID` | ✅ | Application (client) ID of the SPA registration |
| `VITE_SHAREPOINT_FOLDER_URL` | `SHAREPOINT_FOLDER_URL` | ✅ | Link to the root photo folder (sharing link, OneDrive "shared" view, `AllItems.aspx?id=` view, or direct folder URL) |
| `VITE_REDIRECT_URI` | `REDIRECT_URI` | – | Defaults to the app's own URL |
| `VITE_PHOTO_FOLDER_LINK` | `PHOTO_FOLDER_LINK` | – | Public folder link shown as **Open the photo folder** for the downloaded-folder option |
| `VITE_APP_NAME` | `APP_NAME` | – | Display name |
| `VITE_BASE_PATH` | – | – | Sub-path when hosted at e.g. `/ai-photo-finder/` |

Runtime `config.json` (written by the Docker entrypoint, or placed next to `index.html` by an admin) overrides build-time values. **Never commit real values.** `.env*` and `public/config.json` are git-ignored.

## Documentation

- [Microsoft 365 / Entra ID setup (administrators)](docs/ADMIN_SETUP.md)
- [Deployment: GitHub Pages, Docker, Azure Static Web Apps](docs/DEPLOYMENT.md)
- [Employee user guide](docs/EMPLOYEE_GUIDE.md)
- [Privacy & security notes](docs/PRIVACY.md)

## Project layout

```
src/
  lib/config.ts         runtime/build-time configuration
  lib/auth.ts           MSAL sign-in, least-privilege scopes, silent token renewal
  lib/sharepointUrl.ts  turns any SharePoint folder link into Graph lookups
  lib/graph.ts          Graph client (retry/throttling), folder resolution, recursive crawl
  lib/face.ts           on-device face detection + descriptors
  lib/matching.ts       distance → match band / similarity indicator (pure, tested)
  lib/search.ts         batch pipeline (prefetch images, analyse sequentially)
  lib/download.ts       original-quality single download + ZIP with folder structure
  components/CameraModal.tsx   webcam / phone camera capture
  App.tsx               dashboard UI
  dev/mock.ts           development-only Graph mock
tests/                  vitest unit tests
docker/                 nginx config + entrypoint (runtime config)
.github/workflows/      CI + GitHub Pages deployment
```

## Limitations

- Similarity scores are **indicators, not identity verification**. Always review results before downloading.
- Matching accuracy drops for very small, blurred, side-on or masked faces. Use *Relaxed* sensitivity and check the *Needs review* tab.
- Very large folders (tens of thousands of photos) take time because each photo is analysed on the device. Keep the tab open. Desktop browsers with a GPU are fastest.

## License

MIT
