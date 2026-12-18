# Deployment

AI Photo Finder is a static web app (HTML/JS/CSS + face models). Choose one option.

## Option A — GitHub Pages (free; workflow included)

1. Push the repository to GitHub (`main` branch).
2. **Settings → Pages → Build and deployment → Source: GitHub Actions.**
3. **Settings → Secrets and variables → Actions → New repository secret**, and add:
   - `ENTRA_TENANT_ID`
   - `ENTRA_CLIENT_ID`
   - `SHAREPOINT_FOLDER_URL`
   - (optional, under the **Variables** tab) `REDIRECT_URI`
4. **Actions → Deploy to GitHub Pages → Run workflow** (it also runs on every push to `main`).
5. The site is published at `https://<github-user>.github.io/ai-photo-finder/`. Add this exact URL as the SPA redirect URI in Entra ID ([ADMIN_SETUP.md](ADMIN_SETUP.md)).

Settings are injected at build time from secrets and never stored in the repository. Note that a static site sends its configuration to the browser, so the published JavaScript contains the folder link. With an *organisation-only* sharing link this exposes nothing: only signed-in members of your organisation who have access can open it. If your policy requires that the link is not visible at all, use Option C with Entra-protected hosting.

## Option B — Docker (any container host)

```bash
docker build -t ai-photo-finder .
docker run -d -p 8080:8080 \
  -e ENTRA_TENANT_ID=<tenant-id> \
  -e ENTRA_CLIENT_ID=<client-id> \
  -e SHAREPOINT_FOLDER_URL='<folder-link>' \
  -e REDIRECT_URI=https://photos.example.com/ \
  ai-photo-finder
```

The container writes `config.json` from these variables at start-up, so the same image works in every environment. It runs nginx as a non-root user, with security headers and a Content-Security-Policy that allows only Microsoft sign-in, Graph and SharePoint hosts. Put it behind HTTPS, because camera access requires HTTPS.

## Option C — Azure Static Web Apps (company hosting, optional sign-in wall)

1. Create a Static Web App from this GitHub repository. Use app location `/`, output location `dist`, and build command `npm run build`.
2. Add the app settings as build environment variables (`VITE_ENTRA_TENANT_ID`, `VITE_ENTRA_CLIENT_ID`, `VITE_SHAREPOINT_FOLDER_URL`), or upload a `config.json` at deploy time.
3. Optional: on the Standard plan, restrict the whole site to your Entra tenant so non-employees cannot even load the page.

## After deployment — test plan

| # | Test | Expected |
|---|---|---|
| 1 | Open the URL → **Connect to Company SharePoint** | Redirects to login.microsoftonline.com, then returns signed in |
| 2 | SharePoint connection | "Connected to VYBE 2026" |
| 3 | Recursive scan | Photo count equals all images in the root folder and every sub-folder |
| 4 | Pagination | A folder with more than 200 photos is fully counted |
| 5 | Face detection | Selfie shows "Face detected"; a photo with no face is rejected with guidance |
| 6 | Group photos | Group shots containing the employee appear in results |
| 7 | Gallery | Thumbnail, file name, folder, similarity badge, checkbox |
| 8 | Single download | Original file, same size as in SharePoint |
| 9 | ZIP | Contains originals in their folder structure |
| 10 | Mobile | Take a Selfie works on Android Chrome and iPhone Safari |
| 11 | No access | A user without folder access sees **Access denied** |
