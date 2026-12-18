# Microsoft 365 / Entra ID setup (administrators)

Doing this once takes about 15 minutes and needs a **Microsoft Entra ID administrator** (Global Administrator, Cloud Application Administrator, or Application Administrator). Admin consent (step 3) needs Global Administrator or Privileged Role Administrator.

## 1. Register the application

1. Go to <https://entra.microsoft.com> → **Identity → Applications → App registrations → New registration**.
2. **Name:** `AI Photo Finder`
3. **Supported account types:** *Accounts in this organizational directory only (single tenant)*.
4. **Redirect URI:** platform **Single-page application (SPA)**, then enter the live app URL, for example:
   - GitHub Pages: `https://<github-user>.github.io/ai-photo-finder/` (keep the trailing slash)
   - Local development (optional): `http://localhost:5173/`
5. Click **Register**. From the *Overview* page, copy:
   - **Application (client) ID** → `ENTRA_CLIENT_ID`
   - **Directory (tenant) ID** → `ENTRA_TENANT_ID`

> Do **not** create a client secret or certificate. The app is a single-page app that uses PKCE, so a secret would be unnecessary and unsafe.

## 2. Add API permissions (delegated, read-only)

**API permissions → Add a permission → Microsoft Graph → Delegated permissions**:

| Permission | Why |
|---|---|
| `User.Read` | Sign the employee in and show their name |
| `Files.Read.All` | Read photos the employee can already access, including folders shared with them |
| `Sites.Read.All` | Resolve the SharePoint/OneDrive site address of the folder |

These are delegated permissions, so the app can only ever read what the signed-in employee is personally allowed to read. No application (app-only) permissions are used.

## 3. Grant admin consent

Click **Grant admin consent for <organisation>**. Employees then won't see a consent prompt. If your tenant blocks user consent, this step is required.

## 4. (Recommended) Limit who can use it

**Enterprise applications → AI Photo Finder → Properties → Assignment required? = Yes**, then **Users and groups → Add** the employee group (for example *All Employees*).

## 5. Share the photo folder correctly

Employees can only search photos they are allowed to view, and the app never bypasses SharePoint permissions.

1. In OneDrive/SharePoint, open the **VYBE 2026** folder → **Share** → **Copy link** → *Settings* → **People in <organisation> with the link** → **Can view** → copy the link.
2. Use this link as `SHAREPOINT_FOLDER_URL`. A link of the form `https://<tenant>-my.sharepoint.com/:f:/g/personal/...` is the most reliable. The app also accepts the browser's address-bar URL of the folder (`.../shared?listurl=...&id=...` or `.../AllItems.aspx?id=...`), but that address only works for people the folder is already shared with.
3. Store the link as a **deployment secret** (see [DEPLOYMENT.md](DEPLOYMENT.md)). Never put it in source code.

> **Recommendation:** move event photo libraries out of a personal OneDrive into a SharePoint team or communication site (for example *Events → VYBE 2026*). Personal OneDrives are tied to one person's account and may be locked or deleted when that person leaves.

## 6. Privacy and consent

Face matching is biometric processing, even though it happens only on the employee's own device and nothing is stored. Before launch:

- Ask HR/Legal to approve an employee notice. The consent text in the app is a starting point. Make sure it fits your obligations under India's Digital Personal Data Protection Act 2023, and GDPR/US state biometric laws for overseas staff.
- Tell employees that matching is optional and that photos stay in SharePoint with existing permissions.

## What the app shows when something is missing

| Situation | Message in the app |
|---|---|
| Tenant ID, client ID or folder link not configured | **Administrator setup required**, with the exact missing items listed |
| Redirect URI not registered | Microsoft sign-in error `AADSTS50011` – add the exact app URL as an SPA redirect URI |
| Consent not granted and user consent blocked | Microsoft sign-in error `AADSTS65001` / *Need admin approval* – do step 3 |
| Employee lacks access to the folder | **Access denied** – share the folder with them (step 5) |
| App assigned to a group the employee is not in | Microsoft sign-in error `AADSTS50105` – add them to the group (step 4) |

## Checklist

- [ ] SPA app registration created (single tenant), with no client secret
- [ ] Redirect URI = exact live URL (with trailing slash)
- [ ] Delegated `User.Read`, `Files.Read.All`, `Sites.Read.All` + admin consent
- [ ] (Optional) Assignment required + employee group assigned
- [ ] Folder shared with employees (view only); organisation link copied
- [ ] `ENTRA_TENANT_ID`, `ENTRA_CLIENT_ID`, `SHAREPOINT_FOLDER_URL` stored as deployment secrets
- [ ] HR/Legal approved the employee notice
