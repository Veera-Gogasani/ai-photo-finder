/**
 * Runtime configuration.
 *
 * Values come from (highest priority first):
 *   1. /config.json served next to index.html (written at container start or by an admin;
 *      never committed — see .gitignore)
 *   2. Build-time environment variables (VITE_*), e.g. injected from GitHub Actions secrets
 *
 * Nothing secret lives here: a single-page app uses PKCE and has NO client secret.
 * The SharePoint folder URL is kept out of source control and supplied at deploy time.
 */
export interface AppConfig {
  tenantId: string;
  clientId: string;
  sharePointFolderUrl: string;
  redirectUri: string;
  appName: string;
  /** Optional public link to the photo folder (e.g. OneDrive "Anyone with the link") for the download step. */
  photoFolderLink: string;
  /** Optional photo-folder API (Cloudflare Worker) that lists a OneDrive folder automatically. */
  photoApiUrl: string;
}

let cached: AppConfig | null = null;

function fromEnv(): Partial<AppConfig> {
  const env = import.meta.env;
  return {
    tenantId: env.VITE_ENTRA_TENANT_ID,
    clientId: env.VITE_ENTRA_CLIENT_ID,
    sharePointFolderUrl: env.VITE_SHAREPOINT_FOLDER_URL,
    redirectUri: env.VITE_REDIRECT_URI,
    appName: env.VITE_APP_NAME,
    photoFolderLink: env.VITE_PHOTO_FOLDER_LINK,
    photoApiUrl: env.VITE_PHOTO_API_URL,
  };
}

function clean<T extends object>(o: T): Partial<T> {
  const out: Partial<T> = {};
  for (const [k, v] of Object.entries(o)) {
    if (typeof v === 'string' && v.trim() !== '') (out as Record<string, unknown>)[k] = v.trim();
  }
  return out;
}

export async function loadConfig(): Promise<AppConfig> {
  if (cached) return cached;
  let runtime: Partial<AppConfig> = {};
  try {
    const res = await fetch(`${import.meta.env.BASE_URL}config.json`, { cache: 'no-store' });
    if (res.ok) runtime = await res.json();
  } catch {
    /* no runtime config — fine */
  }
  const merged = { ...clean(fromEnv()), ...clean(runtime) };
  const defaultRedirect = new URL(import.meta.env.BASE_URL, window.location.origin).href;
  cached = {
    tenantId: merged.tenantId ?? '',
    clientId: merged.clientId ?? '',
    sharePointFolderUrl: merged.sharePointFolderUrl ?? '',
    redirectUri: merged.redirectUri ?? defaultRedirect,
    appName: merged.appName ?? 'AI Photo Finder',
    photoFolderLink: merged.photoFolderLink ?? '',
    photoApiUrl: (merged.photoApiUrl ?? '').replace(/\/+$/, ''),
  };
  return cached;
}

/** Lists what an administrator still has to configure, in plain words. */
export function missingConfig(c: AppConfig): string[] {
  const missing: string[] = [];
  if (!c.tenantId) missing.push('Microsoft Entra tenant ID (VITE_ENTRA_TENANT_ID)');
  if (!c.clientId) missing.push('Microsoft Entra application (client) ID (VITE_ENTRA_CLIENT_ID)');
  if (!c.sharePointFolderUrl) missing.push('SharePoint source folder link (VITE_SHAREPOINT_FOLDER_URL)');
  return missing;
}
