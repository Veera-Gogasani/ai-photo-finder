import { buildResolveStrategies, ResolveStrategy } from './sharepointUrl';

export const GRAPH = 'https://graph.microsoft.com/v1.0';

export type TokenGetter = () => Promise<string>;

export class GraphError extends Error {
  constructor(
    message: string,
    public status: number,
    public code?: string,
  ) {
    super(message);
  }
}

export interface FolderRef {
  driveId: string;
  itemId: string;
  name: string;
  webUrl?: string;
}

export interface Thumb {
  url: string;
  width?: number;
  height?: number;
}

export interface PhotoItem {
  id: string;
  driveId: string;
  name: string;
  folderPath: string; // e.g. "VYBE 2026/Day 1/Stage"
  size: number;
  mimeType?: string;
  webUrl?: string;
  thumbSmall?: Thumb; // gallery
  thumbLarge?: Thumb; // face detection
  file?: File; // set when the photo comes from a folder on the employee's device
  apiBase?: string; // set when the photo is served by the photo-folder API (personal OneDrive backend)
}

export const IMAGE_EXTENSIONS = ['jpg', 'jpeg', 'png', 'webp', 'heic', 'heif'];

export function isSupportedImage(name: string, mimeType?: string): boolean {
  const ext = name.split('.').pop()?.toLowerCase() ?? '';
  if (IMAGE_EXTENSIONS.includes(ext)) return true;
  return !!mimeType && /^image\/(jpe?g|png|webp|hei[cf])$/i.test(mimeType);
}

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

/** Thin Graph client: bearer token, JSON, retry on throttling (429/503/504) honouring Retry-After. */
export class GraphClient {
  constructor(
    private getToken: TokenGetter,
    private fetchImpl: typeof fetch = (...a) => fetch(...a),
    private maxRetries = 5,
  ) {}

  async get<T = any>(pathOrUrl: string, signal?: AbortSignal, extraHeaders?: Record<string, string>): Promise<T> {
    const url = pathOrUrl.startsWith('http') ? pathOrUrl : GRAPH + pathOrUrl;
    for (let attempt = 0; ; attempt++) {
      const token = await this.getToken();
      const res = await this.fetchImpl(url, {
        headers: { Authorization: `Bearer ${token}`, Accept: 'application/json', ...extraHeaders },
        signal,
      });
      if (res.ok) return (await res.json()) as T;
      if ([429, 503, 504].includes(res.status) && attempt < this.maxRetries) {
        const ra = Number(res.headers.get('Retry-After'));
        await sleep(Number.isFinite(ra) && ra > 0 ? ra * 1000 : Math.min(30000, 1000 * 2 ** attempt));
        continue;
      }
      let code: string | undefined;
      let msg = `Microsoft Graph request failed (${res.status})`;
      try {
        const body = await res.json();
        code = body?.error?.code;
        if (body?.error?.message) msg = body.error.message;
      } catch {
        /* ignore */
      }
      throw new GraphError(msg, res.status, code);
    }
  }

  /** Follows every @odata.nextLink until the collection is exhausted. */
  async *pages<T = any>(firstUrl: string, signal?: AbortSignal): AsyncGenerator<T[]> {
    let next: string | undefined = firstUrl;
    while (next) {
      const page: { value: T[]; '@odata.nextLink'?: string } = await this.get(next, signal);
      yield page.value ?? [];
      next = page['@odata.nextLink'];
    }
  }
}

function toFolderRef(item: any): FolderRef {
  const driveId = item?.parentReference?.driveId ?? item?.remoteItem?.parentReference?.driveId;
  const itemId = item?.remoteItem?.id ?? item?.id;
  if (!driveId || !itemId) throw new GraphError('Folder reference is incomplete', 500);
  if (!item.folder && !item.remoteItem?.folder) {
    throw new GraphError('The configured link points to a file, not a folder.', 400, 'notAFolder');
  }
  return { driveId, itemId, name: item.name, webUrl: item.webUrl };
}

async function tryStrategy(client: GraphClient, s: ResolveStrategy): Promise<FolderRef> {
  if (s.kind === 'share') {
    // "redeemSharingLink" gives the employee the same access they would get by opening an
    // organisation-wide sharing link in the browser. It never grants more than the link allows.
    const item = await client.get(
      `/shares/${s.shareId}/driveItem?$select=id,name,folder,parentReference,webUrl,remoteItem`,
      undefined,
      { Prefer: 'redeemSharingLink' },
    );
    return toFolderRef(item);
  }
  const site = await client.get(`/sites/${s.hostname}:${s.sitePath}?$select=id`);
  const drives = await client.get<{ value: any[] }>(`/sites/${site.id}/drives?$select=id,name,webUrl`);
  const lib = s.libraryName.toLowerCase();
  const drive =
    drives.value.find((d) => d.name?.toLowerCase() === lib) ??
    drives.value.find((d) => decodeURIComponent(d.webUrl ?? '').toLowerCase().endsWith('/' + lib)) ??
    drives.value[0];
  if (!drive) throw new GraphError('Document library not found', 404);
  const path = s.folderPath ? `/root:/${s.folderPath.split('/').map(encodeURIComponent).join('/')}` : '/root';
  const item = await client.get(`/drives/${drive.id}${path}?$select=id,name,folder,parentReference,webUrl`);
  return toFolderRef({ ...item, parentReference: { ...item.parentReference, driveId: drive.id } });
}

/**
 * Resolves the configured folder link to a drive + item. Tries each strategy in turn; if every
 * attempt is refused with 401/403/404 the employee does not have access (we never bypass that).
 */
export async function resolveFolder(client: GraphClient, folderUrl: string): Promise<FolderRef> {
  const strategies = buildResolveStrategies(folderUrl);
  let lastErr: unknown;
  let sawDenied = false;
  for (const s of strategies) {
    try {
      return await tryStrategy(client, s);
    } catch (e) {
      lastErr = e;
      if (e instanceof GraphError && [401, 403, 404].includes(e.status)) sawDenied = true;
      if (e instanceof GraphError && e.code === 'notAFolder') throw e;
    }
  }
  if (sawDenied) {
    throw new GraphError(
      'Access denied: your Microsoft 365 account does not have permission to open the event photo folder. ' +
        'Please ask the folder owner or IT to share it with you.',
      403,
      'accessDenied',
    );
  }
  throw lastErr instanceof Error ? lastErr : new Error('Could not connect to the SharePoint folder.');
}

export interface CrawlProgress {
  foldersScanned: number;
  foldersQueued: number;
  photosFound: number;
  currentFolder: string;
}

const CHILD_SELECT = 'id,name,size,file,folder,webUrl,parentReference,image,remoteItem';
const MAX_PHOTOS = 10000; // safety limit for very large or looping folder trees
let customThumbSupported = true;

function pickThumbs(it: any): { small?: Thumb; large?: Thumb } {
  const t = it.thumbnails?.[0];
  if (!t) return {};
  const big = t.c1600x1600 ?? t.large ?? t.medium;
  return { small: t.medium ?? t.large ?? t.small, large: big };
}

/**
 * Recursively walks the root folder and every sub-folder (breadth-first, a few folders in
 * parallel), following @odata.nextLink on every page. Originals are NOT downloaded here —
 * only metadata and thumbnail links.
 */
export async function crawlPhotos(
  client: GraphClient,
  root: FolderRef,
  onProgress: (p: CrawlProgress, newPhotos: PhotoItem[]) => void,
  signal?: AbortSignal,
  concurrency = 4,
): Promise<PhotoItem[]> {
  const photos: PhotoItem[] = [];
  const queue: { driveId: string; itemId: string; path: string }[] = [{ driveId: root.driveId, itemId: root.itemId, path: root.name }];
  const visited = new Set<string>();
  let scanned = 0;
  let active = 0;

  const childrenUrl = (driveId: string, itemId: string, custom: boolean) =>
    `/drives/${driveId}/items/${itemId}/children?$top=200&$select=${CHILD_SELECT}` +
    `&$expand=thumbnails(${custom ? '$select=medium,large,c1600x1600' : '$select=medium,large'})`;

  async function scanFolder(f: { driveId: string; itemId: string; path: string }) {
    let url = childrenUrl(f.driveId, f.itemId, customThumbSupported);
    let pages: AsyncGenerator<any[]>;
    try {
      pages = client.pages<any>(url, signal);
      const first = await pages.next();
      await handlePage(first.done ? [] : first.value, f);
      for await (const page of pages) await handlePage(page, f);
    } catch (e) {
      if (customThumbSupported && e instanceof GraphError && e.status === 400) {
        customThumbSupported = false; // tenant rejected custom thumbnail size; retry with defaults
        url = childrenUrl(f.driveId, f.itemId, false);
        for await (const page of client.pages<any>(url, signal)) await handlePage(page, f);
      } else {
        throw e;
      }
    }
    scanned++;
    onProgress({ foldersScanned: scanned, foldersQueued: queue.length + active - 1, photosFound: photos.length, currentFolder: f.path }, []);
  }

  async function handlePage(items: any[], f: { driveId: string; itemId: string; path: string }) {
    const batch: PhotoItem[] = [];
    for (const it of items) {
      const r = it.remoteItem;
      if (it.folder || r?.folder) {
        // Folder shortcuts ("Add shortcut to My files") point into another drive: follow them.
        const driveId = r ? r.parentReference?.driveId ?? f.driveId : f.driveId;
        const itemId = r ? r.id : it.id;
        const key = `${driveId}:${itemId}`;
        if (!visited.has(key)) {
          visited.add(key);
          queue.push({ driveId, itemId, path: `${f.path}/${it.name}` });
        }
      } else if (r?.file && isSupportedImage(it.name, r.file.mimeType) && photos.length + batch.length < MAX_PHOTOS) {
        batch.push({ id: r.id, driveId: r.parentReference?.driveId ?? f.driveId, name: it.name, folderPath: f.path, size: r.size ?? 0, mimeType: r.file.mimeType, webUrl: r.webUrl ?? it.webUrl });
      } else if (it.file && isSupportedImage(it.name, it.file.mimeType) && photos.length + batch.length < MAX_PHOTOS) {
        const th = pickThumbs(it);
        batch.push({
          id: it.id,
          driveId: it.parentReference?.driveId ?? f.driveId,
          name: it.name,
          folderPath: f.path,
          size: it.size ?? 0,
          mimeType: it.file.mimeType,
          webUrl: it.webUrl,
          thumbSmall: th.small,
          thumbLarge: th.large,
        });
      }
    }
    if (batch.length) {
      photos.push(...batch);
      onProgress({ foldersScanned: scanned, foldersQueued: queue.length, photosFound: photos.length, currentFolder: f.path }, batch);
    }
  }

  visited.add(`${root.driveId}:${root.itemId}`);
  await new Promise<void>((resolve, reject) => {
    let failed = false;
    const pump = () => {
      if (failed) return;
      if (signal?.aborted) {
        failed = true;
        return reject(new DOMException('Scan cancelled', 'AbortError'));
      }
      while (active < concurrency && queue.length) {
        const f = queue.shift()!;
        active++;
        scanFolder(f)
          .then(() => {
            active--;
            pump();
          })
          .catch((e) => {
            failed = true;
            reject(e);
          });
      }
      if (active === 0 && queue.length === 0) resolve();
    };
    pump();
  });
  return photos;
}

/** Fresh, short-lived, pre-authenticated download link for the ORIGINAL file (CORS-enabled). */
export async function getDownloadUrl(client: GraphClient, p: PhotoItem): Promise<string> {
  const item = await client.get(`/drives/${p.driveId}/items/${p.id}`);
  const url = item['@microsoft.graph.downloadUrl'];
  if (!url) throw new GraphError('Download link unavailable — you may not have download permission.', 403);
  return url;
}

/** Fresh thumbnail links (thumbnail URLs expire after a while). */
export async function refreshThumb(client: GraphClient, p: PhotoItem): Promise<Thumb | undefined> {
  const sel = customThumbSupported ? 'large,c1600x1600' : 'large';
  const res = await client.get<{ value: any[] }>(`/drives/${p.driveId}/items/${p.id}/thumbnails?$select=${sel}`);
  const t = res.value?.[0];
  return t?.c1600x1600 ?? t?.large;
}

export function resetThumbCapability() {
  customThumbSupported = true;
}
