import type { PhotoItem } from './graph';

export interface ApiIndex {
  folderName: string;
  folders: number;
  scannedAt: string;
  photos: { id: string; name: string; folderPath: string; size: number }[];
}

/** Loads the photo list of the shared OneDrive folder from the photo-folder API. */
export async function loadApiPhotos(apiBase: string, signal?: AbortSignal): Promise<{ index: ApiIndex; photos: PhotoItem[] } | null> {
  const st = await fetch(`${apiBase}/api/status`, { signal }).then((r) => r.json()).catch(() => null);
  if (!st?.connected) return null;
  const res = await fetch(`${apiBase}/api/photos`, { signal, cache: 'no-store' });
  if (!res.ok) return null;
  const index = (await res.json()) as ApiIndex;
  const photos: PhotoItem[] = index.photos.map((p) => ({
    id: p.id,
    driveId: 'api',
    name: p.name,
    folderPath: p.folderPath,
    size: p.size,
    apiBase,
    thumbSmall: { url: `${apiBase}/api/thumb/${encodeURIComponent(p.id)}?size=medium` },
    thumbLarge: { url: `${apiBase}/api/thumb/${encodeURIComponent(p.id)}?size=large` },
  }));
  return { index, photos };
}
