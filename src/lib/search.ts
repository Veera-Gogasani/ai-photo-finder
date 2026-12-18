import { GraphClient, refreshThumb, getDownloadUrl, type PhotoItem } from './graph';
import { analysePhoto, blobToCanvas } from './face';
import type { FaceHit } from './matching';

async function canDecode(blob: Blob): Promise<boolean> {
  try {
    (await createImageBitmap(blob)).close();
    return true;
  } catch {
    return false;
  }
}

export interface PhotoResult {
  photo: PhotoItem;
  hits: FaceHit[];
  error?: string;
}

async function fetchBlob(url: string, signal?: AbortSignal): Promise<Blob> {
  const res = await fetch(url, { signal });
  if (!res.ok) throw new Error(String(res.status));
  return res.blob();
}

/**
 * Gets an image good enough for face detection, cheapest first:
 *   1. large thumbnail already returned by the folder scan (up to 1600 px)
 *   2. a freshly issued thumbnail link (old ones expire)
 *   3. the original file (only for browser-decodable formats; HEIC relies on SharePoint thumbnails)
 */
async function imageForAnalysis(client: GraphClient | null, p: PhotoItem, signal?: AbortSignal): Promise<Blob> {
  if (p.file) {
    if (/\.(heic|heif)$/i.test(p.name) && !(await canDecode(p.file))) {
      throw new Error('This browser cannot open HEIC photos. Use Safari, or convert them to JPG.');
    }
    return p.file;
  }
  if (p.apiBase) {
    const id = encodeURIComponent(p.id);
    for (const u of [`${p.apiBase}/api/thumb/${id}?size=c1600x1600`, `${p.apiBase}/api/thumb/${id}?size=large`]) {
      try { return await fetchBlob(u, signal); } catch (e) { if ((e as Error).name === 'AbortError') throw e; }
    }
    if (/\.(heic|heif)$/i.test(p.name)) throw new Error('No preview available for this HEIC photo');
    return fetchBlob(`${p.apiBase}/api/file/${id}`, signal);
  }
  if (!client) throw new Error('Not connected to SharePoint');
  if (p.thumbLarge?.url) {
    try {
      return await fetchBlob(p.thumbLarge.url, signal);
    } catch (e) {
      if ((e as Error).name === 'AbortError') throw e;
    }
  }
  try {
    const t = await refreshThumb(client, p);
    if (t?.url) {
      p.thumbLarge = t;
      return await fetchBlob(t.url, signal);
    }
  } catch (e) {
    if ((e as Error).name === 'AbortError') throw e;
  }
  const ext = p.name.split('.').pop()?.toLowerCase();
  if (ext === 'heic' || ext === 'heif') throw new Error('No preview available for this HEIC photo');
  if (p.size > 40 * 1024 * 1024) throw new Error('Photo too large to analyse');
  return fetchBlob(await getDownloadUrl(client, p), signal);
}

/**
 * Batch pipeline: downloads up to `prefetch` images ahead while faces are analysed one at a
 * time (the model uses the GPU, so analysing in parallel would not be faster).
 */
export async function runFaceSearch(
  client: GraphClient | null,
  photos: PhotoItem[],
  reference: Float32Array,
  onResult: (r: PhotoResult, index: number) => void,
  signal?: AbortSignal,
  prefetch = 4,
): Promise<void> {
  const pending = new Map<number, Promise<Blob>>();
  let nextToFetch = 0;
  const fill = () => {
    while (nextToFetch < photos.length && pending.size < prefetch) {
      const i = nextToFetch++;
      const pr = imageForAnalysis(client, photos[i], signal);
      pr.catch(() => {}); // handled when awaited
      pending.set(i, pr);
    }
  };
  for (let i = 0; i < photos.length; i++) {
    if (signal?.aborted) throw new DOMException('Search cancelled', 'AbortError');
    fill();
    const pr = pending.get(i)!;
    pending.delete(i);
    try {
      const blob = await pr;
      const canvas = await blobToCanvas(blob);
      const hits = await analysePhoto(canvas, reference);
      canvas.width = canvas.height = 0; // free memory
      onResult({ photo: photos[i], hits }, i);
    } catch (e) {
      if ((e as Error).name === 'AbortError') throw e;
      onResult({ photo: photos[i], hits: [], error: (e as Error).message }, i);
    }
  }
}
