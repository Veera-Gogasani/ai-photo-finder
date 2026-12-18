import { GraphClient, refreshThumb, getDownloadUrl, type PhotoItem } from './graph';
import { analysePhoto, blobToCanvas, type FaceObs } from './face';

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
  faces: FaceObs[];
  error?: string;
  refined?: boolean; // true once a group photo had its close-up pass
}

async function fetchBlob(url: string, signal?: AbortSignal): Promise<Blob> {
  const res = await fetch(url, { signal });
  if (!res.ok) throw new Error(String(res.status));
  return res.blob();
}

type Quality = 'quick' | 'detail';

/**
 * Gets an image for face detection, cheapest first. `quick` uses ~800 px previews (fast to
 * download and decode); `detail` uses up to 1600 px previews or the original for close-ups.
 */
async function imageForAnalysis(client: GraphClient | null, p: PhotoItem, q: Quality, signal?: AbortSignal): Promise<Blob> {
  if (p.file) {
    if (/\.(heic|heif)$/i.test(p.name) && !(await canDecode(p.file))) {
      throw new Error('This browser cannot open HEIC photos. Use Safari, or convert them to JPG.');
    }
    return p.file;
  }
  if (p.apiBase) {
    const id = encodeURIComponent(p.id);
    const sizes = q === 'quick' ? ['large', 'c1600x1600'] : ['c1600x1600', 'large'];
    for (const s of sizes) {
      try { return await fetchBlob(`${p.apiBase}/api/thumb/${id}?size=${s}`, signal); } catch (e) { if ((e as Error).name === 'AbortError') throw e; }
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

/** A photo deserves a close-up pass when it has small faces, is a crowd, or showed no face. */
export function needsCloseUp(faces: FaceObs[], minRelFace = 0.06): boolean {
  if (faces.length === 0 || faces.length >= 6) return true; // nothing found, or a crowd
  return faces.some((f) => Math.max(f.box.width, f.box.height) < minRelFace);
}

async function pipeline(
  items: PhotoItem[],
  load: (p: PhotoItem) => Promise<Blob>,
  work: (p: PhotoItem, blob: Blob) => Promise<void>,
  onError: (p: PhotoItem, e: Error) => void,
  prefetch: number,
  signal?: AbortSignal,
) {
  const pending = new Map<number, Promise<Blob>>();
  let next = 0;
  const fill = () => {
    while (next < items.length && pending.size < prefetch) {
      const i = next++;
      const pr = load(items[i]);
      pr.catch(() => {});
      pending.set(i, pr);
    }
  };
  for (let i = 0; i < items.length; i++) {
    if (signal?.aborted) throw new DOMException('Search cancelled', 'AbortError');
    fill();
    const pr = pending.get(i)!;
    pending.delete(i);
    try {
      await work(items[i], await pr);
    } catch (e) {
      if ((e as Error).name === 'AbortError') throw e;
      onError(items[i], e as Error);
    }
  }
}

export interface SearchOptions {
  thorough?: boolean; // run the group-photo close-up pass
  onPhase?: (phase: 'quick' | 'refine', total: number) => void;
}

/**
 * Two-phase search, built for folders with thousands of photos:
 *   1. Quick scan of every photo at ~1024 px (one detector pass, previews downloaded 8 ahead).
 *      Results appear while it runs.
 *   2. Close-up pass only for photos that need it — group shots, small faces, or no face found —
 *      at up to 2400 px with overlapping tiles. Everything else is already done.
 */
export async function runFaceSearch(
  client: GraphClient | null,
  photos: PhotoItem[],
  onResult: (r: PhotoResult, phase: 'quick' | 'refine') => void,
  signal?: AbortSignal,
  opts: SearchOptions = {},
): Promise<void> {
  const { thorough = true, onPhase } = opts;
  const needDetail: PhotoItem[] = [];
  onPhase?.('quick', photos.length);
  await pipeline(
    photos,
    (p) => imageForAnalysis(client, p, 'quick', signal),
    async (p, blob) => {
      const canvas = await blobToCanvas(blob, 1024);
      const faces = await analysePhoto(canvas, false);
      canvas.width = canvas.height = 0;
      onResult({ photo: p, faces }, 'quick');
      if (thorough && needsCloseUp(faces)) needDetail.push(p);
    },
    (p, e) => onResult({ photo: p, faces: [], error: e.message }, 'quick'),
    8,
    signal,
  );
  if (!thorough || !needDetail.length) return;
  onPhase?.('refine', needDetail.length);
  await pipeline(
    needDetail,
    (p) => imageForAnalysis(client, p, 'detail', signal),
    async (p, blob) => {
      const canvas = await blobToCanvas(blob, 2400);
      const faces = await analysePhoto(canvas, true);
      canvas.width = canvas.height = 0;
      onResult({ photo: p, faces, refined: true }, 'refine');
    },
    () => { /* keep the quick-scan result */ },
    4,
    signal,
  );
}
