import JSZip from 'jszip';
import { GraphClient, getDownloadUrl, type PhotoItem } from './graph';

/**
 * Downloads use the employee's own delegated token, so SharePoint enforces their permissions
 * for every file. Originals are fetched byte-for-byte (no re-encoding) to keep full quality.
 */

function saveBlob(blob: Blob, filename: string) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 30_000);
}

export async function fetchOriginal(client: GraphClient | null, p: PhotoItem, signal?: AbortSignal): Promise<Blob> {
  if (p.file) return p.file; // already on this device — exact original bytes
  if (p.apiBase) {
    const res = await fetch(`${p.apiBase}/api/file/${encodeURIComponent(p.id)}`, { signal });
    if (!res.ok) throw new Error(`Could not download ${p.name} (${res.status})`);
    return res.blob();
  }
  if (!client) throw new Error('Not connected to SharePoint');
  const url = await getDownloadUrl(client, p);
  const res = await fetch(url, { signal });
  if (!res.ok) throw new Error(`Could not download ${p.name} (${res.status})`);
  return res.blob();
}

export async function downloadOne(client: GraphClient | null, p: PhotoItem): Promise<void> {
  saveBlob(await fetchOriginal(client, p), p.name);
}

/** Unique, safe path inside the ZIP that keeps the original folder structure. */
export function zipPathFor(p: PhotoItem, used: Set<string>): string {
  const clean = (s: string) => s.replace(/[\\:*?"<>|]/g, '_');
  const base = `${p.folderPath.split('/').map(clean).join('/')}/${clean(p.name)}`;
  let path = base;
  let n = 1;
  while (used.has(path.toLowerCase())) {
    const dot = base.lastIndexOf('.');
    path = dot > base.lastIndexOf('/') ? `${base.slice(0, dot)} (${++n})${base.slice(dot)}` : `${base} (${++n})`;
  }
  used.add(path.toLowerCase());
  return path;
}

export async function downloadZip(
  client: GraphClient | null,
  photos: PhotoItem[],
  onProgress: (done: number, total: number) => void,
  signal?: AbortSignal,
  zipName = 'My-VYBE-2026-Photos.zip',
): Promise<{ failed: string[] }> {
  const zip = new JSZip();
  const used = new Set<string>();
  const failed: string[] = [];
  let done = 0;
  const queue = [...photos];
  const worker = async () => {
    while (queue.length) {
      if (signal?.aborted) throw new DOMException('Cancelled', 'AbortError');
      const p = queue.shift()!;
      try {
        const blob = await fetchOriginal(client, p, signal);
        zip.file(zipPathFor(p, used), blob, { binary: true });
      } catch (e) {
        if ((e as Error).name === 'AbortError') throw e;
        failed.push(p.name);
      }
      onProgress(++done, photos.length);
    }
  };
  await Promise.all(Array.from({ length: Math.min(4, photos.length) }, worker));
  // Photos are already compressed: STORE keeps originals intact and zips fast.
  const blob = await zip.generateAsync({ type: 'blob', compression: 'STORE' });
  saveBlob(blob, zipName);
  return { failed };
}
