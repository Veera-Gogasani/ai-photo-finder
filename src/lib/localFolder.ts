import { isSupportedImage, type PhotoItem } from './graph';

/**
 * Builds the photo list from files the employee picked on their own device
 * (for example the VYBE 2026 folder downloaded from OneDrive and unzipped).
 * Files are read locally only; nothing is uploaded anywhere.
 */
export function photosFromFiles(files: FileList | File[], relPaths?: Map<File, string>): PhotoItem[] {
  const out: PhotoItem[] = [];
  let n = 0;
  for (const f of Array.from(files)) {
    if (!isSupportedImage(f.name, f.type)) continue;
    const rel = relPaths?.get(f) || (f as File & { webkitRelativePath?: string }).webkitRelativePath || f.name;
    const parts = rel.split('/');
    parts.pop();
    out.push({
      id: `local-${n++}-${rel}`,
      driveId: 'local',
      name: f.name,
      folderPath: parts.join('/') || 'Selected photos',
      size: f.size,
      mimeType: f.type,
      file: f,
    });
  }
  return out.sort((a, b) => (a.folderPath + '/' + a.name).localeCompare(b.folderPath + '/' + b.name));
}

export function countFolders(photos: PhotoItem[]): number {
  return new Set(photos.map((p) => p.folderPath)).size;
}

/**
 * Reads everything dropped on the page — files and whole folders, every sub-folder level —
 * keeping each photo's folder path (e.g. "VYBE 2026/Day 1/Camera A"). Uses the browser's
 * directory-entry API; reads in batches because each readEntries() call returns at most ~100.
 */
export async function filesFromDrop(dt: DataTransfer): Promise<{ files: File[]; relPaths: Map<File, string> }> {
  type Entry = { isFile: boolean; isDirectory: boolean; name: string; fullPath: string;
    file?: (ok: (f: File) => void, err: (e: unknown) => void) => void;
    createReader?: () => { readEntries: (ok: (e: Entry[]) => void, err: (e: unknown) => void) => void } };
  const files: File[] = [];
  const relPaths = new Map<File, string>();
  const roots: Entry[] = [];
  for (const item of Array.from(dt.items)) {
    const e = (item as DataTransferItem & { webkitGetAsEntry?: () => Entry | null }).webkitGetAsEntry?.();
    if (e) roots.push(e);
    else { const f = item.getAsFile(); if (f) files.push(f); }
  }
  const walk = async (e: Entry): Promise<void> => {
    if (files.length >= 10000) return;
    if (e.isFile && e.file) {
      const f = await new Promise<File>((ok, err) => e.file!(ok, err)).catch(() => null);
      if (f) { files.push(f); relPaths.set(f, e.fullPath.replace(/^\//, '')); }
    } else if (e.isDirectory && e.createReader) {
      const reader = e.createReader();
      for (;;) {
        const batch = await new Promise<Entry[]>((ok, err) => reader.readEntries(ok, err)).catch(() => [] as Entry[]);
        if (!batch.length) break;
        for (const c of batch) await walk(c);
      }
    }
  };
  for (const r of roots) await walk(r);
  return { files, relPaths };
}
