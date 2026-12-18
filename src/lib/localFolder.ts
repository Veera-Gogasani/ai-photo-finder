import { isSupportedImage, type PhotoItem } from './graph';

/**
 * Builds the photo list from files the employee picked on their own device
 * (for example the VYBE 2026 folder downloaded from OneDrive and unzipped).
 * Files are read locally only; nothing is uploaded anywhere.
 */
export function photosFromFiles(files: FileList | File[]): PhotoItem[] {
  const out: PhotoItem[] = [];
  let n = 0;
  for (const f of Array.from(files)) {
    if (!isSupportedImage(f.name, f.type)) continue;
    const rel = (f as File & { webkitRelativePath?: string }).webkitRelativePath || f.name;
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
