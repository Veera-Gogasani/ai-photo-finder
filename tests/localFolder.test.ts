import { describe, it, expect } from 'vitest';
import { photosFromFiles, countFolders } from '../src/lib/localFolder';

const f = (path: string, type = 'image/jpeg') => {
  const file = new File(['x'], path.split('/').pop()!, { type });
  Object.defineProperty(file, 'webkitRelativePath', { value: path });
  return file;
};

describe('photosFromFiles', () => {
  it('keeps folder paths from a downloaded folder and skips non-photos', () => {
    const photos = photosFromFiles([
      f('VYBE 2026/Day 1/Stage/a.jpg'),
      f('VYBE 2026/b.PNG', 'image/png'),
      f('VYBE 2026/Day 2/c.heic', ''),
      f('VYBE 2026/agenda.pdf', 'application/pdf'),
      f('VYBE 2026/clip.mp4', 'video/mp4'),
    ]);
    expect(photos.map((p) => `${p.folderPath}|${p.name}`).sort()).toEqual([
      'VYBE 2026/Day 1/Stage|a.jpg',
      'VYBE 2026/Day 2|c.heic',
      'VYBE 2026|b.PNG',
    ].sort());
    expect(photos.every((p) => p.file)).toBe(true);
    expect(countFolders(photos)).toBe(3);
  });
  it('handles individually selected photos', () => {
    const p = photosFromFiles([new File(['x'], 'me.jpg', { type: 'image/jpeg' })]);
    expect(p[0].folderPath).toBe('Selected photos');
  });
});
