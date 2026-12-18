import { describe, it, expect, vi } from 'vitest';
import { GraphClient, crawlPhotos, resolveFolder, isSupportedImage, GraphError } from '../src/lib/graph';

type Node = { id: string; name: string; children?: Node[]; mime?: string };
const tree: Node = {
  id: 'root', name: 'VYBE 2026', children: [
    { id: 'a', name: 'a.JPG', mime: 'image/jpeg' },
    { id: 'b', name: 'b.heic', mime: 'image/heic' },
    { id: 'doc', name: 'agenda.pdf', mime: 'application/pdf' },
    { id: 'f1', name: 'Day 1', children: [
      ...Array.from({ length: 7 }, (_, i) => ({ id: `d1-${i}`, name: `IMG_${i}.jpeg`, mime: 'image/jpeg' })),
      { id: 'f1a', name: 'Stage', children: [{ id: 's1', name: 'stage.webp', mime: 'image/webp' }, { id: 's2', name: 'clip.mp4', mime: 'video/mp4' }] },
    ] },
    { id: 'f2', name: 'Day 2', children: [{ id: 'p', name: 'team.png', mime: 'image/png' }, { id: 'empty', name: 'Empty', children: [] }] },
  ],
};
const idx = new Map<string, Node>();
(function w(n: Node) { idx.set(n.id, n); n.children?.forEach(w); })(tree);

function makeFetch(opts: { pageSize?: number; throttleOnce?: boolean } = {}) {
  const pageSize = opts.pageSize ?? 3;
  let throttled = false;
  const calls: string[] = [];
  const f = vi.fn(async (input: any) => {
    const u = new URL(String(input));
    calls.push(u.pathname + u.search);
    if (opts.throttleOnce && !throttled) {
      throttled = true;
      return new Response('{}', { status: 429, headers: { 'Retry-After': '0' } });
    }
    const m = u.pathname.match(/items\/([^/]+)\/children$/);
    if (m) {
      const n = idx.get(m[1])!;
      const skip = Number(u.searchParams.get('skip') ?? 0);
      const value = n.children!.slice(skip, skip + pageSize).map((c) => ({
        id: c.id, name: c.name, parentReference: { driveId: 'D' },
        ...(c.children ? { folder: { childCount: c.children.length } } : { file: { mimeType: c.mime }, size: 10 }),
        thumbnails: [{ medium: { url: 'm' }, large: { url: 'l' } }],
      }));
      const next = new URL(u.href); next.searchParams.set('skip', String(skip + pageSize));
      return Response.json({ value, ...(skip + pageSize < n.children!.length ? { '@odata.nextLink': next.href } : {}) });
    }
    return Response.json({ error: { code: 'x' } }, { status: 404 });
  });
  return { f, calls };
}

describe('isSupportedImage', () => {
  it('accepts JPG/JPEG/PNG/WEBP/HEIC regardless of case', () => {
    for (const n of ['a.jpg', 'b.JPEG', 'c.png', 'd.webp', 'e.HEIC', 'f.heif']) expect(isSupportedImage(n)).toBe(true);
    expect(isSupportedImage('x.pdf')).toBe(false);
    expect(isSupportedImage('noext', 'image/jpeg')).toBe(true);
  });
});

describe('crawlPhotos', () => {
  it('recurses through every sub-folder and follows every @odata.nextLink', async () => {
    const { f, calls } = makeFetch({ pageSize: 3 });
    const client = new GraphClient(async () => 't', f as any);
    const progress = vi.fn();
    const photos = await crawlPhotos(client, { driveId: 'D', itemId: 'root', name: 'VYBE 2026' }, progress);
    const names = photos.map((p) => p.name).sort();
    expect(names).toEqual(['IMG_0.jpeg', 'IMG_1.jpeg', 'IMG_2.jpeg', 'IMG_3.jpeg', 'IMG_4.jpeg', 'IMG_5.jpeg', 'IMG_6.jpeg', 'a.JPG', 'b.heic', 'stage.webp', 'team.png']);
    expect(photos.find((p) => p.name === 'stage.webp')!.folderPath).toBe('VYBE 2026/Day 1/Stage');
    expect(photos.find((p) => p.name === 'a.JPG')!.folderPath).toBe('VYBE 2026');
    // Day 1 has 8 children at page size 3 => 3 pages
    expect(calls.filter((c) => c.includes('/items/f1/children')).length).toBe(3);
    expect(progress).toHaveBeenCalled();
  });

  it('retries throttled (429) requests', async () => {
    const { f } = makeFetch({ throttleOnce: true });
    const client = new GraphClient(async () => 't', f as any);
    const photos = await crawlPhotos(client, { driveId: 'D', itemId: 'root', name: 'VYBE 2026' }, () => {});
    expect(photos.length).toBe(11);
  });
});

describe('resolveFolder', () => {
  it('reports access denied when every strategy is refused', async () => {
    const f = vi.fn(async () => Response.json({ error: { code: 'accessDenied', message: 'no' } }, { status: 403 }));
    const client = new GraphClient(async () => 't', f as any);
    await expect(resolveFolder(client, 'https://contoso-my.sharepoint.com/:f:/g/personal/x/EAbc')).rejects.toMatchObject({ code: 'accessDenied', status: 403 });
  });
  it('falls back to the next strategy and returns the folder', async () => {
    const f = vi.fn(async (input: any) => {
      const u = String(input);
      if (u.includes('/shares/')) return Response.json({}, { status: 404 });
      if (u.includes('/sites/') && u.includes('/drives?')) return Response.json({ value: [{ id: 'DRV', name: 'Documents' }] });
      if (u.includes('/sites/')) return Response.json({ id: 'SITE' });
      if (u.includes('/drives/DRV/root:')) return Response.json({ id: 'FOLDER', name: 'VYBE 2026', folder: {}, parentReference: {} });
      return Response.json({}, { status: 404 });
    });
    const client = new GraphClient(async () => 't', f as any);
    const r = await resolveFolder(client, 'https://contoso-my.sharepoint.com/shared?listurl=https%3A%2F%2Fcontoso-my.sharepoint.com%2Fpersonal%2Fjane%2FDocuments&id=%2Fpersonal%2Fjane%2FDocuments%2FVYBE%202026');
    expect(r).toEqual({ driveId: 'DRV', itemId: 'FOLDER', name: 'VYBE 2026', webUrl: undefined });
  });
  it('refuses links that point to a file', async () => {
    const f = vi.fn(async () => Response.json({ id: 'F', name: 'x.jpg', file: {}, parentReference: { driveId: 'D' } }));
    const client = new GraphClient(async () => 't', f as any);
    await expect(resolveFolder(client, 'https://contoso-my.sharepoint.com/:i:/g/personal/x/EAbc')).rejects.toBeInstanceOf(GraphError);
  });
});
