/**
 * DEVELOPMENT-ONLY mock of Microsoft Graph, used with `npm run dev` + `?mock=1`.
 * It exercises the real resolver, recursive crawler, pagination and face pipeline against
 * sample group photos shipped with face-api. It is never included in production builds.
 */
import { GraphClient } from '../lib/graph';
import type { AppConfig } from '../lib/config';
import s1 from '../../node_modules/@vladmandic/face-api/demo/sample1.jpg?url';
import s2 from '../../node_modules/@vladmandic/face-api/demo/sample2.jpg?url';
import s3 from '../../node_modules/@vladmandic/face-api/demo/sample3.jpg?url';
import s4 from '../../node_modules/@vladmandic/face-api/demo/sample4.jpg?url';
import s5 from '../../node_modules/@vladmandic/face-api/demo/sample5.jpg?url';
import s6 from '../../node_modules/@vladmandic/face-api/demo/sample6.jpg?url';

export const mockConfig: AppConfig = {
  tenantId: 'mock',
  clientId: 'mock',
  sharePointFolderUrl: 'https://contoso-my.sharepoint.com/shared?listurl=https%3A%2F%2Fcontoso-my.sharepoint.com%2Fpersonal%2Fowner_contoso_com%2FDocuments&id=%2Fpersonal%2Fowner_contoso_com%2FDocuments%2FVYBE%202026',
  redirectUri: window.location.origin,
  appName: 'AI Photo Finder (demo data)',
  photoFolderLink: 'https://example.com/photos',
  photoApiUrl: '',
};
export const mockAccount = { name: 'Demo Employee', username: 'demo@contoso.com', homeAccountId: 'x', environment: 'x', tenantId: 'x', localAccountId: 'x' };

const abs = (u: string) => new URL(u, window.location.origin).href;
type Node = { id: string; name: string; children?: Node[]; url?: string };
const tree: Node = {
  id: 'root', name: 'VYBE 2026', children: [
    { id: 'p1', name: 'IMG_0001.jpg', url: s1 },
    { id: 'f1', name: 'Day 1', children: [
      { id: 'p2', name: 'DSC_1020.jpg', url: s2 },
      { id: 'p3', name: 'DSC_1044.jpg', url: s3 },
      { id: 'f1a', name: 'Stage', children: [{ id: 'p4', name: 'Stage_Group.jpg', url: s4 }] },
    ] },
    { id: 'f2', name: 'Day 2', children: [
      { id: 'p5', name: 'Team_Photo.JPG', url: s5 },
      { id: 'p6', name: 'Awards.jpeg', url: s6 },
      { id: 'd1', name: 'Agenda.pdf' },
    ] },
  ],
};
const index = new Map<string, Node>();
(function walk(n: Node) { index.set(n.id, n); n.children?.forEach(walk); })(tree);

function asItem(n: Node) {
  const base = { id: n.id, name: n.name, parentReference: { driveId: 'drive1' }, webUrl: '#' };
  if (n.children) return { ...base, folder: { childCount: n.children.length } };
  if (!n.url) return { ...base, file: { mimeType: 'application/pdf' }, size: 1000 };
  const t = { url: abs(n.url) };
  return { ...base, file: { mimeType: 'image/jpeg' }, size: 500_000, thumbnails: [{ medium: t, large: t, c1600x1600: t }], '@microsoft.graph.downloadUrl': abs(n.url) };
}

const json = (body: unknown, status = 200) => new Response(JSON.stringify(body), { status, headers: { 'Content-Type': 'application/json' } });
const PAGE = 2; // tiny page size to exercise @odata.nextLink

const mockFetch: typeof fetch = async (input) => {
  await new Promise((r) => setTimeout(r, 120));
  const u = new URL(String(input));
  const p = decodeURIComponent(u.pathname.replace('/v1.0', ''));
  if (p.startsWith('/shares/')) return json(asItem(tree));
  let m = p.match(/^\/drives\/drive1\/items\/([^/]+)\/children$/);
  if (m) {
    const n = index.get(m[1]);
    if (!n?.children) return json({ error: { code: 'itemNotFound' } }, 404);
    const skip = Number(u.searchParams.get('skip') ?? 0);
    const slice = n.children.slice(skip, skip + PAGE).map(asItem);
    const more = skip + PAGE < n.children.length;
    const next = new URL(u.href);
    next.searchParams.set('skip', String(skip + PAGE));
    return json({ value: slice, ...(more ? { '@odata.nextLink': next.href } : {}) });
  }
  m = p.match(/^\/drives\/drive1\/items\/([^/]+)\/thumbnails$/);
  if (m) return json({ value: (asItem(index.get(m[1])!) as any).thumbnails });
  m = p.match(/^\/drives\/drive1\/items\/([^/]+)$/);
  if (m) return json(asItem(index.get(m[1])!));
  return json({ error: { code: 'notSupported' } }, 400);
};

export function mockClient() {
  return new GraphClient(async () => 'mock-token', mockFetch);
}
