/**
 * Instant search engine (optional): a Python server on the organiser's PC that has already indexed
 * every event photo with a stronger face model (AuraFace). When it is online, a selfie search takes
 * about a second; when it is not, the app falls back to scanning in the browser.
 */
export interface EngineHealth {
  ok: boolean;
  model: string;
  indexed: number;
  faces: number;
  indexing: boolean;
  done: number;
  total: number;
  bands: { strong: number; likely: number; review: number };
}

export interface EngineMatch {
  id: string; // photo id (same as the photo API)
  face: string; // face key "photoId#i" — used for Me / Not me
  score: number; // cosine similarity
  band: 'strong' | 'likely' | 'review';
  box: [number, number, number, number]; // relative x, y, w, h
  faces: number;
  group?: boolean; // found through the face group (resembles your other confident matches)
}

async function getJson<T>(url: string, ms = 5000): Promise<T> {
  const ac = new AbortController();
  const t = setTimeout(() => ac.abort(), ms);
  try {
    const r = await fetch(url, { signal: ac.signal, cache: 'no-store' });
    if (!r.ok) throw new Error(String(r.status));
    return (await r.json()) as T;
  } finally {
    clearTimeout(t);
  }
}

/** Finds the engine through the photo API; null when it is offline. */
export async function discoverEngine(photoApi: string): Promise<{ url: string; health: EngineHealth } | null> {
  try {
    const reg = await getJson<{ url: string | null }>(`${photoApi.replace(/\/$/, '')}/api/engine`);
    if (!reg.url) return null;
    const health = await getJson<EngineHealth>(`${reg.url}/api/health`, 6000);
    return health.ok ? { url: reg.url, health } : null;
  } catch {
    return null;
  }
}

export async function engineHealth(url: string): Promise<EngineHealth | null> {
  try { return await getJson<EngineHealth>(`${url}/api/health`, 6000); } catch { return null; }
}

/** Sends the reference photo(s) and Me / Not me answers; returns every photo with a matching face. */
export async function instantMatch(url: string, selfies: Blob[], positives: string[], negatives: string[]): Promise<EngineMatch[]> {
  const form = new FormData();
  selfies.forEach((b, i) => form.append('selfies', b, `ref${i}.jpg`));
  form.append('positives', JSON.stringify(positives));
  form.append('negatives', JSON.stringify(negatives));
  const r = await fetch(`${url}/api/match`, { method: 'POST', body: form });
  if (!r.ok) {
    let msg = `Instant search failed (${r.status})`;
    try { const d = await r.json(); if (d?.detail) msg = d.detail; } catch { /* ignore */ }
    throw new Error(msg);
  }
  return (await r.json()).matches as EngineMatch[];
}

/** Cosine similarity → 0–100 indicator (0.33 ≈ 74%, 0.45 ≈ 82%, 0.7+ ≈ 99%). */
export function cosinePercent(s: number): number {
  if (s <= 0.1) return 0;
  const v = s < 0.33 ? ((s - 0.1) / 0.23) * 74 : s < 0.7 ? 74 + ((s - 0.33) / 0.37) * 25 : 99 + Math.min(0.9, (s - 0.7) * 3);
  return Math.round(Math.max(0, Math.min(99.9, v)));
}
