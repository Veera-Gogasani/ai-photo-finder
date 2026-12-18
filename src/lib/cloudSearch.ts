/**
 * Instant search, fully in the cloud + browser (no server, no PC):
 *   - A GitHub Actions job indexes every event photo with YuNet + the compressed AuraFace model and
 *     stores the face codes on Cloudflare (see engine/cloud_index.py).
 *   - Here, in the employee's browser, the SAME two models (served by GitHub Pages, run with
 *     onnxruntime-web) turn the selfie into a face code, which is compared with the index.
 * The models download once (~66 MB) and are kept in the browser cache.
 */
import * as ort from 'onnxruntime-web/wasm';
import type { EngineMatch } from './engine';

const BASE = import.meta.env.BASE_URL;
const MODEL_CACHE = 'apf-models-v1';
const YUNET_URL = `${BASE}engine/face_detection_yunet_2023mar.onnx`;
const AURA_URL = `${BASE}engine/auraface_int8.onnx`;

export const BANDS = { strong: 0.45, likely: 0.33, review: 0.25 };
const EXPAND_FROM = 0.55;
const ARCFACE_TEMPLATE: [number, number][] = [[38.2946, 51.6963], [73.5318, 51.5014], [56.0252, 71.7366], [41.5493, 92.3655], [70.7299, 92.2041]];

export interface CloudIndexMeta { model: string; photos: number; faces: number; total: number; updatedAt?: string }
interface CloudIndex { keys: string[]; pids: string[]; boxes: [number, number, number, number][]; emb: Float32Array; n: number; photos: Record<string, number> }

let sessions: Promise<{ det: ort.InferenceSession; rec: ort.InferenceSession }> | null = null;

/** Downloads a model once and keeps it in the browser's Cache Storage. */
async function cachedModel(url: string, onBytes?: (done: number, total: number) => void): Promise<Uint8Array> {
  let cache: Cache | null = null;
  try { cache = await caches.open(MODEL_CACHE); } catch { /* private mode: no cache */ }
  const hit = cache && (await cache.match(url));
  if (hit) return new Uint8Array(await hit.arrayBuffer());
  const res = await fetch(url);
  if (!res.ok || !res.body) throw new Error('Could not download the face model');
  const total = Number(res.headers.get('content-length')) || 0;
  const reader = res.body.getReader();
  const parts: Uint8Array[] = [];
  let done = 0;
  for (;;) {
    const { value, done: end } = await reader.read();
    if (end) break;
    parts.push(value);
    done += value.length;
    onBytes?.(done, total);
  }
  const buf = new Uint8Array(done);
  let o = 0;
  for (const p of parts) { buf.set(p, o); o += p.length; }
  try { await cache?.put(url, new Response(buf, { headers: { 'Content-Type': 'application/octet-stream' } })); } catch { /* quota: fine */ }
  return buf;
}

export function loadCloudModels(onProgress?: (msg: string) => void) {
  if (!sessions) {
    sessions = (async () => {
      // The WebAssembly runtime is bundled with the app by Vite (no third-party CDN).
      ort.env.wasm.numThreads = typeof crossOriginIsolated !== 'undefined' && crossOriginIsolated ? Math.min(4, navigator.hardwareConcurrency || 2) : 1;
      const opts: ort.InferenceSession.SessionOptions = { executionProviders: ['wasm'], graphOptimizationLevel: 'all' };
      const det = await ort.InferenceSession.create(await cachedModel(YUNET_URL), opts);
      const aura = await cachedModel(AURA_URL, (d, t) => onProgress?.(`Downloading the face model (one time): ${Math.round(d / 1e6)} of ${Math.round((t || 66e6) / 1e6)} MB`));
      onProgress?.('Preparing the face model…');
      const rec = await ort.InferenceSession.create(aura, opts);
      return { det, rec };
    })().catch((e) => { sessions = null; throw e; });
    // Never leave the employee waiting forever on a blocked download or runtime.
    const guard = new Promise<never>((_, rej) => setTimeout(() => rej(new Error('Loading the face model took too long. Check the connection and try again.')), 180000));
    sessions = Promise.race([sessions, guard]).catch((e) => { sessions = null; throw e; }) as typeof sessions;
  }
  return sessions;
}

// ---------- face detection (YuNet, same decoding as OpenCV's FaceDetectorYN) ----------
interface Det { x: number; y: number; w: number; h: number; score: number; lm: [number, number][] }

async function detect(det: ort.InferenceSession, img: HTMLCanvasElement, threshold = 0.6): Promise<Det[]> {
  const S = 640;
  const scale = S / Math.max(img.width, img.height);
  const c = document.createElement('canvas');
  c.width = c.height = S;
  const ctx = c.getContext('2d', { willReadFrequently: true })!;
  ctx.fillStyle = '#000';
  ctx.fillRect(0, 0, S, S);
  ctx.drawImage(img, 0, 0, Math.round(img.width * scale), Math.round(img.height * scale));
  const px = ctx.getImageData(0, 0, S, S).data;
  const data = new Float32Array(3 * S * S);
  for (let i = 0, p = 0; i < S * S; i++, p += 4) { // BGR, 0..255 (as OpenCV's blobFromImage)
    data[i] = px[p + 2]; data[S * S + i] = px[p + 1]; data[2 * S * S + i] = px[p];
  }
  const out = await det.run({ [det.inputNames[0]]: new ort.Tensor('float32', data, [1, 3, S, S]) });
  const found: Det[] = [];
  for (const stride of [8, 16, 32]) {
    const cols = S / stride, rows = S / stride;
    const cls = out[`cls_${stride}`].data as Float32Array, obj = out[`obj_${stride}`].data as Float32Array;
    const bbox = out[`bbox_${stride}`].data as Float32Array, kps = out[`kps_${stride}`].data as Float32Array;
    for (let r = 0; r < rows; r++) for (let col = 0; col < cols; col++) {
      const i = r * cols + col;
      const score = Math.sqrt(Math.min(1, Math.max(0, cls[i])) * Math.min(1, Math.max(0, obj[i])));
      if (score < threshold) continue;
      const cx = (col + bbox[i * 4]) * stride, cy = (r + bbox[i * 4 + 1]) * stride;
      const w = Math.exp(bbox[i * 4 + 2]) * stride, h = Math.exp(bbox[i * 4 + 3]) * stride;
      const lm: [number, number][] = [];
      for (let n = 0; n < 5; n++) lm.push([((kps[i * 10 + 2 * n] + col) * stride) / scale, ((kps[i * 10 + 2 * n + 1] + r) * stride) / scale]);
      found.push({ x: (cx - w / 2) / scale, y: (cy - h / 2) / scale, w: w / scale, h: h / scale, score, lm });
    }
  }
  found.sort((a, b) => b.score - a.score);
  const kept: Det[] = [];
  const iou = (a: Det, b: Det) => {
    const iw = Math.max(0, Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x));
    const ih = Math.max(0, Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y));
    return (iw * ih) / (a.w * a.h + b.w * b.h - iw * ih || 1);
  };
  for (const d of found) if (!kept.some((k) => iou(k, d) > 0.3)) kept.push(d);
  return kept;
}

// ---------- alignment + recognition ----------
/** Least-squares similarity transform (rotation, scale, shift) from 5 landmarks to the ArcFace template. */
function similarity(src: [number, number][]) {
  const n = src.length;
  let msx = 0, msy = 0, mdx = 0, mdy = 0;
  for (let i = 0; i < n; i++) { msx += src[i][0]; msy += src[i][1]; mdx += ARCFACE_TEMPLATE[i][0]; mdy += ARCFACE_TEMPLATE[i][1]; }
  msx /= n; msy /= n; mdx /= n; mdy /= n;
  let num1 = 0, num2 = 0, den = 0;
  for (let i = 0; i < n; i++) {
    const u = src[i][0] - msx, v = src[i][1] - msy, p = ARCFACE_TEMPLATE[i][0] - mdx, q = ARCFACE_TEMPLATE[i][1] - mdy;
    num1 += u * p + v * q; num2 += u * q - v * p; den += u * u + v * v;
  }
  const a = num1 / den, b = num2 / den;
  return { a, b, tx: mdx - a * msx + b * msy, ty: mdy - b * msx - a * msy };
}

function chip(img: HTMLCanvasElement, lm: [number, number][], flip = false): Float32Array {
  const { a, b, tx, ty } = similarity(lm);
  const c = document.createElement('canvas');
  c.width = c.height = 112;
  const ctx = c.getContext('2d', { willReadFrequently: true })!;
  ctx.fillStyle = '#000';
  ctx.fillRect(0, 0, 112, 112);
  if (flip) { ctx.translate(112, 0); ctx.scale(-1, 1); }
  ctx.transform(a, b, -b, a, tx, ty);
  ctx.imageSmoothingQuality = 'high';
  ctx.drawImage(img, 0, 0);
  const px = ctx.getImageData(0, 0, 112, 112).data;
  const N = 112 * 112;
  const x = new Float32Array(3 * N);
  for (let i = 0, p = 0; i < N; i++, p += 4) { // RGB, (x − 127.5) / 127.5
    x[i] = (px[p] - 127.5) / 127.5; x[N + i] = (px[p + 1] - 127.5) / 127.5; x[2 * N + i] = (px[p + 2] - 127.5) / 127.5;
  }
  return x;
}

function normalise(v: Float32Array): Float32Array {
  let s = 0;
  for (const x of v) s += x * x;
  const k = 1 / Math.sqrt(s || 1);
  return v.map((x) => x * k) as Float32Array;
}

async function embed(rec: ort.InferenceSession, img: HTMLCanvasElement, lm: [number, number][]): Promise<Float32Array> {
  const run = async (x: Float32Array) => normalise((await rec.run({ [rec.inputNames[0]]: new ort.Tensor('float32', x, [1, 3, 112, 112]) }))[rec.outputNames[0]].data as Float32Array);
  const [f1, f2] = [await run(chip(img, lm)), await run(chip(img, lm, true))];
  return normalise(f1.map((v, i) => v + f2[i]) as Float32Array); // normal + mirrored, as in the index
}

/** Face code of the main (largest) face in a reference photo. */
export async function selfieCode(img: HTMLCanvasElement, onProgress?: (msg: string) => void): Promise<Float32Array> {
  const { det, rec } = await loadCloudModels(onProgress);
  onProgress?.('Reading your face…');
  const faces = await detect(det, img);
  if (!faces.length) throw new Error('No face found in a reference photo. Use a clear, front-facing photo.');
  const main = faces.reduce((p, f) => (f.w * f.h > p.w * p.h ? f : p));
  return embed(rec, img, main.lm);
}

// ---------- the cloud index ----------
let indexCache: { at: number; idx: CloudIndex } | null = null;

export async function cloudIndexMeta(photoApi: string): Promise<CloudIndexMeta | null> {
  try {
    const r = await fetch(`${photoApi.replace(/\/$/, '')}/api/faceindex?meta=1`, { cache: 'no-store' });
    if (!r.ok) return null;
    const m = (await r.json()) as CloudIndexMeta;
    return m.photos > 0 ? m : null;
  } catch {
    return null;
  }
}

function b64(s: string): Uint8Array {
  const bin = atob(s);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

export async function loadCloudIndex(photoApi: string): Promise<CloudIndex> {
  if (indexCache && Date.now() - indexCache.at < 5 * 60 * 1000) return indexCache.idx;
  const r = await fetch(`${photoApi.replace(/\/$/, '')}/api/faceindex`, { cache: 'no-store' });
  if (!r.ok) throw new Error('The face index is not ready yet');
  const j = await r.json();
  const n: number = j.faces.length;
  const q = new Int8Array(b64(j.emb).buffer);
  const sc = new Float32Array(b64(j.scale).buffer);
  const emb = new Float32Array(n * 512);
  for (let f = 0; f < n; f++) for (let k = 0; k < 512; k++) emb[f * 512 + k] = q[f * 512 + k] * sc[f];
  const keys: string[] = [], pids: string[] = [], boxes: [number, number, number, number][] = [];
  const count = new Map<string, number>();
  for (const f of j.faces as [string, number, number, number, number][]) {
    const i = count.get(f[0]) ?? 0;
    count.set(f[0], i + 1);
    keys.push(`${f[0]}#${i}`); pids.push(f[0]); boxes.push([f[1], f[2], f[3], f[4]]);
  }
  const idx = { keys, pids, boxes, emb, n, photos: j.photos as Record<string, number> };
  indexCache = { at: Date.now(), idx };
  return idx;
}

function dot(e: Float32Array, i: number, v: Float32Array): number {
  let s = 0;
  const o = i * 512;
  for (let k = 0; k < 512; k++) s += e[o + k] * v[k];
  return s;
}

/**
 * Same rules as the Python engine: best similarity to any reference or confirmed face, "Not me"
 * look-alikes removed, face-group expansion (only ever raises a score, tops out at "likely"),
 * one face per photo.
 */
export function matchCloud(idx: CloudIndex, refs: Float32Array[], positives: string[], negatives: string[]): EngineMatch[] {
  const { n, emb } = idx;
  const pos = positives.map((k) => idx.keys.indexOf(k)).filter((i) => i >= 0);
  const neg = negatives.map((k) => idx.keys.indexOf(k)).filter((i) => i >= 0);
  const row = (i: number) => emb.subarray(i * 512, i * 512 + 512);
  const R = [...refs, ...pos.map(row)];
  const nsim = new Float32Array(n).fill(-2);
  for (const j of neg) { const v = row(j); for (let i = 0; i < n; i++) nsim[i] = Math.max(nsim[i], dot(emb, i, v)); }
  const sims = new Float32Array(n);
  for (let i = 0; i < n; i++) {
    let s = -1;
    for (const v of R) s = Math.max(s, dot(emb, i, v));
    sims[i] = neg.length && nsim[i] > s + 0.02 ? -1 : s;
  }
  const via = new Uint8Array(n);
  for (let round = 0; round < 2; round++) {
    const order = Array.from(sims.keys()).sort((a, b) => sims[b] - sims[a]).slice(0, 25).filter((i) => sims[i] >= EXPAND_FROM);
    const seen = new Set<string>(), G: Float32Array[] = [];
    for (const i of order) if (!seen.has(idx.pids[i])) { seen.add(idx.pids[i]); G.push(row(i)); }
    if (G.length < 2) break;
    for (let i = 0; i < n; i++) {
      let t1 = -2, t2 = -2;
      for (const v of G) { const s = dot(emb, i, v); if (s > t1) { t2 = t1; t1 = s; } else if (s > t2) t2 = s; }
      let g = (t1 + t2) / 2;
      if (neg.length && nsim[i] > g + 0.02) g = -1;
      const cand = Math.min(g * 0.97, BANDS.strong - 0.001);
      if (cand > sims[i] && cand >= BANDS.likely) { sims[i] = cand; via[i] = 1; }
    }
  }
  const best = new Map<string, number>();
  for (let i = 0; i < n; i++) {
    if (sims[i] < BANDS.review) continue;
    const b = best.get(idx.pids[i]);
    if (b === undefined || sims[i] > sims[b]) best.set(idx.pids[i], i);
  }
  const out: EngineMatch[] = [];
  for (const [pid, i] of best) {
    const s = sims[i];
    out.push({ id: pid, face: idx.keys[i], score: Math.round(s * 1e4) / 1e4, band: s >= BANDS.strong ? 'strong' : s >= BANDS.likely ? 'likely' : 'review',
      box: idx.boxes[i], faces: idx.photos[pid] ?? 0, group: !!via[i] });
  }
  return out.sort((a, b) => b.score - a.score);
}
