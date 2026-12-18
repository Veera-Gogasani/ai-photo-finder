import * as faceapi from '@vladmandic/face-api';
import { tileRects } from './tiles';
export { tileRects };

/**
 * All face processing runs locally in the employee's browser.
 * - Event photos are analysed in memory and their face data is discarded immediately.
 * - The reference descriptor is held in memory only and is wiped on "Clear my face data",
 *   sign-out, or when the tab is closed. Nothing biometric is uploaded or stored.
 */

let loading: Promise<void> | null = null;
const MAX_DIM = 1600;

export function loadFaceModels(): Promise<void> {
  if (!loading) {
    loading = (async () => {
      const url = `${import.meta.env.BASE_URL}models`;
      const tf = faceapi.tf as any;
      // Use the graphics card (WebGL) — many times faster than the CPU fallback.
      try { if (tf.getBackend?.() !== 'webgl') await tf.setBackend?.('webgl'); } catch { /* fall back silently */ }
      await tf.ready?.();
      await Promise.all([
        faceapi.nets.ssdMobilenetv1.loadFromUri(url),
        faceapi.nets.faceLandmark68Net.loadFromUri(url),
        faceapi.nets.faceRecognitionNet.loadFromUri(url),
      ]);
    })().catch((e) => {
      loading = null;
      throw e;
    });
  }
  return loading;
}

/** Decodes a blob, honours EXIF orientation, and downsizes to a canvas for fast detection. */
export async function blobToCanvas(blob: Blob, maxDim = MAX_DIM): Promise<HTMLCanvasElement> {
  const bmp = await createImageBitmap(blob, { imageOrientation: 'from-image' } as ImageBitmapOptions);
  const scale = Math.min(1, maxDim / Math.max(bmp.width, bmp.height));
  const canvas = document.createElement('canvas');
  canvas.width = Math.round(bmp.width * scale);
  canvas.height = Math.round(bmp.height * scale);
  canvas.getContext('2d')!.drawImage(bmp, 0, 0, canvas.width, canvas.height);
  bmp.close();
  return canvas;
}

const detectorOptions = (minConfidence: number) =>
  new faceapi.SsdMobilenetv1Options({ minConfidence, maxResults: 60 });

export interface ReferenceQuality {
  level: 'good' | 'fair';
  tips: string[];
}
export interface ReferenceFace {
  descriptor: Float32Array;
  faceCount: number;
  preview: string; // data URL of the cropped face, for display only
  quality: ReferenceQuality;
}

/** Brightness (0–255) and sharpness (variance of the Laplacian) of a face crop. */
function cropStats(c: HTMLCanvasElement) {
  const size = 112;
  const t = document.createElement('canvas');
  t.width = t.height = size;
  const ctx = t.getContext('2d', { willReadFrequently: true })!;
  ctx.drawImage(c, 0, 0, size, size);
  const d = ctx.getImageData(0, 0, size, size).data;
  const g = new Float32Array(size * size);
  let sum = 0;
  for (let i = 0; i < g.length; i++) { g[i] = 0.299 * d[i * 4] + 0.587 * d[i * 4 + 1] + 0.114 * d[i * 4 + 2]; sum += g[i]; }
  let lsum = 0, lsq = 0, n = 0;
  for (let y = 1; y < size - 1; y++) for (let x = 1; x < size - 1; x++) {
    const i = y * size + x;
    const l = 4 * g[i] - g[i - 1] - g[i + 1] - g[i - size] - g[i + size];
    lsum += l; lsq += l * l; n++;
  }
  const mean = lsum / n;
  return { brightness: sum / g.length, sharpness: lsq / n - mean * mean };
}

export async function extractReference(canvas: HTMLCanvasElement): Promise<ReferenceFace> {
  await loadFaceModels();
  const results = await faceapi
    .detectAllFaces(canvas, detectorOptions(0.5))
    .withFaceLandmarks()
    .withFaceDescriptors();
  if (results.length === 0) {
    throw new Error('No face was found. Use a clear, front-facing photo with good lighting.');
  }
  // Use the largest face (the person closest to the camera).
  const main = results.reduce((a, b) => (b.detection.box.area > a.detection.box.area ? b : a));
  const box = main.detection.box;
  if (Math.min(box.width, box.height) < 60) {
    throw new Error('Your face is too small in this photo. Move closer or crop the photo and try again.');
  }
  if (main.detection.score < 0.6) {
    throw new Error('The face is not clear enough. Face the camera in good light and try again.');
  }
  const pad = 0.25;
  const c = document.createElement('canvas');
  const sx = Math.max(0, box.x - box.width * pad);
  const sy = Math.max(0, box.y - box.height * pad);
  const sw = Math.min(canvas.width - sx, box.width * (1 + 2 * pad));
  const sh = Math.min(canvas.height - sy, box.height * (1 + 2 * pad));
  c.width = 160;
  c.height = Math.round((160 * sh) / sw);
  c.getContext('2d')!.drawImage(canvas, sx, sy, sw, sh, 0, 0, c.width, c.height);
  // Quality check — the reference drives every match, so guide the employee to a clear one.
  const st = cropStats(c);
  const lm = main.landmarks;
  const le = lm.getLeftEye(), re = lm.getRightEye(), nose = lm.getNose();
  const avg = (pts: { x: number }[]) => pts.reduce((a, p) => a + p.x, 0) / pts.length;
  const eyeMid = (avg(le) + avg(re)) / 2, eyeDist = Math.abs(avg(re) - avg(le)) || 1;
  const yaw = Math.abs(nose[3].x - eyeMid) / eyeDist; // 0 = facing camera
  const tips: string[] = [];
  if (st.brightness < 70) tips.push('Too dark — face a window or light.');
  if (st.brightness > 210) tips.push('Too bright — avoid direct flash or sunlight.');
  if (st.sharpness < 40) {
    if (st.sharpness < 12) throw new Error('The photo is too blurry. Hold the camera steady and try again.');
    tips.push('A little blurry — hold the camera steady.');
  }
  if (yaw > 0.35) tips.push('Turn your face straight to the camera.');
  if (Math.min(box.width, box.height) < 110) tips.push('Move closer — your face is small in the photo.');
  if (results.length > 1) tips.push('Use a photo with only you in it.');
  return {
    descriptor: main.descriptor,
    faceCount: results.length,
    preview: c.toDataURL('image/jpeg', 0.85),
    quality: { level: tips.length ? 'fair' : 'good', tips },
  };
}

export interface FaceObs {
  descriptor: Float32Array;
  box: { x: number; y: number; width: number; height: number }; // relative 0..1
  score: number;
}

type Det = { descriptor: Float32Array; x: number; y: number; w: number; h: number; score: number; tile: boolean };

async function detectOn(input: HTMLCanvasElement, minConfidence: number) {
  return faceapi.detectAllFaces(input, detectorOptions(minConfidence)).withFaceLandmarks().withFaceDescriptors();
}

function iou(a: Det, b: Det): number {
  const x1 = Math.max(a.x, b.x), y1 = Math.max(a.y, b.y);
  const x2 = Math.min(a.x + a.w, b.x + b.w), y2 = Math.min(a.y + a.h, b.y + b.h);
  const inter = Math.max(0, x2 - x1) * Math.max(0, y2 - y1);
  return inter / (a.w * a.h + b.w * b.h - inter || 1);
}

/**
 * Finds every face in a (group) photo and returns a descriptor for each.
 *
 * Group photos often contain small faces that a single detector pass at 512 px misses. Like
 * desktop tools (digiKam, Immich) we look closer: one pass over the whole photo plus passes over
 * overlapping tiles (2×2, and 3×3 for very large photos), each analysed at full detector
 * resolution. Duplicates are merged, keeping the sharper (higher-resolution) detection.
 */
export async function analysePhoto(canvas: HTMLCanvasElement, thorough = true): Promise<FaceObs[]> {
  await loadFaceModels();
  const W = canvas.width, H = canvas.height;
  const dets: Det[] = [];
  const add = (res: Awaited<ReturnType<typeof detectOn>>, ox: number, oy: number, tile: boolean) => {
    for (const r of res) {
      const b = r.detection.box;
      dets.push({ descriptor: r.descriptor, x: b.x + ox, y: b.y + oy, w: b.width, h: b.height, score: r.detection.score, tile });
    }
  };
  add(await detectOn(canvas, 0.3), 0, 0, false);
  // Look closer only where it can help: group shots, small faces, or nothing found at all.
  const needsCloserLook = dets.length === 0 || dets.length >= 6 || dets.some((d) => Math.max(d.w, d.h) < Math.max(W, H) * 0.06);
  if (thorough && needsCloserLook && Math.max(W, H) >= 900) {
    const grids = Math.max(W, H) >= 2400 ? [2, 3] : [2];
    const tileCanvas = document.createElement('canvas');
    for (const g of grids) {
      for (const t of tileRects(W, H, g)) {
        tileCanvas.width = t.w;
        tileCanvas.height = t.h;
        tileCanvas.getContext('2d')!.drawImage(canvas, t.x, t.y, t.w, t.h, 0, 0, t.w, t.h);
        add(await detectOn(tileCanvas, 0.35), t.x, t.y, true);
        await new Promise((r) => setTimeout(r, 0));
      }
    }
    tileCanvas.width = tileCanvas.height = 0;
  }
  // Merge overlapping detections: prefer tile detections (more pixels per face), then higher score.
  dets.sort((a, b) => (b.tile ? 0.08 : 0) + b.score - ((a.tile ? 0.08 : 0) + a.score));
  const kept: Det[] = [];
  for (const d of dets) {
    if (Math.min(d.w, d.h) < 18) continue; // too small to recognise reliably
    if (kept.some((k) => iou(k, d) > 0.3 || (k.x <= d.x + d.w / 2 && d.x + d.w / 2 <= k.x + k.w && k.y <= d.y + d.h / 2 && d.y + d.h / 2 <= k.y + k.h))) continue;
    kept.push(d);
  }
  await new Promise((r) => setTimeout(r, 0));
  return kept.map((d) => ({ descriptor: d.descriptor, score: d.score, box: { x: d.x / W, y: d.y / H, width: d.w / W, height: d.h / H } }));
}
