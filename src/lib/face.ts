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
  /** Extra descriptors of the same face (mirror image) — matches selfies taken mirrored or not. */
  extra?: Float32Array[];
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
  // A straightened copy too, if the head is tilted (matches straightened event faces).
  const extraUp: Float32Array[] = [];
  try {
    const roll = rollOf(main.landmarks);
    if (Math.abs(roll) > 12) { const u = await uprightDescriptor(canvas, main.detection.box, roll); if (u) extraUp.push(u); }
  } catch { /* optional */ }
  // Test-time augmentation: the mirror image of the face gives a second, slightly different
  // descriptor. Webcam/phone selfies are often mirrored, event photos never are.
  const extra: Float32Array[] = [];
  try {
    const m = document.createElement('canvas');
    m.width = canvas.width; m.height = canvas.height;
    const mc = m.getContext('2d')!;
    mc.translate(m.width, 0); mc.scale(-1, 1); mc.drawImage(canvas, 0, 0);
    const mr = await faceapi.detectAllFaces(m, detectorOptions(0.5)).withFaceLandmarks().withFaceDescriptors();
    if (mr.length) extra.push(mr.reduce((a, b) => (b.detection.box.area > a.detection.box.area ? b : a)).descriptor);
    m.width = m.height = 0;
  } catch { /* optional */ }
  return {
    descriptor: main.descriptor,
    extra: [...extra, ...extraUp],
    faceCount: results.length,
    preview: c.toDataURL('image/jpeg', 0.85),
    quality: { level: tips.length ? 'fair' : 'good', tips },
  };
}

export interface FaceObs {
  descriptor: Float32Array;
  box: { x: number; y: number; width: number; height: number }; // relative 0..1
  score: number;
  /** Colour histogram of the clothing just below the face (for the outfit cue), if visible. */
  clothing?: Float32Array;
  /** Second descriptor of the same face straightened upright (tilted heads only). Matching uses the closer one. */
  alt?: Float32Array;
  /** Original + mirrored descriptor averaged (borderline faces only) — steadier under pose and light. */
  flip?: Float32Array;
}

type Det = { descriptor: Float32Array; alt?: Float32Array; flip?: Float32Array; x: number; y: number; w: number; h: number; score: number; tile: boolean };

/** Head tilt (roll) in degrees, from the eye centres. */
function rollOf(lm: faceapi.FaceLandmarks68): number {
  const c = (pts: { x: number; y: number }[]) => ({ x: pts.reduce((a, p) => a + p.x, 0) / pts.length, y: pts.reduce((a, p) => a + p.y, 0) / pts.length });
  const l = c(lm.getLeftEye()), r = c(lm.getRightEye());
  return (Math.atan2(r.y - l.y, r.x - l.x) * 180) / Math.PI;
}

/**
 * Face alignment for tilted heads (very common in group photos): rotate the face chip upright and
 * describe it again. Recognition models are trained on upright faces, so this gives a cleaner
 * descriptor — the same step FaceNet/ArcFace pipelines do before embedding. No second detection
 * is run: the chip is cut straight from the landmark-aligned box, so it costs one small network pass.
 */
async function uprightDescriptor(src: HTMLCanvasElement, b: { x: number; y: number; width: number; height: number }, roll: number) {
  // 1. Cut the detection box, rotated upright (same crop the landmark model normally sees).
  const w = Math.round(b.width), h = Math.round(b.height);
  const chip = document.createElement('canvas');
  chip.width = w; chip.height = h;
  const ctx = chip.getContext('2d')!;
  ctx.translate(w / 2, h / 2);
  ctx.rotate((-roll * Math.PI) / 180);
  ctx.drawImage(src, -(b.x + b.width / 2), -(b.y + b.height / 2));
  // 2. Re-find the landmarks on the upright face and cut the face exactly as face-api does.
  const lm = (await faceapi.detectFaceLandmarks(chip)) as faceapi.FaceLandmarks68;
  const [face] = await faceapi.extractFaces(chip, [lm.align()]);
  const d = await faceapi.computeFaceDescriptor(face);
  chip.width = chip.height = 0;
  face.width = face.height = 0;
  return (Array.isArray(d) ? d[0] : d) as Float32Array | undefined;
}

/**
 * Hue/saturation histogram of the area just below the face (shirt / top). 8 hues × 3 saturation
 * levels + 4 grey levels, normalised. Hue-based, so it copes with lighting changes better than RGB.
 */
function clothingHistogram(canvas: HTMLCanvasElement, d: Det): Float32Array | undefined {
  const x0 = Math.max(0, d.x - d.w * 0.3), x1 = Math.min(canvas.width, d.x + d.w * 1.3);
  const y0 = Math.min(canvas.height, d.y + d.h * 1.35), y1 = Math.min(canvas.height, d.y + d.h * 2.8);
  if (x1 - x0 < d.w * 0.8 || y1 - y0 < d.h * 0.5) return undefined; // body not in the photo
  const S = 24;
  const t = document.createElement('canvas');
  t.width = t.height = S;
  const ctx = t.getContext('2d', { willReadFrequently: true })!;
  ctx.drawImage(canvas, x0, y0, x1 - x0, y1 - y0, 0, 0, S, S);
  const px = ctx.getImageData(0, 0, S, S).data;
  const h = new Float32Array(28);
  for (let i = 0; i < px.length; i += 4) {
    const r = px[i] / 255, g = px[i + 1] / 255, b = px[i + 2] / 255;
    const mx = Math.max(r, g, b), mn = Math.min(r, g, b), c = mx - mn;
    const sat = mx ? c / mx : 0;
    if (sat < 0.18 || mx < 0.12) { h[24 + Math.min(3, Math.floor(mx * 4))] += 1; continue; }
    let hue = mx === r ? ((g - b) / c) % 6 : mx === g ? (b - r) / c + 2 : (r - g) / c + 4;
    if (hue < 0) hue += 6;
    h[Math.min(7, Math.floor((hue / 6) * 8)) * 3 + Math.min(2, Math.floor(((sat - 0.18) / 0.82) * 3))] += 1;
  }
  const n = S * S;
  for (let i = 0; i < h.length; i++) h[i] /= n;
  t.width = t.height = 0;
  return h;
}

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
export type BorderlineCheck = (descriptor: Float32Array, alt?: Float32Array) => boolean;

/**
 * Mirror test-time augmentation (as in ArcFace pipelines): describe the mirrored face chip and
 * average it with the original. Cut exactly like face-api's own crop (landmark-aligned box).
 */
async function flipAveraged(src: HTMLCanvasElement, box: { x: number; y: number; width: number; height: number }, original: Float32Array) {
  const [face] = await faceapi.extractFaces(src, [new faceapi.Rect(box.x, box.y, box.width, box.height)]);
  const m = document.createElement('canvas');
  m.width = face.width; m.height = face.height;
  const ctx = m.getContext('2d')!;
  ctx.translate(m.width, 0); ctx.scale(-1, 1); ctx.drawImage(face, 0, 0);
  const d = await faceapi.computeFaceDescriptor(m);
  const mirrored = (Array.isArray(d) ? d[0] : d) as Float32Array;
  face.width = face.height = m.width = m.height = 0;
  const avg = new Float32Array(original.length);
  for (let i = 0; i < avg.length; i++) avg[i] = (original[i] + mirrored[i]) / 2;
  return avg;
}

export async function analysePhoto(canvas: HTMLCanvasElement, thorough = true, borderline?: BorderlineCheck): Promise<FaceObs[]> {
  await loadFaceModels();
  const W = canvas.width, H = canvas.height;
  const dets: Det[] = [];
  const add = async (res: Awaited<ReturnType<typeof detectOn>>, src: HTMLCanvasElement, ox: number, oy: number, tile: boolean) => {
    for (const r of res) {
      const b = r.detection.box;
      let alt: Float32Array | undefined;
      const roll = rollOf(r.landmarks);
      if (Math.abs(roll) > 12 && Math.min(b.width, b.height) >= 36) {
        try { alt = await uprightDescriptor(src, r.detection.box, roll); } catch { /* optional */ }
      }
      let flip: Float32Array | undefined;
      if (borderline && Math.min(b.width, b.height) >= 30 && borderline(r.descriptor, alt)) {
        try { flip = await flipAveraged(src, r.alignedRect.box, r.descriptor); } catch { /* optional */ }
      }
      dets.push({ descriptor: r.descriptor, alt, flip, x: b.x + ox, y: b.y + oy, w: b.width, h: b.height, score: r.detection.score, tile });
    }
  };
  await add(await detectOn(canvas, 0.3), canvas, 0, 0, false);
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
        await add(await detectOn(tileCanvas, 0.35), tileCanvas, t.x, t.y, true);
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
  return kept.map((d) => ({ descriptor: d.descriptor, alt: d.alt, flip: d.flip, score: d.score, clothing: clothingHistogram(canvas, d), box: { x: d.x / W, y: d.y / H, width: d.w / W, height: d.h / H } }));
}
