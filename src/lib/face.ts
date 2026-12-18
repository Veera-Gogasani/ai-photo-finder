import * as faceapi from '@vladmandic/face-api';
import { euclidean, type FaceHit } from './matching';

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
      await (faceapi.tf as any).ready?.();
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

export interface ReferenceFace {
  descriptor: Float32Array;
  faceCount: number;
  preview: string; // data URL of the cropped face, for display only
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
  if (main.detection.score < 0.7) {
    throw new Error('The face is not clear enough. Try a sharper, well-lit, front-facing photo.');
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
  return { descriptor: main.descriptor, faceCount: results.length, preview: c.toDataURL('image/jpeg', 0.85) };
}

/** Finds every face in a (group) photo and measures each against the reference. */
export async function analysePhoto(canvas: HTMLCanvasElement, reference: Float32Array): Promise<FaceHit[]> {
  await loadFaceModels();
  const results = await faceapi
    .detectAllFaces(canvas, detectorOptions(0.35))
    .withFaceLandmarks()
    .withFaceDescriptors();
  const hits = results.map((r) => {
    const b = r.detection.box;
    return {
      distance: euclidean(r.descriptor, reference),
      box: { x: b.x / canvas.width, y: b.y / canvas.height, width: b.width / canvas.width, height: b.height / canvas.height },
    };
  });
  // Yield to the browser between photos so the page stays responsive.
  await new Promise((r) => setTimeout(r, 0));
  return hits;
}
