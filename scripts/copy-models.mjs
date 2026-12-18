// Copies the three face-api models the app needs into public/models so they are
// served from the app's own origin (no third-party CDN at runtime).
import { cpSync, mkdirSync, existsSync } from 'node:fs';
import { join } from 'node:path';

const src = join('node_modules', '@vladmandic', 'face-api', 'model');
const dest = join('public', 'models');
const models = ['ssd_mobilenetv1_model', 'face_landmark_68_model', 'face_recognition_model'];

if (!existsSync(src)) {
  console.error('face-api models not found. Run "npm install" first.');
  process.exit(1);
}
mkdirSync(dest, { recursive: true });
for (const m of models) {
  for (const ext of ['-weights_manifest.json', '.bin']) {
    cpSync(join(src, m + ext), join(dest, m + ext));
  }
}
console.log('Face models copied to public/models');

