import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';

// VITE_BASE_PATH lets the same build run at a sub-path such as https://<user>.github.io/ai-photo-finder/
export default defineConfig({
  base: process.env.VITE_BASE_PATH || '/',
  plugins: [react()],
  build: { chunkSizeWarningLimit: 2500, sourcemap: false },
  test: { environment: 'node', include: ['tests/**/*.test.ts'] },
} as any);
