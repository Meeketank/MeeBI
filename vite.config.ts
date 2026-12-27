import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';
import { pyodidePlugin } from './scripts/pyodide-assets.mjs';
import { ocrPlugin } from './scripts/ocr-assets.mjs';
import { precachePlugin } from './scripts/precache.mjs';

export default defineConfig({
  // relative asset paths: the same build runs on a web server and inside the desktop app
  base: './',
  plugins: [react(), pyodidePlugin(), ocrPlugin(), precachePlugin()],
  server: { host: '0.0.0.0', port: 5173, strictPort: false, open: false, cors: true },
  // workers are classic scripts (no code-splitting): the lexicon's dynamic import is folded into each one
  worker: { rollupOptions: { output: { inlineDynamicImports: true } } },
  build: {
    chunkSizeWarningLimit: 1200,
    rollupOptions: {
      output: {
        manualChunks: {
          react: ['react', 'react-dom', 'zustand'],
          charts: ['chart.js', 'react-chartjs-2', 'react-grid-layout'],
          sheetjs: ['xlsx'],
          formulas: ['@formulajs/formulajs'],
        },
      },
    },
  },
  test: { environment: 'node', setupFiles: ['./vitest.setup.ts'] },
} as never);
