import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';
import { pyodidePlugin } from './scripts/pyodide-assets.mjs';
import { precachePlugin } from './scripts/precache.mjs';

export default defineConfig({
  // relative asset paths: the same build runs on a web server and inside the desktop app
  base: './',
  plugins: [react(), pyodidePlugin(), precachePlugin()],
  server: { port: 5173, strictPort: false, open: false },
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
  test: { environment: 'node' },
} as never);
