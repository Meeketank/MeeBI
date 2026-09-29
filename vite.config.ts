import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';

export default defineConfig({
  plugins: [react()],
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
