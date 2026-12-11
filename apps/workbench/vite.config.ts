import { fileURLToPath } from 'node:url';

import react from '@vitejs/plugin-react';
import { defineConfig } from 'vite';

const pkgSource = (path: string): string => fileURLToPath(new URL(`../../packages/${path}`, import.meta.url));

export default defineConfig({
  // GitHub Pages: https://hyangdan2.github.io/PKPilot0026/
  base: '/PKPilot0026/',
  plugins: [react()],
  resolve: {
    alias: [
      { find: '@pkpilot0026/xlsx/demo', replacement: pkgSource('xlsx/src/demo.ts') },
      { find: '@pkpilot0026/xlsx', replacement: pkgSource('xlsx/src/index.ts') },
    ],
  },
  build: {
    outDir: 'dist',
    sourcemap: true,
    target: 'es2022',
    chunkSizeWarningLimit: 700,
  },
  server: { port: 5173, strictPort: true },
  preview: { port: 4173, strictPort: true },
});
