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
      // 순서 중요: 더 구체적인 서브패스가 먼저 와야 한다.
      { find: '@pkpilot0026/xlsx/demo', replacement: pkgSource('xlsx/src/demo.ts') },
      { find: '@pkpilot0026/xlsx/session', replacement: pkgSource('xlsx/src/session.ts') },
      { find: '@pkpilot0026/xlsx', replacement: pkgSource('xlsx/src/index.ts') },
      { find: '@pkpilot0026/pptx/create', replacement: pkgSource('pptx/src/create/index.ts') },
      { find: '@pkpilot0026/pptx', replacement: pkgSource('pptx/src/index.ts') },
      { find: '@pkpilot0026/docx/create', replacement: pkgSource('docx/src/create/index.ts') },
      { find: '@pkpilot0026/docx', replacement: pkgSource('docx/src/index.ts') },
      { find: '@pkpilot0026/opc', replacement: pkgSource('opc/src/index.ts') },
      { find: '@pkpilot0026/core', replacement: pkgSource('core/src/index.ts') },
      { find: '@pkpilot0026/contracts', replacement: pkgSource('contracts/src/index.ts') },
    ],
  },
  build: {
    outDir: 'dist',
    sourcemap: true,
    target: 'es2022',
    chunkSizeWarningLimit: 900,
  },
  server: { port: 5173, strictPort: true },
  preview: { port: 4173, strictPort: true },
});
