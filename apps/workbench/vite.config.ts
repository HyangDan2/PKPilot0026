import { fileURLToPath } from 'node:url';

import react from '@vitejs/plugin-react';
import { defineConfig } from 'vite';

const pkgSource = (path: string): string => fileURLToPath(new URL(`../../packages/${path}`, import.meta.url));

// `vite.config.ts`는 Node에서 실행된다 — 앱 코드의 타입 환경(브라우저)을 오염시키지 않도록
// `process`만 지역 선언한다.
declare const process: { env: Record<string, string | undefined> };

/**
 * 데스크톱(Tauri) 빌드는 WebView가 `tauri://localhost/` 루트에서 자산을 읽으므로 상대 경로를,
 * 웹 배포(GitHub Pages)는 기존 `/PKPilot0026/` 절대 경로를 쓴다(WO-0005B B501).
 */
const desktopBuild = process.env['TAURI_ENV_PLATFORM'] !== undefined;

export default defineConfig({
  // GitHub Pages: https://hyangdan2.github.io/PKPilot0026/
  base: desktopBuild ? './' : '/PKPilot0026/',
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
