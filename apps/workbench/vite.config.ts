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

/**
 * 공개 빌드(GitHub Pages)는 소스맵을 내보내지 않는다 — 저장소가 public이므로 배포 산출물에
 * `.map`도 `sourceMappingURL` 참조도 실리면 안 된다(WO-PK0026-R12-EXEC-01 §1-B).
 * 비공개 검사(OSS 라이선스 보고서의 정적 번들 점검 등)만 `VITE_PRIVATE_SOURCEMAP=1`로 켜고,
 * 그 산출물은 공개 `dist`가 아닌 별도 디렉터리(`VITE_PRIVATE_SOURCEMAP_OUTDIR`, 기본 `dist-private`)에
 * 쓴다. Desktop(Tauri) 빌드 거동은 그대로다(sourcemap 유지 · outDir `dist`).
 */
const privateSourcemap = !desktopBuild && process.env['VITE_PRIVATE_SOURCEMAP'] === '1';
const buildOutDir = privateSourcemap ? (process.env['VITE_PRIVATE_SOURCEMAP_OUTDIR'] ?? 'dist-private') : 'dist';
const sourcemap = desktopBuild || privateSourcemap;

export default defineConfig({
  // GitHub Pages: https://hyangdan2.github.io/PKPilot0026/ (override via VITE_BASE_PATH, e.g. /hd2-office/)
  base: desktopBuild ? './' : (process.env['VITE_BASE_PATH'] ?? '/PKPilot0026/'),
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
      // R2.0 선택 모듈 — `adapters/mcp` 기술자를 manifest 요약에 재사용한다(패널을 열 때만 지연 로딩).
      { find: '@pkpilot0026/mcp-adapter', replacement: fileURLToPath(new URL('../../adapters/mcp/src/index.ts', import.meta.url)) },
      // R2.0 Office MCP 모듈(A) — 브라우저 안전한 도구 정본(registry)과 타입만 읽는다(node 전용 module/documents 은 제외).
      { find: '@pkpilot0026/office-mcp-module/registry', replacement: fileURLToPath(new URL('../../packages/office-mcp-module/src/registry.ts', import.meta.url)) },
      { find: '@pkpilot0026/office-mcp-module/types', replacement: fileURLToPath(new URL('../../packages/office-mcp-module/src/types.ts', import.meta.url)) },
    ],
  },
  build: {
    outDir: buildOutDir,
    sourcemap,
    target: 'es2022',
    chunkSizeWarningLimit: 900,
  },
  server: { port: 5173, strictPort: true },
  preview: { port: 4173, strictPort: true },
});
