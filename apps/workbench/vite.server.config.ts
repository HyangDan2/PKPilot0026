/**
 * 서버 배포 빌드 — `npm run build:server` → `dist-server`. 공개 빌드(`vite.config.ts` → `dist`)와 진입점·결과물이 다르다.
 *  - `VITE_BASE_PATH`: 이 앱을 서빙하는 경로(기본 `/office/`)
 *  - `VITE_AGENT_PATH`: 같은 주소에서 에이전트를 서빙하는 경로(기본 `/admin/micro-agent/`)
 */
import { defineConfig, mergeConfig } from 'vite';

import base from './vite.config';

declare const process: { env: Record<string, string | undefined> };

export default mergeConfig(base, defineConfig({
  base: process.env['VITE_BASE_PATH'] ?? '/office/',
  build: { outDir: 'dist-server', emptyOutDir: true, sourcemap: false },
  plugins: [
    {
      name: 'server-entry',
      transformIndexHtml: { order: 'pre', handler: (html: string) => html.replace('/src/main.tsx', '/src/main-server.tsx') },
    },
  ],
}));
