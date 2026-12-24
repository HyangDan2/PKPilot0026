import { defineConfig } from 'vitest/config';
import { fileURLToPath } from 'node:url';

const src = (pkg: string) => fileURLToPath(new URL(`./packages/${pkg}/src`, import.meta.url));

export default defineConfig({
  resolve: {
    alias: [
      { find: '@pkpilot0026/contracts', replacement: src('contracts') },
      { find: '@pkpilot0026/core', replacement: src('core') },
      { find: '@pkpilot0026/opc', replacement: src('opc') },
      { find: '@pkpilot0026/pptx', replacement: src('pptx') },
      { find: '@pkpilot0026/docx', replacement: src('docx') },
      { find: '@pkpilot0026/xlsx/exceljs', replacement: src('xlsx') + '/exceljs/index.ts' },
      { find: '@pkpilot0026/xlsx/session', replacement: src('xlsx') + '/session.ts' },
      { find: '@pkpilot0026/xlsx/demo', replacement: src('xlsx') + '/demo.ts' },
      { find: '@pkpilot0026/xlsx', replacement: src('xlsx') + '/index.ts' },
      { find: '@pkpilot0026/mcp-adapter', replacement: fileURLToPath(new URL('./adapters/mcp/src/index.ts', import.meta.url)) },
      { find: '@pkpilot0026/office-mcp-module/registry', replacement: src('office-mcp-module') + '/registry.ts' },
      { find: '@pkpilot0026/office-mcp-module/types', replacement: src('office-mcp-module') + '/types.ts' },
      { find: '@pkpilot0026/office-mcp-module', replacement: src('office-mcp-module') + '/index.ts' },
    ],
  },
  test: {
    environment: 'node',
    // CLI 테스트는 프로세스를 띄우므로 병렬 실행에서 5초 기본값을 넘길 수 있다(WO-0004B).
    testTimeout: 20_000,
    hookTimeout: 30_000,
    include: ['packages/**/test/**/*.test.ts', 'tests/core/**/*.test.ts', 'apps/workbench/src/**/*.test.ts'],
    reporters: ['default'],
    coverage: {
      provider: 'v8',
      include: ['packages/*/src/**/*.ts'],
      exclude: ['packages/*/src/**/index.ts'],
    },
  },
});
