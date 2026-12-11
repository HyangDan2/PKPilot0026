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
    ],
  },
  test: {
    environment: 'node',
    include: ['packages/**/test/**/*.test.ts', 'tests/core/**/*.test.ts'],
    reporters: ['default'],
    coverage: {
      provider: 'v8',
      include: ['packages/*/src/**/*.ts'],
      exclude: ['packages/*/src/**/index.ts'],
    },
  },
});
