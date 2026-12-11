import { access, readFile } from 'node:fs/promises';
import { join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

const repoRoot = resolve(fileURLToPath(new URL('../..', import.meta.url)));

const REQUIRED_PATHS = [
  'README.md',
  '.gitignore',
  '.nvmrc',
  'package.json',
  'package-lock.json',
  'tsconfig.base.json',
  'vitest.config.ts',
  'playwright.config.ts',
  'packages/contracts/package.json',
  'packages/core/package.json',
  'packages/opc/package.json',
  'packages/pptx/package.json',
  'packages/docx/package.json',
  'packages/xlsx/package.json',
  'apps/workbench/package.json',
  'apps/desktop/README.md',
  'apps/cli/README.md',
  'adapters/mcp/README.md',
  'fixtures/xlsx/demo-workbook.xlsx',
  'fixtures/xlsx/browser-workbook.xlsx',
  'fixtures/xlsx/browser-workbook.json',
  'packages/xlsx/src/browser/index.ts',
  'packages/xlsx/src/session.ts',
  'packages/xlsx/src/schemas.ts',
  'packages/xlsx/test/session.test.ts',
  'apps/workbench/src/lib/office.ts',
  'apps/workbench/src/lib/document-id.ts',
  'apps/workbench/src/components/OfficeDocumentView.tsx',
  'scripts/ooxml-oracle.ts',
  'tests/e2e/workbench-office.spec.ts',
  '.github/workflows/ooxml-nightly.yml',
  'packages/xlsx/poc/generate-browser-fixtures.ts',
  'packages/xlsx/README.md',
  'tests/core/offline.test.ts',
  'tests/e2e/workbench-xlsx.spec.ts',
  'fixtures/pptx/README.md',
  'fixtures/docx/README.md',
  'tests/core',
  'tests/e2e',
  'docs/engineering-a/README.md',
  'docs/engineering-b/wo-0000/ENGINEERING_REPORT.md',
  'docs/engineering-b/wo-0000/QA_REPORT.md',
  'docs/engineering-b/wo-0000/INTEGRATION_REPORT.md',
  'docs/engineering-b/wo-0000/HANDOFF_TO_A.md',
  'docs/engineering-b/wo-0001/ENGINEERING_REPORT.md',
  'docs/engineering-b/wo-0001/QA_REPORT.md',
  'docs/engineering-b/wo-0001/INTEGRATION_REPORT.md',
  'docs/engineering-b/wo-0001/HANDOFF_TO_A.md',
  'docs/release/README.md',
  '.github/workflows/ci.yml',
  '.github/workflows/deploy-pages.yml',
] as const;

async function exists(path: string): Promise<boolean> {
  try {
    await access(join(repoRoot, path));
    return true;
  } catch {
    return false;
  }
}

describe('WO-0000B 모노레포 기준선', () => {
  it('요구 디렉터리·파일이 모두 존재한다', async () => {
    const missing: string[] = [];
    for (const path of REQUIRED_PATHS) {
      if (!(await exists(path))) missing.push(path);
    }
    expect(missing).toEqual([]);
  });

  it('루트가 npm workspaces 모노레포로 선언되어 있다', async () => {
    const manifest = JSON.parse(await readFile(join(repoRoot, 'package.json'), 'utf8')) as {
      type: string;
      workspaces: string[];
      engines: { node: string };
    };
    expect(manifest.type).toBe('module');
    expect(manifest.workspaces).toEqual(expect.arrayContaining(['packages/*', 'apps/*', 'adapters/*']));
    expect(manifest.engines.node).toContain('20');
  });

  it('패키지 매니저가 npm으로 고정되어 있다', async () => {
    expect(await exists('package-lock.json')).toBe(true);
    for (const forbidden of ['pnpm-lock.yaml', 'yarn.lock', 'bun.lockb']) {
      expect(await exists(forbidden), forbidden).toBe(false);
    }
  });

  it('모든 워크스페이스 package.json이 @pkpilot0026 스코프와 ESM을 쓴다', async () => {
    const workspaces = [
      'packages/contracts',
      'packages/core',
      'packages/opc',
      'packages/pptx',
      'packages/docx',
      'packages/xlsx',
      'apps/workbench',
    ];
    for (const workspace of workspaces) {
      const manifest = JSON.parse(await readFile(join(repoRoot, workspace, 'package.json'), 'utf8')) as {
        name: string;
        type: string;
        private: boolean;
      };
      expect(manifest.name, workspace).toMatch(/^@pkpilot0026\//);
      expect(manifest.type, workspace).toBe('module');
      expect(manifest.private, workspace).toBe(true);
    }
  });
});
