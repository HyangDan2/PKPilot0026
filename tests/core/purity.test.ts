import { readdir, readFile } from 'node:fs/promises';
import { dirname, join, relative, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

/**
 * 경계 검사 — `packages/*`는 Browser · Node · Tauri WebView 공용이므로
 * DOM과 Node.js API에 의존하지 않아야 한다. (Pickle A 합의 기준)
 *
 * 예외: `packages/xlsx/src/exceljs`는 Node 전용 드라이버이므로 검사에서 제외한다.
 */
const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, '../..');
const packagesDir = join(repoRoot, 'packages');

const SHARED_PACKAGES = ['contracts', 'core', 'opc', 'pptx', 'docx', 'xlsx'] as const;

const FORBIDDEN_PATTERNS: ReadonlyArray<{ label: string; pattern: RegExp }> = [
  { label: 'node: 프로토콜 import', pattern: /from\s+['"]node:/ },
  { label: 'Node 내장 모듈 import', pattern: /from\s+['"](fs|path|os|stream|buffer|crypto|url|util)['"]/ },
  { label: 'require()', pattern: /\brequire\s*\(/ },
  { label: 'DOM 전역(document)', pattern: /\bdocument\.(getElementById|querySelector|querySelectorAll|createElement|body|documentElement|addEventListener)/ },
  { label: 'DOM 전역(window)', pattern: /\bwindow\.(document|location|matchMedia|localStorage|addEventListener|setTimeout)/ },
  { label: 'DOM 전역(localStorage)', pattern: /\blocalStorage\b/ },
  { label: 'process 전역', pattern: /\bprocess\.(env|argv|cwd)\b/ },
  { label: 'Buffer 전역', pattern: /\bBuffer\.from\s*\(/ },
];

async function listSources(dir: string): Promise<string[]> {
  const entries = await readdir(dir, { withFileTypes: true });
  const files: string[] = [];
  for (const entry of entries) {
    const full = join(dir, entry.name);
    if (entry.isDirectory()) {
      if (entry.name === 'exceljs' || entry.name === 'dist' || entry.name === 'node_modules') continue;
      files.push(...(await listSources(full)));
    } else if (entry.name.endsWith('.ts')) {
      files.push(full);
    }
  }
  return files;
}

describe('패키지 경계 — DOM · Node.js 비의존', () => {
  it('공용 패키지 소스에 DOM/Node 전역이 없다', async () => {
    const violations: string[] = [];
    for (const pkg of SHARED_PACKAGES) {
      for (const file of await listSources(join(packagesDir, pkg, 'src'))) {
        const source = await readFile(file, 'utf8');
        for (const rule of FORBIDDEN_PATTERNS) {
          if (rule.pattern.test(source)) {
            violations.push(`${relative(repoRoot, file)} → ${rule.label}`);
          }
        }
      }
    }
    expect(violations).toEqual([]);
  });

  it('공용 tsconfig에 DOM 라이브러리가 없다', async () => {
    const base = JSON.parse(await readFile(join(repoRoot, 'tsconfig.base.json'), 'utf8')) as {
      compilerOptions: { lib: string[]; types: string[] };
    };
    expect(base.compilerOptions.lib).not.toContain('DOM');
    expect(base.compilerOptions.types).toEqual([]);
  });

  it('모든 패키지 tsconfig가 공용 base를 상속한다', async () => {
    for (const pkg of SHARED_PACKAGES) {
      const config = JSON.parse(await readFile(join(packagesDir, pkg, 'tsconfig.json'), 'utf8')) as {
        extends: string;
      };
      expect(config.extends, pkg).toBe('../../tsconfig.base.json');
    }
  });

  it('xlsx 드라이버는 Node 전용으로 분리되어 있다', async () => {
    const pureConfig = JSON.parse(await readFile(join(packagesDir, 'xlsx', 'tsconfig.json'), 'utf8')) as {
      exclude: string[];
    };
    expect(pureConfig.exclude).toContain('src/exceljs');
    const driver = await readFile(join(packagesDir, 'xlsx', 'src', 'exceljs', 'index.ts'), 'utf8');
    expect(driver).toMatch(/node:buffer/);
  });
});
