import { existsSync } from 'node:fs';
import { readdir, readFile } from 'node:fs/promises';
import { join, relative, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

/**
 * 오프라인 보증 — 브라우저 XLSX 엔진과 워크벤치는 파일을 외부로 보내지 않는다.
 * (B102 "외부 서버 업로드 0건"·B107). 네트워크 API가 소스에 없음을 정적으로 확인한다.
 */
const repoRoot = resolve(fileURLToPath(new URL('../..', import.meta.url)));

const SOURCE_DIRS = ['packages/xlsx/src', 'apps/workbench/src'] as const;

const FORBIDDEN_NETWORK: ReadonlyArray<{ label: string; pattern: RegExp }> = [
  { label: 'fetch()', pattern: /\bfetch\s*\(/ },
  { label: 'XMLHttpRequest', pattern: /\bXMLHttpRequest\b/ },
  { label: 'WebSocket', pattern: /\bWebSocket\b/ },
  { label: 'EventSource', pattern: /\bEventSource\b/ },
  { label: 'sendBeacon', pattern: /\bsendBeacon\b/ },
  { label: 'importScripts', pattern: /\bimportScripts\b/ },
  { label: 'navigator.serviceWorker', pattern: /\bserviceWorker\b/ },
];

/**
 * 예외는 이 두 파일뿐이다 — 서버 배포 빌드의 에이전트 연결(같은 주소의 백엔드로만 보낸다).
 * 공개 빌드(GitHub Pages)·데스크톱의 진입점에서는 닿지 않으며, 아래 시험이 그것을 확인한다.
 */
const AGENT_CONNECTION: readonly string[] = [
  'apps/workbench/src/agent/link.ts → fetch()',
  'apps/workbench/src/agent/transport.ts → WebSocket',
];

async function listSources(dir: string): Promise<string[]> {
  const entries = await readdir(dir, { withFileTypes: true });
  const files: string[] = [];
  for (const entry of entries) {
    const full = join(dir, entry.name);
    if (entry.isDirectory()) {
      if (entry.name === 'node_modules' || entry.name === 'dist') continue;
      files.push(...(await listSources(full)));
    } else if (/\.(ts|tsx)$/.test(entry.name)) {
      files.push(full);
    }
  }
  return files;
}

describe('외부 전송 0건 — 네트워크 API 부재', () => {
  it('엔진·워크벤치 소스에 네트워크 호출이 없다', async () => {
    const violations: string[] = [];
    for (const dir of SOURCE_DIRS) {
      for (const file of await listSources(join(repoRoot, dir))) {
        const source = await readFile(file, 'utf8');
        for (const rule of FORBIDDEN_NETWORK) {
          if (rule.pattern.test(source)) violations.push(`${relative(repoRoot, file)} → ${rule.label}`);
        }
      }
    }
    expect(violations.sort()).toEqual(AGENT_CONNECTION);
  });

  it('공개 빌드의 진입점에서 에이전트 코드에 닿지 않는다', async () => {
    const html = await readFile(join(repoRoot, 'apps/workbench/index.html'), 'utf8');
    expect(html).toContain('src="/src/main.tsx"');
    const seen = new Set<string>();
    const visit = async (file: string): Promise<void> => {
      if (seen.has(file)) return;
      seen.add(file);
      const source = await readFile(file, 'utf8');
      for (const match of source.matchAll(/(?:from\s+|import\s*\(\s*|import\s+|new URL\(\s*)['"](\.[^'"]+)['"]/g)) {
        const target = resolve(file, '..', match[1]!);
        for (const candidate of [target, `${target}.ts`, `${target}.tsx`, join(target, 'index.ts')]) {
          if (/\.tsx?$/.test(candidate) && existsSync(candidate)) await visit(candidate);
        }
      }
    };
    await visit(join(repoRoot, 'apps/workbench/src/main.tsx'));
    const reached = [...seen].map((file) => relative(repoRoot, file));
    expect(reached).toContain('apps/workbench/src/App.tsx');
    expect(reached.length).toBeGreaterThan(50);
    expect(reached.filter((file) => file.startsWith('apps/workbench/src/agent/') || file.endsWith('main-server.tsx'))).toEqual([]);
  });

  it('워크벤치 HTML이 외부 스크립트·폰트를 불러오지 않는다', async () => {
    const html = await readFile(join(repoRoot, 'apps/workbench/index.html'), 'utf8');
    expect(html).not.toMatch(/<script[^>]+src=["']https?:/i);
    expect(html).not.toMatch(/<link[^>]+href=["']https?:/i);
  });

  it('엔진은 Node API 없이 동작한다(purity 규약 유지)', async () => {
    const violations: string[] = [];
    for (const file of await listSources(join(repoRoot, 'packages/xlsx/src/browser'))) {
      const source = await readFile(file, 'utf8');
      for (const pattern of [/from\s+['"]node:/, /\bBuffer\s*\./, /\brequire\s*\(/]) {
        if (pattern.test(source)) violations.push(relative(repoRoot, file));
      }
    }
    expect(violations).toEqual([]);
  });
});
