/**
 * 패리티 프로세스 호스트 — 테스트가 `node --import tsx`로 띄우는 **별도 프로세스** 런타임.
 *
 * 브라우저 Web Worker와 같은 조건은 아니지만, 엔진이 프로세스·전역 상태 분기 없이 같은
 * 결과를 내는지 확인하는 최소 런타임이다. 실제 Chromium page/Worker/Workbench 검증은
 * `docs/engineering-a/wo-0005/tools/parity-harness.mjs`가 수행하고 증거 JSON을 남긴다.
 *
 * 실행: node --import tsx tests/core/parity/worker-host.ts '<json payload>'
 * 출력: {"ok":true,"observations":[…]} (한 줄 JSON)
 */
import { readFile } from 'node:fs/promises';
import { join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import type { ParityScenario } from '@pkpilot0026/core';

import { runScenario } from './engine-parity.js';

const repoRoot = resolve(fileURLToPath(new URL('../../..', import.meta.url)));

async function main(): Promise<void> {
  const payload = process.argv[2];
  if (payload === undefined) throw new Error('payload가 필요하다');
  const parsed = JSON.parse(payload) as { scenarios: ParityScenario[]; fixturePaths: Record<string, string>; runner: string };
  const fixtures: Record<string, string> = {};
  for (const [format, relative] of Object.entries(parsed.fixturePaths)) {
    fixtures[format] = (await readFile(join(repoRoot, relative))).toString('base64');
  }
  const observations = await runScenario(parsed.scenarios, fixtures, parsed.runner, ['process']);
  process.stdout.write(`${JSON.stringify({ ok: true, observations })}\n`);
}

main().catch((error: unknown) => {
  process.stdout.write(`${JSON.stringify({ ok: false, message: error instanceof Error ? (error.stack ?? error.message) : String(error) })}\n`);
  process.exit(1);
});
