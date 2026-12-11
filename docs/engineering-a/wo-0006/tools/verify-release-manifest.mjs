#!/usr/bin/env node
/**
 * 릴리스 매니페스트 검증 CLI — `npm run qa:release-manifest`.
 *
 * `release-manifest-check.mjs`의 검사를 현재 워크트리에 대해 돌리고 결과를 출력한다.
 * FAIL이 하나라도 있으면 종료 코드 1 — CI·릴리스 절차에서 그대로 게이트로 쓸 수 있다.
 *
 *   node docs/engineering-a/wo-0006/tools/verify-release-manifest.mjs
 *   node docs/engineering-a/wo-0006/tools/verify-release-manifest.mjs --json
 *   node docs/engineering-a/wo-0006/tools/verify-release-manifest.mjs --head origin/beta
 */
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { checkReleaseManifest, formatChecks } from './release-manifest-check.mjs';

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, '../../../..');
const args = process.argv.slice(2);
const headRef = args.includes('--head') ? args[args.indexOf('--head') + 1] : 'HEAD';

const result = checkReleaseManifest({ repoRoot, headRef });

if (args.includes('--json')) {
  process.stdout.write(`${JSON.stringify({ ok: result.ok, headRef, checks: result.checks }, null, 2)}\n`);
} else {
  process.stdout.write(`${formatChecks(result.checks)}\n`);
  process.stdout.write(`매니페스트: ${result.manifestPath} · 기준 ref: ${headRef}\n`);
}

process.exitCode = result.ok ? 0 : 1;
