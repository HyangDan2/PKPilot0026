#!/usr/bin/env node
/**
 * 릴리스 매니페스트 검증 CLI — C01~C13.
 *
 * F7(WO-R10-HOTFIX-A): 기본값은 **작업 트리가 아니라 대상 ref의 git 객체**에서 매니페스트와
 * 문서·증빙을 읽는다. 깨끗한 전체 이력 checkout에서 `--ref origin/beta`로 돌리면 작업 트리가
 * 그 ref와 달라도 판정이 흔들리지 않고, 기록에는 "무엇을 읽었는지"와 "무엇을 감사했는지"가
 * 따로 남는다(제품 RC SHA ≠ 감사한 원격 beta SHA).
 *
 * 사용:
 *   node docs/engineering-a/wo-0006/tools/verify-release-manifest.mjs                    # HEAD의 git 객체
 *   node docs/engineering-a/wo-0006/tools/verify-release-manifest.mjs --ref origin/beta --audit origin/beta
 *   node docs/engineering-a/wo-0006/tools/verify-release-manifest.mjs --worktree --audit origin/beta
 *   node docs/engineering-a/wo-0006/tools/verify-release-manifest.mjs --json
 *
 * 종료 코드: 0 = FAIL 없음, 1 = FAIL 있음.
 */
import { resolve } from 'node:path';

import { checkReleaseManifest, formatChecks } from './release-manifest-check.mjs';

const repoRoot = resolve(new URL('../../../../', import.meta.url).pathname);

function parseArgs(argv) {
  const options = { ref: 'HEAD', audit: null, worktree: false, json: false };
  for (let index = 0; index < argv.length; index += 1) {
    const arg = argv[index];
    if (arg === '--worktree') options.worktree = true;
    else if (arg === '--json') options.json = true;
    else if (arg === '--ref') options.ref = argv[++index];
    else if (arg === '--audit') options.audit = argv[++index];
    else if (arg === '--head') options.audit = argv[++index]; // 이전 이름 — 같은 뜻(감사 기준 ref)
    else if (arg.startsWith('--ref=')) options.ref = arg.slice('--ref='.length);
    else if (arg.startsWith('--audit=')) options.audit = arg.slice('--audit='.length);
    else if (arg.startsWith('--head=')) options.audit = arg.slice('--head='.length);
  }
  return options;
}

const options = parseArgs(process.argv.slice(2));
const ref = options.worktree ? null : options.ref;
const auditRef = options.audit ?? ref ?? 'HEAD';

const result = checkReleaseManifest({ repoRoot, ref, auditRef });

if (options.json) {
  process.stdout.write(`${JSON.stringify({ ok: result.ok, checks: result.checks, manifestSource: result.manifestSource, audit: result.audit }, null, 2)}\n`);
} else {
  process.stdout.write(`${formatChecks(result.checks, { manifestPath: result.manifestPath, manifestSource: result.manifestSource, audit: result.audit })}\n`);
}

process.exitCode = result.ok ? 0 : 1;
