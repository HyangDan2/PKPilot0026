#!/usr/bin/env node
/**
 * C09 실행 증빙 캡처 — F7.
 *
 * 감사 F7: `c09-release-manifest-20261212.json`의 head 실행 SHA(b7b2d47)는 PR 브랜치 커밋이라
 * beta에 없었고(스쿼시 ca90f68), 검증기는 `--head`와 무관하게 작업 트리 매니페스트를 읽었다.
 * 즉 기록된 SHA와 실제로 읽은 파일이 달랐다.
 *
 * 이 스크립트는 "무엇을 읽고 무엇을 감사했는지"를 명령·exit code·stdout과 함께 남긴다:
 *  1. 저장소가 **깨끗한 전체 이력 checkout**인지 확인한다(얕은 클론이면 실패).
 *  2. `--ref <검증 ref> --audit <감사 ref>`로 검증기를 돌린다 — 매니페스트·문서·증빙을 그 ref의
 *     git 객체에서 읽는다.
 *  3. 같은 감사 ref로 `--worktree` 실행도 남긴다(작업 트리와 ref가 다르면 결과가 어떻게 갈리는지
 *     기록으로 남기기 위해서다).
 *  4. 제품 RC SHA(`source.commit`)와 감사한 원격 beta SHA를 **별도 필드**로 기록한다.
 *
 * 사용:
 *   node docs/engineering-a/wo-0006/tools/run-c09-evidence.mjs --audit origin/beta
 *   node docs/engineering-a/wo-0006/tools/run-c09-evidence.mjs --ref origin/beta --audit origin/beta
 *   node docs/engineering-a/wo-0006/tools/run-c09-evidence.mjs --audit origin/beta --out docs/engineering-a/wo-0006/evidence/c09-release-manifest.json
 */
import { execFileSync } from 'node:child_process';
import { mkdir, writeFile } from 'node:fs/promises';
import { dirname, join, resolve } from 'node:path';

const repoRoot = resolve(new URL('../../../../', import.meta.url).pathname);
const toolsDir = resolve(new URL('.', import.meta.url).pathname);

function parseArgs(argv) {
  const options = { audit: 'origin/beta', ref: null, out: null };
  for (let index = 0; index < argv.length; index += 1) {
    const arg = argv[index];
    if (arg === '--audit') options.audit = argv[++index];
    else if (arg === '--ref') options.ref = argv[++index];
    else if (arg === '--out') options.out = argv[++index];
    else if (arg.startsWith('--audit=')) options.audit = arg.slice('--audit='.length);
    else if (arg.startsWith('--ref=')) options.ref = arg.slice('--ref='.length);
    else if (arg.startsWith('--out=')) options.out = arg.slice('--out='.length);
  }
  options.ref ??= options.audit;
  return options;
}

function git(args) {
  try {
    return { ok: true, out: execFileSync('git', args, { cwd: repoRoot, encoding: 'utf8', stdio: ['ignore', 'pipe', 'pipe'] }).trim() };
  } catch (error) {
    return { ok: false, out: String(error?.stderr ?? error?.message ?? '').trim(), code: error?.status ?? 1 };
  }
}

function runVerifier({ ref, audit, worktree }) {
  const args = [join(toolsDir, 'verify-release-manifest.mjs')];
  if (worktree) args.push('--worktree');
  else args.push('--ref', ref);
  args.push('--audit', audit);
  const command = `node docs/engineering-a/wo-0006/tools/verify-release-manifest.mjs ${args.slice(1).join(' ')}`;
  try {
    const stdout = execFileSync(process.execPath, args, { cwd: repoRoot, encoding: 'utf8', stdio: ['ignore', 'pipe', 'pipe'] }).trim();
    return { command, exitCode: 0, stdout };
  } catch (error) {
    const stdout = `${String(error?.stdout ?? '')}\n${String(error?.stderr ?? '')}`.trim();
    return { command, exitCode: typeof error?.status === 'number' ? error.status : 1, stdout };
  }
}

const options = parseArgs(process.argv.slice(2));

/* 1. 깨끗한 전체 이력 checkout인가 */
const shallow = git(['rev-parse', '--is-shallow-repository']);
const isShallow = shallow.ok && shallow.out === 'true';
const dirty = git(['status', '--porcelain']);
const dirtyLines = dirty.ok ? dirty.out.split('\n').map((line) => line.trim()).filter(Boolean) : [];
const headSha = git(['rev-parse', 'HEAD']).out;
const auditedSha = git(['rev-parse', '--verify', `${options.audit}^{commit}`]);
const verifiedSha = git(['rev-parse', '--verify', `${options.ref}^{commit}`]);

if (isShallow) {
  console.error('전체 이력 checkout이 아니다(얕은 클론) — F7은 깨끗한 전체 이력 checkout에서만 기록한다.');
  process.exitCode = 1;
}
if (!auditedSha.ok) {
  console.error(`감사 ref를 해석할 수 없다: ${options.audit}`);
  process.exitCode = 1;
}
if (process.exitCode === 1) process.exit();

/* 2. 제품 RC SHA — 검증 ref의 매니페스트가 기술하는 커밋 */
const manifestAtRef = git(['show', `${options.ref}:docs/release/RELEASE_MANIFEST.json`]);
let productRcSha = null;
let releaseReady = null;
let guiExecution = null;
if (manifestAtRef.ok) {
  try {
    const manifest = JSON.parse(manifestAtRef.out);
    productRcSha = manifest?.source?.commit ?? null;
    releaseReady = manifest?.releaseReady ?? null;
    guiExecution = manifest?.desktop?.guiExecution ?? null;
  } catch {
    productRcSha = null;
  }
}

/* 3. 검증 실행 — 대상 ref만 읽는 실행과, 작업 트리 실행 */
const runs = [
  { id: 'ref', headRef: options.ref, headSha: verifiedSha.out, worktree: false, ...runVerifier({ ref: options.ref, audit: options.audit, worktree: false }) },
  { id: 'worktree', headRef: options.audit, headSha: headSha, worktree: true, ...runVerifier({ ref: options.ref, audit: options.audit, worktree: true }) },
];

const evidence = {
  kind: 'C09·C01~C13 원문 실행 기록 (F7)',
  workOrder: 'PO-PKP0026-WO-R10-HOTFIX-A-REV00',
  writtenBy: 'pickle-a',
  writtenAt: new Date().toISOString(),
  note: 'C09 PASS는 매니페스트가 기술한 제품 트리 커밋과 감사한 beta SHA의 출처 일치 판정일 뿐이며, G10 PASS도 릴리스 PASS도 아니다(GUI 증거가 없으면 G10은 PENDING_B, releaseReady=false). `ref` 실행은 매니페스트·문서·증빙을 그 ref의 git 객체에서 읽었고, `worktree` 실행은 같은 감사 ref로 작업 트리를 읽었다.',
  environment: {
    repository: repoRoot,
    gitFullHistory: !isShallow,
    isShallowRepository: isShallow,
    headSha,
    node: process.version,
    platform: `${process.platform}-${process.arch}`,
    dirtyAtRun: dirtyLines.length > 0,
    dirtyPaths: dirtyLines.slice(0, 20),
  },
  target: {
    productRcSha,
    verifiedRef: options.ref,
    verifiedRefSha: verifiedSha.out,
    auditedRef: options.audit,
    auditedBetaSha: auditedSha.out,
    releaseReady,
    guiExecution,
  },
  runs,
  verdict: {
    ref: runs[0].exitCode === 0 ? 'PASS' : 'FAIL',
    worktree: runs[1].exitCode === 0 ? 'PASS' : 'FAIL',
  },
};

const stamp = new Date().toISOString().slice(0, 10).replaceAll('-', '');
const outPath = options.out ? resolve(repoRoot, options.out) : join(repoRoot, `docs/engineering-a/wo-0006/evidence/c09-release-manifest-${stamp}.json`);
await mkdir(dirname(outPath), { recursive: true });
await writeFile(outPath, `${JSON.stringify(evidence, null, 2)}\n`, 'utf8');

console.log(`제품 RC SHA: ${productRcSha ?? '(없음)'}`);
console.log(`검증 ref: ${options.ref}@${verifiedSha.out.slice(0, 12)} · 감사 ref: ${options.audit}@${auditedSha.out.slice(0, 12)}`);
console.log(`깨끗한 전체 이력 checkout: ${!isShallow} · 작업 트리 변경: ${dirtyLines.length}건`);
for (const run of runs) console.log(`▶ ${run.id} — ${run.command} → exit ${run.exitCode}`);
console.log(`증빙: ${outPath}`);

process.exitCode = runs[0].exitCode;
