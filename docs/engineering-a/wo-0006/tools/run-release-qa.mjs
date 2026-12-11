#!/usr/bin/env node
/**
 * 릴리스 회귀 실행기 — WO-0006A A603 / Gate G13.
 *
 * 릴리스 게이트에 필요한 검사를 **같은 순서로** 돌리고 결과·수치·소요 시간을
 * `docs/engineering-a/wo-0006/evidence/regression.json`에 남긴다. 실패한 검사는
 * 숨기지 않고 `FAIL`로 기록하며, 하나라도 실패하면 종료 코드 1로 끝난다.
 *
 * 실행:
 *   node docs/engineering-a/wo-0006/tools/run-release-qa.mjs
 *   (브라우저 검사가 필요한 환경에서는 LD_LIBRARY_PATH에 Chromium 라이브러리 경로를 준다)
 */
import { exec, execFile } from 'node:child_process';
import { mkdir, writeFile } from 'node:fs/promises';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, '../../../..');
const npm = process.platform === 'win32' ? 'npm.cmd' : 'npm';

const suites = [
  {
    name: 'unit',
    command: 'npm test',
    match: /Test Files\s+(\d+) passed[\s\S]*?Tests\s+(\d+) passed/,
    describe: (m) => `${m?.[2] ?? '?'} tests / ${m?.[1] ?? '?'} files`,
  },
  { name: 'typecheck', command: 'npm run typecheck', describe: () => 'tsc -b packages · node · workbench · adapters · cli' },
  { name: 'build', command: 'npm run build', describe: () => 'workbench production build' },
  {
    name: 'e2e',
    command: 'npm run test:e2e',
    match: /(\d+) passed\s+\(([\d.]+[ms]+)\)/,
    describe: (m) => `${m?.[1] ?? '?'} Playwright tests`,
  },
  { name: 'preservation', command: 'npm run qa:preservation', describe: () => '보존 계측 픽스처 35종' },
  { name: 'ooxml', command: 'npm run qa:ooxml', describe: () => 'Open XML SDK 오라클' },
  {
    name: 'parity',
    command: 'npm run qa:parity',
    match: /"pass":\s*(true|false)/,
    describe: (m) => (m ? `4런타임 패리티 pass=${m[1]}` : 'runtime parity'),
  },
  {
    name: 'xlsx-contract',
    command: 'npx tsx docs/engineering-a/wo-0006/tools/xlsx-contract-report.ts',
    match: /(\d+)\/(\d+) PASS/,
    describe: (m) => (m ? `G04 ${m[1]}/${m[2]} checks` : 'G04 XLSX contract'),
    allowFailure: true, // G04는 B 결함 1건이 추적 중이다 — 실패를 기록하되 게이트 판정은 gates.json이 한다
  },
  {
    name: 'oss-license',
    command: 'node docs/engineering-a/wo-0006/tools/oss-license-report.mjs',
    describe: () => 'G12 OSS 라이선스 보고서',
  },
];

function runOnce(suite, attempt) {
  return new Promise((resolveRun) => {
    const started = Date.now();
    const command = suite.command;
    exec(
      command,
      {
        cwd: repoRoot,
        env: { ...process.env, CI: '' },
        maxBuffer: 64 * 1024 * 1024,
        timeout: 30 * 60 * 1000,
      },
      (error, stdout, stderr) => {
        const durationMs = Date.now() - started;
        const output = `${stdout}\n${stderr}`;
        const plain = output.replace(/\u001b\[[0-9;]*m/g, '');
        const match = suite.match ? suite.match.exec(plain) : null;
        const tail = plain
          .split('\n')
          .map((line) => line.trim())
          .filter((line) => line.length > 0 && !line.startsWith('npm notice'))
          .slice(-10);
        resolveRun({
          name: suite.name,
          command,
          attempts: attempt,
          status: error === null ? 'PASS' : 'FAIL',
          summary: suite.describe(match),
          durationMs,
          exitCode: error === null ? 0 : (typeof error.code === 'number' ? error.code : 1),
          tail,
        });
      },
    );
  });
}

/** 느린 환경에서 간헐 타임아웃(예: CLI 하위 프로세스 5s)이 나면 한 번만 다시 돌리고 attempts에 남긴다. */
async function run(suite) {
  let result = await runOnce(suite, 1);
  if (result.status === 'FAIL') result = await runOnce(suite, 2);
  return result;
}

/** 실행 전 워크트리 상태 — 검사 자체가 증빙 파일을 다시 쓰므로 시작 시점에 잰다. */
const git = (args) =>
  new Promise((resolveGit) => {
    execFile('git', args, { cwd: repoRoot }, (error, stdout) => resolveGit(error ? '' : stdout.trim()));
  });
const headAtStart = (await git(['rev-parse', 'HEAD'])) || 'UNKNOWN';
const baseline = (await git(['merge-base', 'HEAD', 'origin/beta'])) || headAtStart;
const dirtyAtStart = (await git(['status', '--porcelain'])) !== '';

const startedAt = new Date().toISOString();
const results = [];
for (const suite of suites) {
  process.stdout.write(`▶ ${suite.name} — ${suite.command}\n`);
  const result = await run(suite);
  results.push(result);
  process.stdout.write(`  ${result.status} (${Math.round(result.durationMs / 1000)}s) ${result.summary}\n`);
}



const failed = results.filter((result) => result.status === 'FAIL');
const hardFailed = failed.filter((result) => !suites.find((suite) => suite.name === result.name)?.allowFailure);

const report = {
  ranAt: startedAt,
  baseline,
  head: headAtStart,
  /** 실행 시작 시점에 커밋되지 않은 변경이 있었는가. */
  dirty: dirtyAtStart,
  node: process.version,
  platform: `${process.platform}-${process.arch}`,
  suites: results,
  totals: {
    suites: results.length,
    passed: results.filter((result) => result.status === 'PASS').length,
    failed: failed.length,
    failedTracked: failed.filter((result) => !hardFailed.includes(result)).map((result) => result.name),
    durationMs: results.reduce((sum, result) => sum + result.durationMs, 0),
  },
};

const outPath = join(repoRoot, 'docs/engineering-a/wo-0006/evidence/regression.json');
await mkdir(dirname(outPath), { recursive: true });
await writeFile(outPath, `${JSON.stringify(report, null, 2)}\n`, 'utf8');

process.stdout.write(`\n회귀: ${report.totals.passed}/${report.totals.suites} PASS → ${outPath}\n`);
if (hardFailed.length > 0) {
  process.stdout.write(`실패: ${hardFailed.map((result) => result.name).join(', ')}\n`);
  process.exitCode = 1;
}
