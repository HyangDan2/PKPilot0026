/**
 * 릴리스 매니페스트 자체 점검 — MUSE-QF-20261212-002(F06) 재발 방지 장치.
 *
 * F06의 실패는 "매니페스트가 기술하는 제품 트리"와 "실제 beta 제품 트리"가 갈라진 것이다
 * (`source.commit` = deb0aa0, 실제 baseline = dc4533e). 사람이 눈으로 잡는 대신, 기계가
 * 아래 불변식을 검사한다:
 *
 *  1. source.commit = source.betaHead = source.verifiedHead  (같은 커밋을 가리킨다)
 *  2. verification.head = source.commit, verification.dirty = false  (그 커밋에서 회귀를 실제로 돌렸다)
 *  3. source.commit..HEAD 사이에 **제품 경로 변경이 없다**  (뒤따르는 커밋은 문서 전용이다)
 *  4. 문서 해시·게이트 요약·함수 수·desktop 커버리지가 파일과 일치한다
 *
 * git을 못 쓰는 환경(얕은 클론·아카이브)에서는 git 항목만 SKIP하고 나머지는 그대로 검사한다.
 * 생성기(`build-release-docs.ts`)가 산출 직후 이 검사를 스스로 돌리므로, SHA를 손으로
 * 채우다 낡은 기록을 내보내는 경로가 막힌다.
 *
 * 사용: `node docs/engineering-a/wo-0006/tools/verify-release-manifest.mjs [--json]`
 */
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

/** 제품 경로 — 이 목록 아래가 바뀌면 매니페스트가 기술하는 트리가 달라진 것이다. */
export const PRODUCT_PATHS = [
  'packages',
  'apps',
  'adapters',
  'tests',
  'scripts',
  'fixtures',
  'package.json',
  'package-lock.json',
  'tsconfig.base.json',
  'playwright.config.ts',
  'vitest.config.ts',
];

const VERDICTS = ['PASS', 'PENDING_B', 'UNVERIFIED', 'FAIL'];
const SHA = /^[0-9a-f]{40}$/;
const PENDING = /^PENDING[A-Z_]*$/;

function git(repoRoot, args) {
  try {
    return { ok: true, out: execFileSync('git', args, { cwd: repoRoot, encoding: 'utf8', stdio: ['ignore', 'pipe', 'pipe'] }).trim() };
  } catch (error) {
    return { ok: false, out: String(error?.stderr ?? error?.message ?? '').trim() };
  }
}

function sha256File(path) {
  return createHash('sha256').update(readFileSync(path)).digest('hex');
}

function readJson(path) {
  if (!existsSync(path)) return null;
  try {
    return JSON.parse(readFileSync(path, 'utf8'));
  } catch {
    return null;
  }
}

/**
 * @param {{ repoRoot: string, manifest?: unknown, headRef?: string }} options
 * @returns {{ ok: boolean, checks: Array<{ id: string, title: string, status: 'PASS'|'FAIL'|'SKIP', detail: string }>, manifestPath: string }}
 */
export function checkReleaseManifest({ repoRoot, manifest: given, headRef = 'HEAD' }) {
  const manifestPath = join(repoRoot, 'docs/release/RELEASE_MANIFEST.json');
  const manifest = given ?? readJson(manifestPath);
  const checks = [];
  const add = (id, title, status, detail) => checks.push({ id, title, status, detail });

  if (manifest === null) {
    add('C00', '매니페스트 파일을 읽는다', 'FAIL', 'docs/release/RELEASE_MANIFEST.json 없음 또는 JSON 파싱 실패');
    return { ok: false, checks, manifestPath };
  }

  const source = manifest.source ?? {};
  const commit = String(source.commit ?? '');
  const betaHead = String(source.betaHead ?? '');
  const verifiedHead = String(source.verifiedHead ?? '');
  const verification = manifest.verification ?? {};
  const pinned = SHA.test(commit);

  /* C01 — source 3종 SHA가 같은 커밋을 가리킨다 */
  if (!pinned) {
    const ok = PENDING.test(commit);
    add('C01', 'source.commit = source.betaHead = source.verifiedHead', ok ? 'SKIP' : 'FAIL',
      ok ? `아직 커밋 미고정(${commit}) — 머지 커밋 고정 전 상태` : `source.commit 형식 위반: ${JSON.stringify(commit)}`);
  } else {
    const same = commit === betaHead && commit === verifiedHead;
    add('C01', 'source.commit = source.betaHead = source.verifiedHead', same ? 'PASS' : 'FAIL',
      same ? commit : `commit=${commit} · betaHead=${betaHead} · verifiedHead=${verifiedHead}`);
  }

  /* C02 — 회귀 증빙이 그 커밋에서 실행됐다 */
  if (!pinned) {
    add('C02', 'verification.head = source.commit · dirty=false', 'SKIP', commit ? '매니페스트 SHA 미고정' : 'SHA 없음');
  } else {
    const head = String(verification.head ?? '');
    const ok = head === commit && verification.dirty === false;
    add('C02', 'verification.head = source.commit · dirty=false', ok ? 'PASS' : 'FAIL',
      ok ? `${head} (dirty=false)` : `verification.head=${head || '없음'} · dirty=${String(verification.dirty)} · source.commit=${commit}`);
  }

  /* C03 — 게이트 요약이 gates[]와 일치한다 */
  {
    const gates = Array.isArray(manifest.gates) ? manifest.gates : [];
    const summary = manifest.gateSummary ?? {};
    const counted = {
      pass: gates.filter((g) => g.verdict === 'PASS').length,
      pendingB: gates.filter((g) => g.verdict === 'PENDING_B').length,
      unverified: gates.filter((g) => g.verdict === 'UNVERIFIED').length,
      fail: gates.filter((g) => g.verdict === 'FAIL').length,
      total: gates.length,
    };
    const ok = ['pass', 'pendingB', 'unverified', 'fail', 'total'].every((key) => summary[key] === counted[key]);
    add('C03', 'gateSummary = gates[] 집계', ok ? 'PASS' : 'FAIL', ok ? JSON.stringify(counted) : `기록 ${JSON.stringify(summary)} ≠ 집계 ${JSON.stringify(counted)}`);
  }

  /* C04 — G01~G15가 모두 있고 판정값이 enum 안이다 */
  {
    const gates = Array.isArray(manifest.gates) ? manifest.gates : [];
    const ids = gates.map((gate) => gate.id);
    const missing = Array.from({ length: 15 }, (_, index) => `G${String(index + 1).padStart(2, '0')}`).filter((id) => !ids.includes(id));
    const badVerdict = gates.filter((gate) => !VERDICTS.includes(gate.verdict)).map((gate) => `${gate.id}:${gate.verdict}`);
    const ok = missing.length === 0 && badVerdict.length === 0;
    add('C04', 'G01~G15 존재 · 판정 enum', ok ? 'PASS' : 'FAIL', ok ? `${gates.length}개 게이트` : `누락 ${missing.join(',') || '없음'} · 위반 ${badVerdict.join(',') || '없음'}`);
  }

  /* C05 — 문서 해시가 실제 파일과 같다 */
  {
    const docs = Array.isArray(manifest.documents) ? manifest.documents : [];
    const problems = [];
    for (const doc of docs) {
      const path = join(repoRoot, doc.path);
      if (!existsSync(path)) {
        problems.push(`${doc.path}: 없음`);
        continue;
      }
      if (doc.sha256 !== null) {
        const live = sha256File(path);
        if (live !== doc.sha256) problems.push(`${doc.path}: ${String(doc.sha256).slice(0, 12)}… ≠ ${live.slice(0, 12)}…`);
      }
    }
    add('C05', '문서 sha256 = 실제 파일', problems.length === 0 ? 'PASS' : 'FAIL', problems.length === 0 ? `${docs.length}건 일치` : problems.join(' · '));
  }

  /* C06 — 함수 수가 동결 계약과 같다 */
  {
    const counts = manifest.functions?.counts ?? {};
    const ok = counts.pptx === 40 && counts.docx === 34 && counts.xlsx === 3 && counts.total === 77;
    add('C06', '함수 40·34·3 = 77', ok ? 'PASS' : 'FAIL', JSON.stringify(counts));
  }

  /* C07 — desktop(wo-0005b) 작업이 매니페스트에 실려 있다 */
  {
    const desktop = manifest.desktop;
    if (!desktop) {
      add('C07', 'desktop 커버리지(패키징·패리티·GUI 상태)', 'FAIL', 'desktop 블록 없음 — 데스크톱 작업이 릴리스 기록에서 빠진다');
    } else {
      const evidencePaths = [
        ...(desktop.packaging?.windows?.evidence ? [desktop.packaging.windows.evidence] : []),
        ...(desktop.packaging?.macos?.evidence ? [desktop.packaging.macos.evidence] : []),
        ...(Array.isArray(desktop.fileAccessParity?.evidence) ? desktop.fileAccessParity.evidence : []),
      ];
      const missing = evidencePaths.filter((path) => !existsSync(join(repoRoot, path)));
      const gui = desktop.guiExecution;
      const g10 = (manifest.gates ?? []).find((gate) => gate.id === 'G10');
      const guiHonest = gui === 'RUN' ? g10?.verdict === 'PASS' : g10?.verdict === 'PENDING_B';
      const ok = missing.length === 0 && ['RUN', 'NOT_RUN'].includes(gui) && guiHonest && desktop.packaging?.windows?.status === 'BUILT' && desktop.packaging?.macos?.status === 'BUILT';
      add('C07', 'desktop 커버리지(패키징·패리티·GUI 상태)', ok ? 'PASS' : 'FAIL',
        ok
          ? `Win/macOS BUILT · 패리티 ${desktop.fileAccessParity?.comparisons ?? '?'}건 · GUI ${gui} → G10 ${g10?.verdict}`
          : `증빙 누락 ${missing.join(',') || '없음'} · GUI ${gui} → G10 ${g10?.verdict}`);
    }
  }

  /* C08/C09 — git: 기술한 커밋이 실제로 존재하고(조상), 그 뒤 제품 경로가 안 바뀌었다 */
  if (!pinned) {
    add('C08', '기술 커밋이 HEAD의 조상', 'SKIP', 'SHA 미고정');
    add('C09', '기술 커밋 이후 제품 경로 무변경', 'SKIP', 'SHA 미고정');
  } else {
    let gitUsable = true;
    const exists = git(repoRoot, ['cat-file', '-e', `${commit}^{commit}`]);
    if (!exists.ok) {
      gitUsable = false;
      add('C08', '기술 커밋이 HEAD의 조상', 'SKIP', `로컬에 ${commit.slice(0, 12)}가 없다(얕은 클론·아카이브) — git 검사 생략`);
    } else {
      const ancestor = git(repoRoot, ['merge-base', '--is-ancestor', commit, headRef]);
      add('C08', '기술 커밋이 HEAD의 조상', ancestor.ok ? 'PASS' : 'FAIL', ancestor.ok ? `${commit.slice(0, 12)} ⊆ ${headRef}` : `${commit.slice(0, 12)}가 ${headRef}의 조상이 아니다`);
    }

    if (!gitUsable) {
      add('C09', '기술 커밋 이후 제품 경로 무변경', 'SKIP', 'git 검사 생략');
    } else {
      const diff = git(repoRoot, ['diff', '--name-only', `${commit}..${headRef}`, '--', ...PRODUCT_PATHS]);
      if (!diff.ok) {
        add('C09', '기술 커밋 이후 제품 경로 무변경', 'FAIL', `git diff 실패: ${diff.out.slice(0, 200)}`);
      } else {
        const changed = diff.out.split('\n').map((line) => line.trim()).filter(Boolean);
        add('C09', '기술 커밋 이후 제품 경로 무변경', changed.length === 0 ? 'PASS' : 'FAIL',
          changed.length === 0 ? `${commit.slice(0, 12)}..${headRef} 제품 경로 변경 0` : `제품 경로가 바뀌었다(매니페스트 재생성 필요): ${changed.slice(0, 10).join(', ')}${changed.length > 10 ? ` 외 ${changed.length - 10}` : ''}`);
      }
    }
  }

  return { ok: checks.every((check) => check.status !== 'FAIL'), checks, manifestPath };
}

export function formatChecks(checks) {
  const lines = checks.map((check) => `${check.status === 'PASS' ? '✓' : check.status === 'SKIP' ? '·' : '✗'} ${check.id} ${check.title} — ${check.detail}`);
  const failed = checks.filter((check) => check.status === 'FAIL').length;
  const skipped = checks.filter((check) => check.status === 'SKIP').length;
  lines.push('');
  lines.push(`릴리스 매니페스트 점검: ${checks.length - failed - skipped}/${checks.length} PASS · SKIP ${skipped} · FAIL ${failed} → ${failed === 0 ? 'PASS' : 'FAIL'}`);
  return lines.join('\n');
}
