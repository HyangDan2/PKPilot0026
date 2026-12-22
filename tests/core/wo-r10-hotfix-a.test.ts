/**
 * WO-R10-HOTFIX-A (PO-PKP0026-WO-R10-HOTFIX-A-REV00) — F5~F8 릴리스 증빙 교정 회귀.
 *
 * 여기서 고정하는 것(감사 CLAUDE-DUET-QA-AUDIT-20261213-001 §5):
 *  F5  후보·설치본이 **하나의 출처**(evidence/release-candidate.json)에서 매니페스트와 PO UAT
 *      인계서로 흘러간다. 이전 후보·설치본 누락·digest 불일치는 검증기가 거부한다.
 *  F6  GUI 증빙은 파일 존재가 아니라 **내용**으로 판정한다. 빈 파일·낡은 SHA·틀린 해시·
 *      시나리오 누락은 BLOCKED(차단), 실기 FAIL은 FAIL로 보존, 전부 입증돼야 PASS.
 *  F7  검증기는 대상 ref의 git 객체에서 매니페스트·문서를 읽고(작업 트리와 달라도 흔들리지 않음),
 *      제품 RC SHA와 감사한 beta SHA를 따로 기록한다.
 *  F8  엔진 불변 증거와 Workbench 결과를 분리한다. Workbench 결과는 이월 금지, 엔진 이월은
 *      원본 SHA와 경로 불변 근거(git diff 0줄)가 있어야 한다.
 *
 * 이 테스트는 저장소의 실제 증빙과, 임시 디렉터리에 만든 가짜 증빙을 함께 쓴다. 실기 Windows/macOS
 * GUI 실행은 이 환경에 없다 — NOT RUN으로 남기고 PASS로 만들지 않는다.
 */
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import {
  HANDOFF_BEGIN,
  HANDOFF_END,
  HANDOFF_PATH,
  checkReleaseManifest,
  extractCandidateBlock,
  makeReader,
} from '../../docs/engineering-a/wo-0006/tools/release-manifest-check.mjs';
import { guiExecutionOf, g10VerdictOf, validateGuiEvidence } from '../../docs/engineering-a/wo-0006/tools/gui-evidence.mjs';
import { renderCandidateBlock, validateCandidate } from '../../docs/engineering-a/wo-0006/tools/release-candidate.mjs';
import { validateCarryOver } from '../../docs/engineering-a/wo-0006/tools/carry-over-check.mjs';

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, '../..');

const CANDIDATE_PATH = 'docs/engineering-a/wo-0006/evidence/release-candidate.json';
const HANDOFF_ABS = join(repoRoot, HANDOFF_PATH);
const manifest = JSON.parse(readFileSync(join(repoRoot, 'docs/release/RELEASE_MANIFEST.json'), 'utf8')) as any;
const candidateFile = JSON.parse(readFileSync(join(repoRoot, CANDIDATE_PATH), 'utf8')) as any;
const verificationFile = JSON.parse(
  readFileSync(join(repoRoot, 'docs/engineering-a/wo-0006/evidence/release-verification.json'), 'utf8'),
) as any;

const clone = <T>(value: T): T => JSON.parse(JSON.stringify(value));

function worktreeReader() {
  return {
    exists: (path: string) => existsSync(join(repoRoot, path)),
    text: (path: string) => readFileSync(join(repoRoot, path), 'utf8'),
    sha256: (path: string) => createSha(readFileSync(join(repoRoot, path))),
    size: (path: string) => readFileSync(join(repoRoot, path)).length,
  };
}

function createSha(bytes: Uint8Array | string): string {
  return createHash('sha256').update(bytes).digest('hex');
}

/** 임시 디렉터리에 파일들을 만들고 그 위의 reader를 준다. */
function fixture(files: Record<string, string | Uint8Array>) {
  const root = mkdtempSync(join(tmpdir(), 'pkp26-wo-r10-a-'));
  for (const [path, contents] of Object.entries(files)) {
    const target = join(root, path);
    mkdirSync(dirname(target), { recursive: true });
    writeFileSync(target, contents);
  }
  return {
    root,
    reader: {
      exists: (path: string) => existsSync(join(root, path)),
      text: (path: string) => readFileSync(join(root, path), 'utf8'),
      sha256: (path: string) => createSha(readFileSync(join(root, path))),
      size: (path: string) => readFileSync(join(root, path)).length,
    },
  };
}

const windowsInstaller = candidateFile.installers.find((installer: any) => installer.os === 'windows' && installer.format === 'msi');
const macosInstaller = candidateFile.installers.find((installer: any) => installer.os === 'macos' && installer.format === 'dmg');

/** 정상 GUI 증빙 1건 — 후보 SHA·설치본 해시·플랫폼·시나리오·증거가 모두 맞다. */
function validGuiRun(overrides: Record<string, unknown> = {}) {
  return {
    schemaVersion: 1,
    candidateSha: candidateFile.candidate.sourceSha,
    installer: { filename: windowsInstaller.filename, sha256: windowsInstaller.sha256 },
    platform: { os: 'windows', version: '11 23H2', arch: 'x64', webview: 'WebView2 130', session: 'gui' },
    executedAt: '2026-12-14T01:00:00Z',
    executedBy: 'PO (Windows x64 실기)',
    scenarios: ['3-1', '3-2', '3-3', '3-4', '3-5', '3-6', '4-a', '4-b', '4-c', '5'].map((id) => ({
      id,
      verdict: 'PASS',
      evidence: ['evidence/shot.png'],
      note: '',
    })),
    ...overrides,
  };
}

/** macOS arm64 실행 1건 — 출시 대상 두 번째 OS. */
function validMacosGuiRun(overrides: Record<string, unknown> = {}) {
  return {
    ...validGuiRun(),
    installer: { filename: macosInstaller.filename, sha256: macosInstaller.sha256 },
    platform: { os: 'macos', version: '14.5', arch: 'arm64', session: 'gui' },
    executedBy: 'PO (macOS arm64 실기)',
    ...overrides,
  };
}

/** 출시 대상 양쪽이 모두 PASS인 증빙 파일 내용. */
function validGuiEvidenceText() {
  return JSON.stringify({ schemaVersion: 1, runs: [validGuiRun(), validMacosGuiRun()] });
}

const pngBytes = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 1, 2, 3, 4]);

/** 후보 라벨에서 RC 표기(R1.0-RC5)만 읽는다 — 매니페스트 releaseCandidate와 같은 형식. */
const RC_PATTERN = /R\d+\.\d+-RC\d+/;
const rcOf = (label: unknown): string => String(label ?? '').match(RC_PATTERN)?.[0] ?? '';

/**
 * 주어진 RC 표기와 **반드시 다른** RC 표기를 만든다 — 같은 계열에서 RC 번호를 올린다.
 * 불일치 케이스에 리터럴을 박으면 후보가 그 라벨로 넘어가는 순간 불일치가 일치가 되어 검증이 사라진다(PR #60 리뷰).
 */
function rcLabelDifferentFrom(label: string): string {
  const current = rcOf(label);
  const match = current.match(/^(R\d+\.\d+)-RC(\d+)$/);
  if (!match) throw new Error(`RC 표기를 읽을 수 없다: ${JSON.stringify(label)}`);
  const series = match[1];
  let next = Number(match[2]) + 1;
  while (`${series}-RC${next}` === current) next += 1;
  return `${series}-RC${next}`;
}

/** 후보 라벨과 매니페스트 최상단 releaseCandidate만 바꾼 매니페스트로 C10을 다시 판정한다. */
function c10WithReleaseCandidate(candidateLabel: string, releaseCandidate: string) {
  const fixtureManifest = clone(manifest);
  fixtureManifest.candidate.candidate.label = candidateLabel;
  fixtureManifest.releaseCandidate = releaseCandidate;
  return checkReleaseManifest({ repoRoot, manifest: fixtureManifest, ref: null, auditRef: 'HEAD' })
    .checks.find((check) => check.id === 'C10');
}

/* ──────────────────────────────────────────────────────────────────── */
/* F5 — 후보·설치본 단일 출처                                            */
/* ──────────────────────────────────────────────────────────────────── */

describe('F5 — 후보·설치본 단일 출처', () => {
  it('실제 후보 파일: 후보 SHA·CI run·설치본 4종이 CI 증빙 스냅샷과 일치한다', () => {
    const result = validateCandidate(candidateFile, { reader: worktreeReader() });
    const failed = result.checks.filter((check) => check.status === 'FAIL');
    expect(failed, failed.map((check) => `${check.id} ${check.detail}`).join(' | ')).toHaveLength(0);
    expect(result.checks.find((check) => check.id === 'F5-03')?.status).toBe('PASS');
    expect(result.checks.find((check) => check.id === 'F5-06')?.status).toBe('PASS');
  });

  it('매니페스트 최상단 releaseCandidate가 후보 단일 출처의 RC 표기를 따른다', () => {
    // 계약 동결 시점 표기(RC1)는 contract/inventory의 이력으로만 남고, 릴리스 후보 표기는 후보 파일에서 파생된다.
    // 후보 라벨의 RC 표기를 리터럴로 박지 않는다 — 후보를 새로 고정할 때마다 이 테스트가 낡는다(RC5 PIN에서 확인).
    const candidateRc = String(candidateFile.candidate.label).match(/R\d+\.\d+-RC\d+/)?.[0] ?? '';
    expect(candidateRc, '후보 라벨에서 RC 표기를 읽는다').not.toBe('');
    expect(manifest.releaseCandidate).toBe(candidateRc);
    expect(candidateFile.candidate.label).toContain(candidateRc);
    expect(manifest.contract.freeze).toBe('rc-frozen');
  });

  it('최상단 releaseCandidate가 후보와 다르면 C10이 거부한다(현재 라벨과 반드시 다른 값)', () => {
    const candidateRc = rcOf(candidateFile.candidate.label);
    expect(candidateRc, '후보 라벨에서 RC 표기를 읽는다').not.toBe('');
    // RC1 같은 고정 리터럴이 아니라 현재 후보 라벨에서 파생한, 절대 같을 수 없는 값으로 검사한다.
    const different = rcLabelDifferentFrom(candidateFile.candidate.label);
    expect(different).not.toBe(candidateRc);

    const stale = clone(manifest);
    stale.releaseCandidate = different;
    const result = checkReleaseManifest({ repoRoot, manifest: stale, ref: null, auditRef: 'HEAD' });
    const c10 = result.checks.find((check) => check.id === 'C10');
    expect(c10?.status).toBe('FAIL');
    expect(c10?.detail).toContain('releaseCandidate');
    expect(c10?.detail, '불일치 값이 그대로 남는다').toContain(`releaseCandidate(${JSON.stringify(different)})`);
    expect(c10?.detail, '후보 라벨의 RC와 비교한다').toContain(`후보 label RC(${candidateRc})`);
  });

  it('서로 다른 두 후보 라벨에서 releaseCandidate 일치/불일치 규칙이 같게 성립한다', () => {
    // 라벨 하나에만 맞춘 검증은 다른 라벨에서 불일치를 놓칠 수 있다 — 두 라벨 × (정상·불일치)를 모두 확인한다.
    // 두 번째 라벨은 실제 후보로 쓰이지 않는 계열(R2.3-RC12)이라, 후보를 다시 고정해도 이 테스트가 낡지 않는다.
    const labels = [String(candidateFile.candidate.label), 'R2.3-RC12 (두 번째 후보 라벨)'];
    const seenRc = new Set<string>();

    for (const label of labels) {
      const rc = rcOf(label);
      expect(rc, `${label}에서 RC 표기를 읽는다`).not.toBe('');
      seenRc.add(rc);

      // 정상: 매니페스트 releaseCandidate가 후보 라벨의 RC와 같으면 불일치로 거부하지 않는다
      const matched = c10WithReleaseCandidate(label, rc);
      expect(matched?.detail ?? '', `${label} 정상 케이스`).not.toContain('releaseCandidate(');

      // 불일치: 후보 라벨과 반드시 다른 RC를 넣으면 C10 FAIL, 두 값이 상세에 남는다
      const different = rcLabelDifferentFrom(label);
      expect(different, `${label} 불일치 값은 현재 라벨과 달라야 한다`).not.toBe(rc);
      const mismatched = c10WithReleaseCandidate(label, different);
      expect(mismatched?.status, `${label} 불일치 케이스`).toBe('FAIL');
      expect(mismatched?.detail ?? '', `${label} 불일치 상세`).toContain(`releaseCandidate(${JSON.stringify(different)})`);
      expect(mismatched?.detail ?? '', `${label} 불일치 상세`).toContain(`후보 label RC(${rc})`);
    }

    expect(seenRc.size, '서로 다른 두 라벨을 실제로 검사했다').toBe(2);
  });

  it('매니페스트의 후보 블록과 인계서 생성 블록이 같은 출처에서 나온다', () => {
    expect(manifest.candidate).toBeTruthy();
    expect(manifest.source.commit).toBe(manifest.candidate.candidate.sourceSha);

    const block = extractCandidateBlock(readFileSync(HANDOFF_ABS, 'utf8'));
    expect(block, '인계서 후보 블록 표식').not.toBeNull();
    const expected = renderCandidateBlock(manifest.candidate, {
      releaseReady: manifest.releaseReady === true,
      blockers: manifest.releaseBlockers ?? [],
    }).trim();
    expect(block).toBe(expected);

    // 표의 숫자·해시가 단일 출처와 같다 — 손으로 옮겨 적은 값이 없다
    for (const installer of manifest.candidate.installers) {
      expect(block, installer.filename).toContain(installer.filename);
      expect(block, installer.sha256).toContain(installer.sha256);
      expect(block, String(installer.bytes)).toContain(String(installer.bytes));
    }
    expect(block).toContain(`run #${manifest.candidate.ci.runId}`);
    expect(block).toContain(manifest.candidate.ci.headSha.slice(0, 12));
  });

  it('이전 후보(RC1)를 후보로 되돌리면 거부한다', () => {
    const stale = clone(candidateFile);
    const rc1 = candidateFile.history[0].sourceSha;
    stale.candidate.sourceSha = rc1;
    stale.ci.headSha = rc1;
    const result = validateCandidate(stale);
    expect(result.ok).toBe(false);
    const check = result.checks.find((entry) => entry.id === 'F5-08');
    expect(check?.status).toBe('FAIL');
    expect(check?.detail).toContain('이전 후보');
  });

  it('설치본이 빠지면 거부한다', () => {
    const missing = clone(candidateFile);
    missing.installers = missing.installers.filter((installer: any) => installer.format !== 'dmg');
    const result = validateCandidate(missing);
    expect(result.ok).toBe(false);
    const check = result.checks.find((entry) => entry.id === 'F5-03');
    expect(check?.status).toBe('FAIL');
    expect(check?.detail).toContain('DMG');
  });

  it('설치본 SHA-256이 CI 증빙과 다르면(digest 불일치) 거부한다', () => {
    const tampered = clone(candidateFile);
    const msi = tampered.installers.find((installer: any) => installer.format === 'msi');
    msi.sha256 = msi.sha256.replace(/^./, msi.sha256[0] === 'a' ? 'b' : 'a');
    const result = validateCandidate(tampered, { reader: worktreeReader() });
    expect(result.ok).toBe(false);
    const check = result.checks.find((entry) => entry.id === 'F5-06');
    expect(check?.status).toBe('FAIL');
    expect(check?.detail).toContain(msi.filename);
  });

  it('설치본 크기가 CI 증빙과 다르면 거부한다', () => {
    const tampered = clone(candidateFile);
    tampered.installers[0].bytes += 1;
    const result = validateCandidate(tampered, { reader: worktreeReader() });
    expect(result.ok).toBe(false);
    expect(result.checks.find((entry) => entry.id === 'F5-06')?.status).toBe('FAIL');
  });

  it('CI 아티팩트 ID가 실행 기록에 없으면 거부한다', () => {
    const tampered = clone(candidateFile);
    tampered.installers[0].artifactId = 99999999999;
    const result = validateCandidate(tampered);
    expect(result.ok).toBe(false);
    expect(result.checks.find((entry) => entry.id === 'F5-05')?.status).toBe('FAIL');
  });

  it('검증기는 매니페스트 안의 후보 블록에도 같은 검사를 건다(C10)', () => {
    const result = checkReleaseManifest({ repoRoot, ref: null, auditRef: 'HEAD' });
    const c10 = result.checks.find((check) => check.id === 'C10');
    expect(c10?.status, c10?.detail).toBe('PASS');
    expect(manifest.releaseReady).toBe(false);
    // 후보 차단 항목은 designation.state에서 파생한다 — AWAITING_PO면 CANDIDATE 차단, DESIGNATED면 차단 없음.
    const designationState = manifest.candidate?.designation?.state ?? 'AWAITING_PO';
    expect(manifest.releaseBlockers.some((blocker: any) => blocker.gate === 'CANDIDATE')).toBe(
      designationState !== 'DESIGNATED',
    );
  });
});

/* ──────────────────────────────────────────────────────────────────── */
/* F6 — GUI 증빙: 존재 ≠ RUN/PASS                                        */
/* ──────────────────────────────────────────────────────────────────── */

describe('F6 — GUI 증빙 검증 (출시 대상 OS별 판정)', () => {
  it('증빙 파일이 없으면 NOT_RUN이다(빌드·해시 일치는 GUI PASS가 아니다)', () => {
    const { reader } = fixture({});
    const result = validateGuiEvidence({ reader, candidate: candidateFile });
    expect(result.state).toBe('NOT_RUN');
    expect(guiExecutionOf(result.state)).toBe('NOT_RUN');
    expect(g10VerdictOf(result.state)).toBe('PENDING_B');
  });

  it('빈 파일은 RUN이 아니라 BLOCKED다', () => {
    const { reader } = fixture({ 'docs/engineering-b/wo-0005/evidence/desktop-gui.json': '   ' });
    const result = validateGuiEvidence({ reader, candidate: candidateFile });
    expect(result.state).toBe('BLOCKED');
    expect(result.problems.join(' ')).toContain('GU-EMPTY');
    expect(guiExecutionOf(result.state)).not.toBe('RUN');
  });

  it('후보와 다른(낡은) SHA의 증빙은 차단한다', () => {
    const { reader } = fixture({
      'docs/engineering-b/wo-0005/evidence/desktop-gui.json': JSON.stringify(validGuiRun({ candidateSha: candidateFile.history[0].sourceSha })),
      'evidence/shot.png': pngBytes,
    });
    const result = validateGuiEvidence({ reader, candidate: candidateFile });
    expect(result.state).toBe('BLOCKED');
    expect(result.problems.join(' ')).toContain('GU-STALE-SHA');
  });

  it('설치본 해시가 틀리면 차단한다', () => {
    const wrong = validGuiRun();
    wrong.installer = { ...wrong.installer, sha256: 'f'.repeat(64) };
    const { reader } = fixture({
      'docs/engineering-b/wo-0005/evidence/desktop-gui.json': JSON.stringify(wrong),
      'evidence/shot.png': pngBytes,
    });
    const result = validateGuiEvidence({ reader, candidate: candidateFile });
    expect(result.state).toBe('BLOCKED');
    expect(result.problems.join(' ')).toContain('GU-WRONG-HASH');
  });

  it('시나리오가 빠지면 차단한다(전부 입증되기 전에는 승격 금지)', () => {
    const run = validGuiRun();
    run.scenarios = run.scenarios.filter((scenario: any) => scenario.id !== '4-c');
    const { reader } = fixture({
      'docs/engineering-b/wo-0005/evidence/desktop-gui.json': JSON.stringify(run),
      'evidence/shot.png': pngBytes,
    });
    const result = validateGuiEvidence({ reader, candidate: candidateFile });
    expect(result.state).toBe('BLOCKED');
    expect(result.problems.join(' ')).toContain('GU-SCENARIO-MISSING');
    expect(result.problems.join(' ')).toContain('4-c');
  });

  it('증거 파일이 없거나 비었으면 차단한다', () => {
    const { reader } = fixture({ 'docs/engineering-b/wo-0005/evidence/desktop-gui.json': JSON.stringify(validGuiRun()) });
    const result = validateGuiEvidence({ reader, candidate: candidateFile });
    expect(result.state).toBe('BLOCKED');
    expect(result.problems.join(' ')).toContain('GU-EVIDENCE-MISSING');
  });

  it('실기 FAIL은 FAIL로 보존한다(PASS로 올리지 않는다)', () => {
    const run = validGuiRun();
    run.scenarios[0] = { ...run.scenarios[0], verdict: 'FAIL', note: 'MSI 설치 실패' };
    const { reader } = fixture({
      'docs/engineering-b/wo-0005/evidence/desktop-gui.json': JSON.stringify(run),
      'evidence/shot.png': pngBytes,
    });
    const result = validateGuiEvidence({ reader, candidate: candidateFile });
    expect(result.state).toBe('FAIL');
    expect(g10VerdictOf(result.state)).toBe('FAIL');
    expect(result.scenarios['3-1']).toBe('FAIL');
  });

  it('출시 대상 양쪽(Windows x64 + macOS arm64)이 전부 PASS이고 증거가 있으면 PASS(=RUN 후보)', () => {
    const { reader } = fixture({
      'docs/engineering-b/wo-0005/evidence/desktop-gui.json': validGuiEvidenceText(),
      'evidence/shot.png': pngBytes,
    });
    const result = validateGuiEvidence({ reader, candidate: candidateFile });
    expect(result.problems).toEqual([]);
    expect(result.state).toBe('PASS');
    expect(result.targets['windows/x64'].state).toBe('PASS');
    expect(result.targets['macos/arm64'].state).toBe('PASS');
    expect(result.summary.targets).toEqual({ 'windows/x64': 'PASS', 'macos/arm64': 'PASS' });
    expect(guiExecutionOf(result.state)).toBe('RUN');
    expect(g10VerdictOf(result.state)).toBe('PASS');
  });

  it('Windows 단독 제출은 PASS가 아니다 — macOS arm64 누락(G10 재검증)', () => {
    const { reader } = fixture({
      'docs/engineering-b/wo-0005/evidence/desktop-gui.json': JSON.stringify({ schemaVersion: 1, runs: [validGuiRun()] }),
      'evidence/shot.png': pngBytes,
    });
    const result = validateGuiEvidence({ reader, candidate: candidateFile });
    expect(result.state).toBe('BLOCKED');
    expect(result.targets['windows/x64'].state).toBe('PASS');
    expect(result.targets['macos/arm64'].state).toBe('MISSING');
    expect(result.problems.join(' ')).toContain('GU-TARGET-MISSING');
    expect(result.problems.join(' ')).toContain('macos/arm64');
    expect(g10VerdictOf(result.state)).not.toBe('PASS');
  });

  it('macOS 단독 제출은 PASS가 아니다 — Windows x64 누락(G10 재검증)', () => {
    const { reader } = fixture({
      'docs/engineering-b/wo-0005/evidence/desktop-gui.json': JSON.stringify({ schemaVersion: 1, runs: [validMacosGuiRun()] }),
      'evidence/shot.png': pngBytes,
    });
    const result = validateGuiEvidence({ reader, candidate: candidateFile });
    expect(result.state).toBe('BLOCKED');
    expect(result.targets['macos/arm64'].state).toBe('PASS');
    expect(result.targets['windows/x64'].state).toBe('MISSING');
    expect(result.problems.join(' ')).toContain('GU-TARGET-MISSING');
    expect(result.problems.join(' ')).toContain('windows/x64');
    expect(g10VerdictOf(result.state)).not.toBe('PASS');
  });

  it('동일 OS 중복(Windows 2건)만으로는 PASS가 아니다', () => {
    const duplicate = validGuiRun({ executedAt: '2026-12-14T02:00:00Z', executedBy: 'PO (Windows x64 재실행)' });
    const { reader } = fixture({
      'docs/engineering-b/wo-0005/evidence/desktop-gui.json': JSON.stringify({ schemaVersion: 1, runs: [validGuiRun(), duplicate] }),
      'evidence/shot.png': pngBytes,
    });
    const result = validateGuiEvidence({ reader, candidate: candidateFile });
    expect(result.state).toBe('BLOCKED');
    expect(result.targets['windows/x64'].state).toBe('DUPLICATE');
    expect(result.targets['macos/arm64'].state).toBe('MISSING');
    expect(result.problems.join(' ')).toContain('GU-TARGET-DUP');
    expect(result.problems.join(' ')).toContain('GU-TARGET-MISSING');
    expect(result.scenarios['3-1']).not.toBe('PASS');
    expect(g10VerdictOf(result.state)).not.toBe('PASS');
  });

  it('한쪽은 PASS하고 반대쪽이 실기 FAIL이면 전역 FAIL을 보존한다(OS별 판정은 따로)', () => {
    const macos = validMacosGuiRun();
    macos.scenarios = macos.scenarios.map((scenario: any) => (scenario.id === '3-3' ? { ...scenario, verdict: 'FAIL', note: 'DMG 설치 후 첫 실행 실패' } : scenario));
    const { reader } = fixture({
      'docs/engineering-b/wo-0005/evidence/desktop-gui.json': JSON.stringify({ schemaVersion: 1, runs: [validGuiRun(), macos] }),
      'evidence/shot.png': pngBytes,
    });
    const result = validateGuiEvidence({ reader, candidate: candidateFile });
    expect(result.state).toBe('FAIL');
    expect(result.targets['windows/x64'].state).toBe('PASS');
    expect(result.targets['macos/arm64'].state).toBe('FAIL');
    expect(result.targets['macos/arm64'].scenarios['3-3']).toBe('FAIL');
    expect(result.scenarios['3-3']).toBe('FAIL');
    // Windows의 PASS가 macOS의 FAIL을 덮지 않는다
    expect(result.scenarios['3-1']).toBe('PASS');
    expect(g10VerdictOf(result.state)).toBe('FAIL');
  });

  it('출시 대상이 아닌 실행(windows arm64)은 PASS로 세지 않는다', () => {
    const oddRun = validGuiRun({ platform: { os: 'windows', version: '11', arch: 'arm64', session: 'gui' } });
    const { reader } = fixture({
      'docs/engineering-b/wo-0005/evidence/desktop-gui.json': JSON.stringify({ schemaVersion: 1, runs: [oddRun, validMacosGuiRun()] }),
      'evidence/shot.png': pngBytes,
    });
    const result = validateGuiEvidence({ reader, candidate: candidateFile });
    expect(result.state).toBe('BLOCKED');
    expect(result.targets['windows/x64'].state).toBe('MISSING');
    expect(result.problems.join(' ')).toContain('GU-TARGET-UNEXPECTED');
    expect(result.problems.join(' ')).toContain('windows/arm64');
  });

  it('GUI 세션이 아니거나 플랫폼이 다르면 차단한다', () => {
    const run = validGuiRun({ platform: { os: 'linux', version: 'x', arch: 'x64', session: 'headless' } });
    const { reader } = fixture({
      'docs/engineering-b/wo-0005/evidence/desktop-gui.json': JSON.stringify(run),
      'evidence/shot.png': pngBytes,
    });
    const result = validateGuiEvidence({ reader, candidate: candidateFile });
    expect(result.state).toBe('BLOCKED');
  });

  it('현재 저장소: GUI 증빙이 없으므로 G10은 PENDING_B이고 releaseReady는 false다', () => {
    const g10 = manifest.gates.find((gate: any) => gate.id === 'G10');
    expect(manifest.desktop.guiExecution).toBe('NOT_RUN');
    expect(g10?.verdict).toBe('PENDING_B');
    expect(manifest.releaseReady).toBe(false);
    const c11 = checkReleaseManifest({ repoRoot, ref: null, auditRef: 'HEAD' }).checks.find((check) => check.id === 'C11');
    expect(c11?.status, c11?.detail).toBe('PASS');
  });
});

/* ──────────────────────────────────────────────────────────────────── */
/* F7 — C09: 대상 ref를 읽는다                                           */
/* ──────────────────────────────────────────────────────────────────── */

function gitIn(cwd: string, args: string[]): string {
  return execFileSync('git', args, { cwd, encoding: 'utf8', stdio: ['ignore', 'pipe', 'pipe'] }).trim();
}

describe('F7 — 검증 대상 ref와 작업 트리 분리', () => {
  it('reader는 ref의 객체를 읽고, 작업 트리 변경에 흔들리지 않는다', () => {
    const root = mkdtempSync(join(tmpdir(), 'pkp26-f7-'));
    gitIn(root, ['init', '-q']);
    gitIn(root, ['config', 'user.name', 'HD2']);
    gitIn(root, ['config', 'user.email', 'chunxiang2022@gmail.com']);
    mkdirSync(join(root, 'docs/release'), { recursive: true });
    writeFileSync(join(root, 'docs/release/RELEASE_MANIFEST.json'), '{"committed":true}\n');
    gitIn(root, ['add', '-A']);
    gitIn(root, ['commit', '-q', '-m', 'v1']);

    // 작업 트리만 바꾼다 — 커밋된 ref에는 없다
    writeFileSync(join(root, 'docs/release/RELEASE_MANIFEST.json'), '{"committed":false}\n');

    const refReader = makeReader(root, 'HEAD');
    const worktreeReaderLocal = makeReader(root, null);
    expect(refReader.kind).toBe('git-ref');
    expect(refReader.text('docs/release/RELEASE_MANIFEST.json')).toContain('"committed":true');
    expect(worktreeReaderLocal.text('docs/release/RELEASE_MANIFEST.json')).toContain('"committed":false');
    expect(refReader.sha256('docs/release/RELEASE_MANIFEST.json')).not.toBe(worktreeReaderLocal.sha256('docs/release/RELEASE_MANIFEST.json'));
    expect(refReader.size('docs/release/RELEASE_MANIFEST.json')).toBeGreaterThan(0);
  });

  it('제품 경로가 바뀐 ref를 감사하면 C09가 변경 경로를 지목해 FAIL한다', () => {
    const root = mkdtempSync(join(tmpdir(), 'pkp26-f7-c09-'));
    gitIn(root, ['init', '-q']);
    gitIn(root, ['config', 'user.name', 'HD2']);
    gitIn(root, ['config', 'user.email', 'chunxiang2022@gmail.com']);
    mkdirSync(join(root, 'docs/release'), { recursive: true });

    const manifestFor = (sha: string) =>
      JSON.stringify({
        source: { commit: sha, betaHead: sha, verifiedHead: sha },
        verification: { head: sha, dirty: false },
        functions: { counts: { pptx: 40, docx: 34, xlsx: 3, total: 77 } },
        gates: [],
        gateSummary: { pass: 0, pendingB: 0, unverified: 0, fail: 0, total: 0 },
        documents: [],
      });

    // v1: 매니페스트만
    writeFileSync(join(root, 'docs/release/RELEASE_MANIFEST.json'), `${manifestFor('0'.repeat(40))}\n`);
    gitIn(root, ['add', '-A']);
    gitIn(root, ['commit', '-q', '-m', 'v1']);
    const c1 = gitIn(root, ['rev-parse', 'HEAD']);
    writeFileSync(join(root, 'docs/release/RELEASE_MANIFEST.json'), `${manifestFor(c1)}\n`);
    gitIn(root, ['add', '-A']);
    gitIn(root, ['commit', '-q', '-m', 'v1-manifest']);
    const c1b = gitIn(root, ['rev-parse', 'HEAD']);

    // v2: 제품 경로(apps/workbench) 변경
    mkdirSync(join(root, 'apps/workbench'), { recursive: true });
    writeFileSync(join(root, 'apps/workbench/app.ts'), 'export const x = 1;\n');
    gitIn(root, ['add', '-A']);
    gitIn(root, ['commit', '-q', '-m', 'v2-product']);
    const c1d = gitIn(root, ['rev-parse', 'HEAD']);

    // ref = c1b, 감사 = HEAD → 제품 경로가 바뀌었다
    const failing = checkReleaseManifest({ repoRoot: root, ref: c1b, auditRef: 'HEAD' });
    const c9 = failing.checks.find((check) => check.id === 'C09');
    expect(c9?.status).toBe('FAIL');
    expect(c9?.detail).toContain('apps/workbench/app.ts');
    expect(failing.manifestSource.kind).toBe('git-ref');

    // ref = c1b, 감사 = c1b → 변경 0
    const passing = checkReleaseManifest({ repoRoot: root, ref: c1b, auditRef: c1b });
    const c9ok = passing.checks.find((check) => check.id === 'C09');
    expect(c9ok?.status).toBe('PASS');
    expect(c9ok?.detail).toContain('제품 경로 변경 0');

    // 작업 트리의 매니페스트를 제품 변경 뒤 커밋으로 바꾸면, 작업 트리 실행만 PASS가 된다
    // — ref 실행은 여전히 ref의 매니페스트(c1)를 읽어 FAIL이다.
    writeFileSync(join(root, 'docs/release/RELEASE_MANIFEST.json'), `${manifestFor(c1d)}\n`);
    const refRun = checkReleaseManifest({ repoRoot: root, ref: c1b, auditRef: 'HEAD' });
    const worktreeRun = checkReleaseManifest({ repoRoot: root, ref: null, auditRef: 'HEAD' });
    const refC09 = refRun.checks.find((check) => check.id === 'C09');
    const worktreeC09 = worktreeRun.checks.find((check) => check.id === 'C09');
    expect(refC09?.status).toBe('FAIL');
    expect(worktreeC09?.status).toBe('PASS');
    expect(refRun.manifestSource.label).toContain('@');
    expect(worktreeRun.manifestSource.kind).toBe('worktree');
  });

  it('beta 이력에 없는 브랜치 커밋을 감사 SHA로 적으면 C13이 거부한다(감사 F7의 실패 형태)', () => {
    const root = mkdtempSync(join(tmpdir(), 'pkp26-f7-c13-'));
    gitIn(root, ['init', '-q', '-b', 'main']);
    gitIn(root, ['config', 'user.name', 'HD2']);
    gitIn(root, ['config', 'user.email', 'chunxiang2022@gmail.com']);
    mkdirSync(join(root, 'docs/release'), { recursive: true });
    writeFileSync(join(root, 'docs/release/RELEASE_MANIFEST.json'), '{"v":1}\n');
    gitIn(root, ['add', '-A']);
    gitIn(root, ['commit', '-q', '-m', 'base']);

    // beta(main)에 들어가지 않은 브랜치 커밋 — 감사 F7이 기록했던 PR 브랜치 head와 같은 상태
    gitIn(root, ['checkout', '-q', '-b', 'feature']);
    writeFileSync(join(root, 'only-on-branch.txt'), 'x\n');
    gitIn(root, ['add', '-A']);
    gitIn(root, ['commit', '-q', '-m', 'feature-only']);
    const branchSha = gitIn(root, ['rev-parse', 'HEAD']);
    gitIn(root, ['checkout', '-q', 'main']);

    const manifestWithAudit = {
      source: { commit: 'PENDING_PO_DESIGNATION', betaHead: 'PENDING_PO_DESIGNATION', verifiedHead: 'PENDING_PO_DESIGNATION' },
      audit: { ref: 'main', sha: branchSha, recordedAt: '2026-12-13T12:00:00Z' },
      gates: [],
      gateSummary: { pass: 0, pendingB: 0, unverified: 0, fail: 0, total: 0 },
      documents: [],
    };
    writeFileSync(join(root, 'docs/release/RELEASE_MANIFEST.json'), `${JSON.stringify(manifestWithAudit, null, 2)}\n`);

    const result = checkReleaseManifest({ repoRoot: root, ref: null, auditRef: 'main' });
    const c13 = result.checks.find((check) => check.id === 'C13');
    expect(c13?.status).toBe('FAIL');
    expect(c13?.detail).toContain('이력에 없다');
  });

  it('매니페스트는 제품 RC SHA와 감사한 beta SHA를 따로 기록한다(C13)', () => {
    const audit = manifest.audit;
    expect(audit).toBeTruthy();
    expect(audit.ref.length).toBeGreaterThan(0);
    expect(audit.sha).toMatch(/^[0-9a-f]{40}$/);
    expect(audit.recordedAt.length).toBeGreaterThan(0);
    // 제품 트리 커밋과 감사 ref는 별개 필드다(같은 값일 수 있지만 저장 위치가 다르다)
    expect(manifest.source.commit).toBe(manifest.candidate.candidate.sourceSha);
    expect(audit.sha).not.toBe(undefined);

    // 감사 ref와 감사 SHA를 **둘 다** 이 checkout에서 해석할 수 있을 때만 대조한다(PASS).
    // 얕은·단일 ref 체크아웃(CI)에서는 SHA 객체가 없어 SKIP이다.
    let resolvable = true;
    try {
      execFileSync('git', ['rev-parse', '--verify', `${audit.ref}^{commit}`], { cwd: repoRoot, stdio: ['ignore', 'pipe', 'pipe'] });
      execFileSync('git', ['cat-file', '-e', `${audit.sha}^{commit}`], { cwd: repoRoot, stdio: ['ignore', 'pipe', 'pipe'] });
    } catch {
      resolvable = false;
    }
    const c13 = checkReleaseManifest({ repoRoot, ref: null, auditRef: 'HEAD' }).checks.find((check) => check.id === 'C13');
    expect(c13?.status).not.toBe('FAIL');
    expect(c13?.status, c13?.detail).toBe(resolvable ? 'PASS' : 'SKIP');
  });

  it('C09 실행 증빙은 명령·exit code·stdout·검증 SHA를 남긴다', () => {
    const dir = join(repoRoot, 'docs/engineering-a/wo-0006/evidence');
    const files = readdirSync(dir).filter((name) => /^c09-release-manifest-.*\.json$/.test(name));
    expect(files.length).toBeGreaterThan(0);
    const records = files.map((name) => JSON.parse(readFileSync(join(dir, name), 'utf8')));
    const current = records.find((record) => record?.target?.productRcSha === manifest.source.commit);
    expect(current, `현재 후보(${manifest.source.commit})의 C09 실행 기록`).toBeTruthy();
    expect(current.target.productRcSha).toMatch(/^[0-9a-f]{40}$/);
    expect(current.target.auditedBetaSha).toMatch(/^[0-9a-f]{40}$/);
    expect(current.environment.gitFullHistory).toBe(true);
    expect(Array.isArray(current.runs)).toBe(true);
    expect(current.runs.length).toBeGreaterThan(0);
    for (const run of current.runs) {
      expect(run.command).toContain('verify-release-manifest.mjs');
      expect(typeof run.exitCode).toBe('number');
      expect(typeof run.stdout).toBe('string');
      expect(run.stdout.length).toBeGreaterThan(0);
      expect(run.stdout).toContain('릴리스 매니페스트 점검');
    }
  });
});

/* ──────────────────────────────────────────────────────────────────── */
/* F8 — 이월 검증                                                        */
/* ──────────────────────────────────────────────────────────────────── */

describe('F8 — 엔진 불변 증거와 Workbench 결과 분리', () => {
  const candidateSha = candidateFile.candidate.sourceSha;

  it('Workbench를 지나간 스위트는 이월할 수 없다', () => {
    const verification = {
      suites: [
        {
          name: 'parity',
          status: 'PASS',
          classification: 'engine-invariant', // 잘못된 선언 — 런타임에 workbench-page가 있다
          pathScopes: ['packages'],
          runtimes: ['node', 'chromium-page', 'workbench-page'],
          carriesForward: true,
          originalSha: '501a3234e3f8dd1af9163db0d7488a5dd9649271',
          measuredAtSha: '501a3234e3f8dd1af9163db0d7488a5dd9649271',
          immutability: { command: 'git diff --name-only 501a323..HEAD -- packages', changedFiles: 0 },
        },
      ],
    };
    const result = validateCarryOver({ verification, candidateSha });
    expect(result.ok).toBe(false);
    expect(result.checks.find((check) => check.id === 'F8-01')?.status).toBe('FAIL');
    const suite = result.suites[0];
    expect(suite.classification).toBe('engine-invariant');
    expect(suite.reasons.join(' ')).toMatch(/UI\/Workbench|이월/);
  });

  it('엔진 스위트 이월은 원본 SHA와 불변 근거(0줄)가 있으면 허용한다', () => {
    const verification = {
      suites: [
        {
          name: 'preservation',
          status: 'PASS',
          classification: 'engine-invariant',
          pathScopes: ['packages', 'fixtures'],
          carriesForward: true,
          originalSha: '501a3234e3f8dd1af9163db0d7488a5dd9649271',
          measuredAtSha: '501a3234e3f8dd1af9163db0d7488a5dd9649271',
          immutability: { command: 'git diff --name-only 501a323..HEAD -- packages fixtures', changedFiles: 0 },
        },
      ],
    };
    const result = validateCarryOver({ verification, candidateSha, gitChangedFiles: () => [] });
    expect(result.checks.filter((check) => check.status === 'FAIL')).toEqual([]);
    expect(result.suites[0].effectiveStatus).toBe('PASS');
  });

  it('불변 재계산에서 변경이 나오면 그 이월은 BLOCKED가 된다', () => {
    const verification = {
      suites: [
        {
          name: 'preservation',
          status: 'PASS',
          classification: 'engine-invariant',
          pathScopes: ['packages', 'fixtures'],
          carriesForward: true,
          originalSha: '501a3234e3f8dd1af9163db0d7488a5dd9649271',
          measuredAtSha: '501a3234e3f8dd1af9163db0d7488a5dd9649271',
          immutability: { command: 'git diff --name-only 501a323..HEAD -- packages fixtures', changedFiles: 0 },
        },
      ],
    };
    const result = validateCarryOver({ verification, candidateSha, gitChangedFiles: () => ['packages/pptx/src/x.ts'] });
    expect(result.suites[0].effectiveStatus).toBe('BLOCKED');
    expect(result.suites[0].reasons.join(' ')).toContain('불변 재계산 실패');
  });

  it('이월하지 않는 스위트는 후보 SHA에서 측정돼야 한다', () => {
    const verification = {
      suites: [
        {
          name: 'e2e',
          status: 'PASS',
          classification: 'ui-workbench',
          pathScopes: ['tests', 'apps'],
          carriesForward: false,
          measuredAtSha: '7cc3beb3686609c5e0c83ad0bf53712786b24df8',
        },
      ],
    };
    const result = validateCarryOver({ verification, candidateSha });
    expect(result.suites[0].effectiveStatus).toBe('BLOCKED');
    expect(result.suites[0].reasons.join(' ')).toContain('후보');
  });

  it('실제 검증 기록: 이월 0건이고 9개 스위트가 모두 후보에서 측정됐다', () => {
    expect(verificationFile.candidateSha).toBe(candidateSha);
    const result = validateCarryOver({ verification: verificationFile, candidateSha });
    expect(result.checks.filter((check) => check.status === 'FAIL')).toEqual([]);
    expect(result.suites).toHaveLength(9);
    expect(result.suites.every((suite) => suite.carriesForward === false)).toBe(true);
    expect(result.suites.every((suite) => suite.measuredAtSha === candidateSha)).toBe(true);
    // 엔진 스위트와 Workbench 스위트가 모두 있다 — 분리가 실제로 되어 있다
    expect(result.suites.some((suite) => suite.classification === 'engine-invariant')).toBe(true);
    expect(result.suites.some((suite) => suite.classification === 'ui-workbench')).toBe(true);

    const c12 = checkReleaseManifest({ repoRoot, ref: null, auditRef: 'HEAD' }).checks.find((check) => check.id === 'C12');
    expect(c12?.status, c12?.detail).toBe('PASS');
    expect(manifest.verification.classification.carriedOver).toEqual([]);
    expect(manifest.verification.classification.uiWorkbench).toContain('e2e');
    expect(manifest.verification.classification.engineInvariant).toContain('preservation');
  });

  it('RC1의 이월 기록은 역사로만 남고 현재 후보의 이월로 세지 않는다', () => {
    expect(verificationFile.history[0].label).toBe('R1.0-RC1');
    expect(verificationFile.history[0].carriedOver.length).toBeGreaterThan(0);
    expect(manifest.verification.history[0].candidateSha).toBe('7cc3beb3686609c5e0c83ad0bf53712786b24df8');
    expect(manifest.verification.totals.carriedForward).toBe(0);
  });
});

/* ──────────────────────────────────────────────────────────────────── */
/* 인계서·문서 정합                                                       */
/* ──────────────────────────────────────────────────────────────────── */

describe('인계서·매니페스트 정합', () => {
  it('후보·설치본 표식이 인계서에 있고, 릴리스 상태가 매니페스트와 같다', () => {
    const text = readFileSync(HANDOFF_ABS, 'utf8');
    expect(text).toContain(HANDOFF_BEGIN);
    expect(text).toContain(HANDOFF_END);
    const block = extractCandidateBlock(text) ?? '';
    expect(block).toContain(manifest.releaseReady ? 'READY' : 'HOLD');
    const designationState = manifest.candidate?.designation?.state ?? 'AWAITING_PO';
    expect(block).toContain(designationState === 'DESIGNATED' ? '지정됨' : 'AWAITING_PO');
    expect(block).toContain(String(manifest.candidate.ci.runId));
  });

  it('매니페스트 검증 항목이 C01~C13을 모두 광고한다', () => {
    for (let index = 1; index <= 13; index += 1) {
      expect(manifest.releaseRecord.checks, `C${index}`).toContain(`C${String(index).padStart(2, '0')}`);
    }
    const result = checkReleaseManifest({ repoRoot, ref: null, auditRef: 'HEAD' });
    const ids = result.checks.map((check) => check.id);
    for (const id of ['C01', 'C09', 'C10', 'C11', 'C12', 'C13']) expect(ids).toContain(id);
  });
});
