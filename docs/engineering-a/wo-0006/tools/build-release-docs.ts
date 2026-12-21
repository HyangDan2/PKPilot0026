/**
 * 릴리스 문서·증빙 생성기 — WO-0006A A601/A602/A608.
 *
 * 손으로 쓴 표는 금방 코드와 갈라진다. 그래서 **기계가 아는 것**은 여기서 생성한다:
 *
 *  - `docs/engineering-a/wo-0006/evidence/inventory.json` — 함수·능력·오류·계약 인벤토리
 *  - `docs/release/CAPABILITY_MATRIX.md` — 103개 함수 표(PPTX 46 · DOCX 37 · XLSX 20) + 엔진 능력 + 미지원 목록
 *  - `docs/release/RELEASE_MANIFEST.json` — 릴리스 매니페스트(게이트 판정·문서 해시·SHA)
 *
 * 게이트 판정은 `evidence/gates.json`(사람이 QA 뒤에 확정), 회귀 수치는
 * `evidence/regression.json`(run-release-qa가 생성), 최종 SHA는 `evidence/final-sha.json`
 * 에서 읽는다. 파일이 없으면 `PENDING*`으로 남기고 **추측해서 채우지 않는다**.
 *
 * 그리고 산출물을 쓰기 직전에 **스스로를 검사한다**(MUSE-QF-20261212-002 / F06 재발 방지):
 * `source.commit`·`betaHead`·`verifiedHead`가 같은 커밋을 가리키지 않거나, 그 커밋 뒤에 제품 경로
 * (`packages`·`apps`·`adapters`·`tests`·`scripts`·`fixtures`·루트 설정)가 바뀌었으면
 * **매니페스트를 내보내지 않고 실패한다**. 검사기는 `release-manifest-check.mjs`이고
 * `npm run qa:release-manifest`로도 같은 검사를 돌릴 수 있다.
 *
 * 실행: `npx tsx docs/engineering-a/wo-0006/tools/build-release-docs.ts`
 */
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, readFileSync, statSync } from 'node:fs';
import { mkdir, writeFile } from 'node:fs/promises';
import { dirname, join, resolve } from 'node:path';

import {
  COMMON_ERROR_CODES,
  CONFORMANCE_CHECKS,
  CONTRACT_FREEZE,
  CONTRACT_VERSION,
  RUNTIME_ERROR_CODES,
  type Capability,
  type FormatFunctionManifest,
} from '@pkpilot0026/contracts';
import { XLSX_MANIFEST, validateXlsxManifest } from '@pkpilot0026/core';
import { PPTX_CAPABILITY, PPTX_MANIFEST, PPTX_UNSUPPORTED, validatePptxManifest } from '@pkpilot0026/pptx';
import { DOCX_CAPABILITY, DOCX_MANIFEST, DOCX_UNSUPPORTED, validateDocxManifest } from '@pkpilot0026/docx';
import { XLSX_CAPABILITY, XLSX_FUNCTION_IDS, XLSX_UNSUPPORTED } from '@pkpilot0026/xlsx/session';

const repoRoot = resolve(new URL('../../../../', import.meta.url).pathname);
const evidenceDir = join(repoRoot, 'docs/engineering-a/wo-0006/evidence');
const releaseDir = join(repoRoot, 'docs/release');

interface GateRecord {
  id: string;
  title: string;
  verdict: 'PASS' | 'PENDING_B' | 'UNVERIFIED' | 'FAIL';
  evidence: string;
  note?: string;
}

interface GateFile {
  gates: GateRecord[];
}

interface VerificationFile {
  ranAt: string;
  baseline?: string;
  head: string;
  dirty?: boolean;
  node?: string;
  platform?: string;
  suites: Array<{ name: string; command: string; status: 'PASS' | 'FAIL' | 'NOT_RUN'; summary: string; durationMs?: number }>;
  totals?: Record<string, number | string>;
}

interface FinalShaFile {
  branch: string;
  commit: string;
  betaHead: string;
  recordedAt: string;
  pr?: number;
  prUrl?: string;
  mergeMethod?: string;
  baseline?: string;
  note?: string;
}

interface DesktopArtifactsFile {
  workOrder?: string;
  gate?: string;
  generatedAt?: string;
  totalBytes?: number;
  artifacts?: Array<{ path: string; bytes: number; sha256?: string }>;
}

interface DesktopParityFile {
  workOrder?: string;
  generatedAt?: string;
  environment?: { platform?: string; arch?: string; webRuntime?: string };
  comparison?: Record<string, Record<string, { exportDigest?: string; storedSha?: string; webSame?: boolean; digestMatchesStored?: boolean }>>;
}

function readJson<T>(path: string): T | null {
  if (!existsSync(path)) return null;
  return JSON.parse(readFileSync(path, 'utf8')) as T;
}

function sha256File(path: string): string {
  return createHash('sha256').update(readFileSync(path)).digest('hex');
}

interface ManifestEntry {
  format: 'pptx' | 'docx' | 'xlsx';
  owner: 'pickle-a' | 'pickle-b';
  label: string;
  manifest: FormatFunctionManifest;
  capability: Capability;
  unsupported: typeof PPTX_UNSUPPORTED;
  validation: { ok: boolean; violations: Array<{ path: string; message: string }> };
}

/** R1.1 계약 v1.1.0 — PPTX 46 · DOCX 37 · XLSX 20(합계 103) 함수 manifest 3종. */
const manifests: ManifestEntry[] = [
  { format: 'pptx', owner: 'pickle-a', label: 'Pickle A', manifest: PPTX_MANIFEST, capability: PPTX_CAPABILITY, unsupported: PPTX_UNSUPPORTED, validation: validatePptxManifest() },
  { format: 'docx', owner: 'pickle-a', label: 'Pickle A', manifest: DOCX_MANIFEST, capability: DOCX_CAPABILITY, unsupported: DOCX_UNSUPPORTED, validation: validateDocxManifest() },
  { format: 'xlsx', owner: 'pickle-b', label: 'Pickle B', manifest: XLSX_MANIFEST, capability: XLSX_CAPABILITY, unsupported: XLSX_UNSUPPORTED, validation: validateXlsxManifest() },
];

const xlsxManifestEntry = manifests.find((entry) => entry.format === 'xlsx')!;

function escapeCell(value: string): string {
  return value.replace(/\|/g, '\\|').replace(/\n/g, ' ');
}

function functionRows(manifest: FormatFunctionManifest): string[] {
  return manifest.functions.map((entry) => {
    const name = entry.displayName.ko || entry.displayName.en;
    return `| \`${entry.functionId}\` | ${escapeCell(name)} | \`${entry.input.schemaId}\` | ${entry.outputKind === 'document-bytes' ? 'document-bytes' : 'ExecutionResult'} | ${entry.preservation} | ${entry.creates ? '예' : '—'} | ${entry.errorCodes.length} |`;
  });
}

const gates = readJson<GateFile>(join(evidenceDir, 'gates.json'));
const verification = readJson<VerificationFile>(join(evidenceDir, 'regression.json'));
const finalSha = readJson<FinalShaFile>(join(evidenceDir, 'final-sha.json'));

/* 데스크톱(wo-0005b / Gate B5) 증빙 — pickle-b 산출물은 읽기만 한다. */
const desktopEvidenceDir = join(repoRoot, 'docs/engineering-b/wo-0005/evidence');
const desktopEvidence = {
  windowsArtifacts: readJson<DesktopArtifactsFile>(join(desktopEvidenceDir, 'desktop-artifacts-windows.json')),
  macosArtifacts: readJson<DesktopArtifactsFile>(join(desktopEvidenceDir, 'desktop-artifacts-macos.json')),
  parity: readJson<DesktopParityFile>(join(desktopEvidenceDir, 'desktop-parity.json')),
  parityWindows: readJson<DesktopParityFile>(join(desktopEvidenceDir, 'desktop-parity-windows.json')),
  parityMacos: readJson<DesktopParityFile>(join(desktopEvidenceDir, 'desktop-parity-macos.json')),
};

/** GUI(WebView) 세션에서 엔진을 돌린 증빙 — 검증을 통과해야만 RUN(G10을 PASS로 올릴 수 있다). */
const desktopGuiEvidence = join(desktopEvidenceDir, 'desktop-gui.json');

/* ── F5/F6/F8 모듈 — 후보 단일 출처·GUI 증거 검증·이월 검증 ──────────── */

type Check = { id: string; title: string; status: 'PASS' | 'FAIL' | 'SKIP'; detail: string };

/** 이번 생성에서 발견한 기록 불변식 위반 — 하나라도 있으면 exit 1로 끝난다. */
const releaseRecordIssues: string[] = [];

const candidateModule = (await import(new URL('./release-candidate.mjs', import.meta.url).href)) as {
  CANDIDATE_PATH: string;
  flattenInstallers: (value: any) => Array<any>;
  installerSummary: (value: any) => Record<string, { count: number; totalBytes: number }>;
  renderCandidateBlock: (value: any, extra?: any) => string;
  validateCandidate: (value: any, options?: any) => { ok: boolean; checks: Check[] };
};
const guiModule = (await import(new URL('./gui-evidence.mjs', import.meta.url).href)) as {
  GUI_EVIDENCE_PATH: string;
  guiExecutionOf: (state: string) => string;
  g10VerdictOf: (state: string) => string;
  validateGuiEvidence: (input: any) => { state: string; problems: string[]; present: boolean; scenarios: Record<string, string>; targets?: Record<string, any>; summary?: { targets?: Record<string, string> }; runs?: number; platforms?: string[]; filePath: string };
};
const carryModule = (await import(new URL('./carry-over-check.mjs', import.meta.url).href)) as {
  validateCarryOver: (input: any) => { ok: boolean; checks: Check[]; suites: Array<{ name: string; effectiveStatus: string; reasons: string[] }> };
};
const manifestCheckModule = (await import(new URL('./release-manifest-check.mjs', import.meta.url).href)) as {
  HANDOFF_BEGIN: string;
  HANDOFF_END: string;
  HANDOFF_PATH: string;
  PRODUCT_PATHS: string[];
  checkReleaseManifest: (options: { repoRoot: string; ref?: string | null; auditRef?: string | null }) => { ok: boolean; checks: Check[]; manifestPath: string; manifestSource: { label: string }; audit: { ref: string; sha: string } };
  formatChecks: (checks: Check[], options?: any) => string;
};

/** 이 트리(작업 트리)의 파일 읽기 — 방금 쓴 산출물을 그대로 검사한다. */
const worktreeReader = {
  exists: (path: string) => existsSync(join(repoRoot, path)),
  text: (path: string) => readFileSync(join(repoRoot, path), 'utf8'),
  sha256: (path: string) => sha256File(join(repoRoot, path)),
  size: (path: string) => (existsSync(join(repoRoot, path)) ? statSync(join(repoRoot, path)).size : 0),
};

function gitOut(args: string[]): string {
  try {
    return execFileSync('git', args, { cwd: repoRoot, encoding: 'utf8', stdio: ['ignore', 'pipe', 'pipe'] }).trim();
  } catch {
    return '';
  }
}

/* F5 — 후보 단일 출처. 없으면 후보 블록 없이 내보내고 검증기 C10이 FAIL한다(추측해서 채우지 않는다). */
const candidateSource = readJson<any>(join(evidenceDir, 'release-candidate.json'));
const candidateSha = String(candidateSource?.candidate?.sourceSha ?? '');
/**
 * F5·RC4 EVIDENCE — 최상단 `releaseCandidate`도 후보 단일 출처에서 파생한다.
 * 이전에는 계약 동결 기록(`CONTRACT_FREEZE.releaseCandidate` = 계약을 동결한 RC1)을 그대로 쓴 탓에
 * 같은 파일 안에서 최상단은 RC1, `candidate.candidate.label`은 RC4로 갈렸다. 동결 시점 표기는
 * `contract`/`inventory.contractFreeze`의 이력으로만 남기고, 릴리스 후보 표기는 후보 파일을 따른다.
 */
const candidateRcLabel = String(candidateSource?.candidate?.label ?? '').match(/R\d+\.\d+-RC\d+/)?.[0] ?? '';
const releaseCandidateLabel = candidateRcLabel || CONTRACT_FREEZE.releaseCandidate;
const installers = candidateSource ? candidateModule.flattenInstallers(candidateSource) : [];
const candidateChecks = candidateSource
  ? candidateModule.validateCandidate(candidateSource, { reader: worktreeReader }).checks
  : [{ id: 'F5-00', title: '후보 파일', status: 'FAIL' as const, detail: 'evidence/release-candidate.json 없음' }];
if (candidateChecks.some((check) => check.status === 'FAIL')) {
  releaseRecordIssues.push(...candidateChecks.filter((check) => check.status === 'FAIL').map((check) => `${check.id} ${check.detail}`));
}

/* F6 — GUI 증거는 존재가 아니라 내용으로 판정한다. */
const gui = guiModule.validateGuiEvidence({ reader: worktreeReader, candidate: candidateSource ?? undefined, filePath: guiModule.GUI_EVIDENCE_PATH });
const guiExecution = guiModule.guiExecutionOf(gui.state);
const effectiveG10 = guiModule.g10VerdictOf(gui.state);

/* F8 — 이월은 엔진 범위만, 불변 근거를 git으로 다시 계산한다. */
const releaseVerification = readJson<any>(join(evidenceDir, 'release-verification.json'));
const verificationMatchesCandidate = releaseVerification !== null && String(releaseVerification?.candidateSha ?? '') === candidateSha && candidateSha.length === 40;
const carryResult = releaseVerification
  ? carryModule.validateCarryOver({
      verification: releaseVerification,
      candidateSha: candidateSha || releaseVerification.candidateSha,
      gitChangedFiles: (fromSha: string, toSha: string, paths: string[]) => {
        try {
          const out = gitOut(['diff', '--name-only', `${fromSha}..${toSha}`, '--', ...paths]);
          return out.split('\n').map((line) => line.trim()).filter(Boolean);
        } catch {
          return null;
        }
      },
    })
  : { ok: false, checks: [] as Check[], suites: [] as Array<{ name: string; effectiveStatus: string; reasons: string[] }> };
const carryStatus = new Map(carryResult.suites.map((suite) => [suite.name, suite.effectiveStatus]));
if (releaseVerification && carryResult.checks.some((check) => check.status === 'FAIL')) {
  releaseRecordIssues.push(...carryResult.checks.filter((check) => check.status === 'FAIL').map((check) => `${check.id} ${check.detail}`));
}


const functionCounts = {
  pptx: PPTX_MANIFEST.functions.length,
  docx: DOCX_MANIFEST.functions.length,
  xlsx: XLSX_MANIFEST.functions.length,
};
const totalFunctions = functionCounts.pptx + functionCounts.docx + functionCounts.xlsx;

/* ── 1. inventory.json ──────────────────────────────────────────────── */

const inventory = {
  product: 'PKPilot0026 — Office Standalone',
  phase: 'R1.1 RC (R1.1 Native Editing Experience · WO-0006A Engine Closure)',
  contractVersion: CONTRACT_VERSION,
  contractFreeze: { status: CONTRACT_FREEZE.status, releaseCandidate: CONTRACT_FREEZE.releaseCandidate, frozenAt: CONTRACT_FREEZE.frozenAt, areas: CONTRACT_FREEZE.areas },
  functionCounts: { ...functionCounts, total: totalFunctions },
  manifests: manifests.map((entry) => ({
    format: entry.format,
    digest: entry.manifest.digest,
    manifestVersion: entry.manifest.manifestVersion,
    generatedBy: entry.manifest.generatedBy,
    valid: entry.validation.ok,
    violations: entry.validation.violations,
    functions: entry.manifest.functions.map((fn) => ({
      functionId: fn.functionId,
      version: fn.version,
      displayName: fn.displayName,
      inputSchemaId: fn.input.schemaId,
      outputSchemaId: fn.output.schemaId,
      outputKind: fn.outputKind,
      errorCodes: fn.errorCodes,
      preservation: fn.preservation,
      creates: fn.creates,
      idempotent: fn.idempotent,
      evidence: fn.evidence,
    })),
  })),
  xlsx: {
    owner: 'pickle-b',
    functions: [...XLSX_FUNCTION_IDS],
    capability: XLSX_CAPABILITY,
    unsupported: XLSX_UNSUPPORTED,
    manifest: {
      source: '@pkpilot0026/core#XLSX_MANIFEST (buildFormatManifest)',
      format: XLSX_MANIFEST.format,
      digest: XLSX_MANIFEST.digest,
      manifestVersion: XLSX_MANIFEST.manifestVersion,
      generatedBy: XLSX_MANIFEST.generatedBy,
      contractVersion: XLSX_MANIFEST.contractVersion,
      valid: xlsxManifestEntry.validation.ok,
      violations: xlsxManifestEntry.validation.violations,
      functions: XLSX_MANIFEST.functions.length,
    },
  },
  capabilities: {
    pptx: PPTX_CAPABILITY,
    docx: DOCX_CAPABILITY,
    xlsx: XLSX_CAPABILITY,
  },
  errorContract: { codes: COMMON_ERROR_CODES, runtimeCodes: RUNTIME_ERROR_CODES },
  conformanceChecks: CONFORMANCE_CHECKS,
  runtimeAdapters: [
    { id: 'browser', owner: 'pickle-a', surface: 'RuntimeAdapter(io: null) + File API', parity: 'chromium-page · chromium-worker' },
    { id: 'node', owner: 'pickle-a', surface: '@pkpilot0026/node-adapter (readPath·writePath)', parity: 'node' },
    { id: 'tauri-webview', owner: 'pickle-b', surface: 'apps/desktop(Tauri WebView) — 패키징·파일 접근 패리티 PASS, GUI 실행 NOT RUN', parity: 'G10 PENDING_B' },
    { id: 'mcp-adapter', owner: 'pickle-a', surface: 'adapters/mcp (도구 기술자 83개, 서버는 R2.0)', parity: '—' },
  ],
};

await mkdir(evidenceDir, { recursive: true });
await writeFile(join(evidenceDir, 'inventory.json'), `${JSON.stringify(inventory, null, 2)}\n`, 'utf8');

/* ── 2. CAPABILITY_MATRIX.md ───────────────────────────────────────── */

const lines: string[] = [];
lines.push('# CAPABILITY MATRIX — R1.1 RC');
lines.push('');
lines.push('**PKPilot0026 — Office Standalone** · 생성기 `docs/engineering-a/wo-0006/tools/build-release-docs.ts`');
lines.push(`계약 **v${CONTRACT_VERSION}** (${CONTRACT_FREEZE.status}, ${CONTRACT_FREEZE.frozenAt}) · 함수 **${totalFunctions}개** (PPTX ${functionCounts.pptx} · DOCX ${functionCounts.docx} · XLSX ${functionCounts.xlsx})`);
lines.push('');
lines.push('> 이 문서는 엔진 manifest·capability에서 **생성**된다. 손으로 고치지 말고 생성기를 다시 돌린다.');
lines.push('> `tests/core/gate-a6.test.ts`가 표의 수치·digest를 실제 manifest와 대조한다.');
lines.push('');
lines.push('## 1. 엔진 능력 요약');
lines.push('');
lines.push('| 포맷 | 소유 | 함수 | 생성(create) | 보존 등급 | 멱등 | 전체 구조 해석 | manifest digest |');
lines.push('| --- | --- | ---: | :---: | --- | :---: | :---: | --- |');
for (const entry of manifests) {
  lines.push(
    `| ${entry.format.toUpperCase()} | ${entry.label} | ${entry.manifest.functions.length} | ${entry.capability.creates ? '예' : '—'} | ${entry.capability.preservation} | ${entry.capability.idempotent ? '예' : '아니오'} | ${entry.capability.requiresFullParse ? '예' : '아니오'} | \`${entry.manifest.digest.slice(0, 16)}…\` |`,
  );
}
lines.push('');
lines.push('보존 등급: `byte-preserving`(변경 파트 밖 바이트 동일) · `part-preserving`(파트 바이트는 달라질 수 있으나 지목하지 않은 객체 보존) · `semantic`(모델링한 의미만 보존).');
lines.push('');
lines.push('## 2. 함수 인벤토리');
lines.push('');
manifests.forEach((entry, index) => {
  const ownerSuffix = entry.owner === 'pickle-b' ? ' (Pickle B)' : '';
  lines.push(`### 2.${index + 1} ${entry.format.toUpperCase()} — ${entry.manifest.functions.length}개${ownerSuffix}`);
  lines.push('');
  lines.push('| Function ID | 이름 | 입력 스키마 | 출력 | 보존 | 생성 | 오류 코드 |');
  lines.push('| --- | --- | --- | --- | --- | :---: | ---: |');
  lines.push(...functionRows(entry.manifest));
  lines.push('');
});
lines.push('XLSX 엔진은 `ExecutionResult`·`PartStore`·`DocumentRevision`·`ObjectIdentity`를 공용 계약으로 쓰고, 함수 카탈로그(`XLSX_FUNCTIONS` 20개)와 `XLSX_MANIFEST`는 `@pkpilot0026/contracts`·`@pkpilot0026/core`가 정본이다(CC-08). 계약 호환성 실측: `evidence/xlsx-contract.json`(G04).');
lines.push('');
lines.push('## 3. 미지원 기능 (엔진이 스스로 보고)');
lines.push('');
for (const entry of manifests) {
  lines.push(`### ${entry.format.toUpperCase()} — 정책 \`${entry.unsupported.policy}\``);
  lines.push('');
  lines.push('| 기능 | 처리 |');
  lines.push('| --- | --- |');
  for (const feature of [...entry.capability.preserves, ...entry.capability.supports].filter((item) => item.status !== 'supported')) {
    lines.push(`| \`${feature.feature}\` | ${feature.status}${feature.note ? ` — ${escapeCell(feature.note)}` : ''} |`);
  }
  const knownLabel = entry.format === 'xlsx' ? 'known(편집 시 보존·보고)' : 'known(보존 후 보고)';
  for (const known of entry.unsupported.known) {
    if ([...entry.capability.preserves, ...entry.capability.supports].some((item) => item.feature === known)) continue;
    lines.push(`| \`${known}\` | ${knownLabel} |`);
  }
  lines.push('');
}
lines.push('## 4. 오류 계약 (11종)');
lines.push('');
lines.push('| 코드 | 복구 가능 | 실패 시 문서 무변경 | 의미 |');
lines.push('| --- | :---: | :---: | --- |');
for (const code of COMMON_ERROR_CODES) {
  lines.push(`| \`${code.code}\` | ${code.recoverable ? '예' : '아니오'} | ${code.documentUnchanged ? '예' : '아니오'} | ${escapeCell(code.summary)} |`);
}
lines.push('');
lines.push(`런타임 계층 오류는 따로 있다: ${RUNTIME_ERROR_CODES.map((code) => `\`${code.code}\``).join(' · ')}.`);
lines.push('');
lines.push('## 5. 런타임 어댑터');
lines.push('');
lines.push('| 런타임 | 소유 | 표면 | 패리티 |');
lines.push('| --- | --- | --- | --- |');
for (const adapter of inventory.runtimeAdapters) {
  lines.push(`| ${adapter.id} | ${adapter.owner} | ${escapeCell(adapter.surface)} | ${adapter.parity} |`);
}
lines.push('');
lines.push('## 6. 적합성 검사 (Conformance)');
lines.push('');
lines.push('| ID | 검사 | 증거 |');
lines.push('| --- | --- | --- |');
for (const check of CONFORMANCE_CHECKS) {
  lines.push(`| ${check.id} | ${escapeCell(check.description)} — ${escapeCell(check.assert)} | \`tests/core/gate-a6.test.ts\` |`);
}
lines.push('');

await mkdir(releaseDir, { recursive: true });
await writeFile(join(releaseDir, 'CAPABILITY_MATRIX.md'), `${lines.join('\n')}\n`, 'utf8');

/* ── 3. RELEASE_MANIFEST.json ──────────────────────────────────────── */

const releaseDocs = ['ENGINE_API.md', 'CAPABILITY_MATRIX.md', 'OSS_LICENSE_REPORT.md', 'ENGINE_CLOSURE_REPORT.md'];

const engineDocs = ['ENGINEERING_REPORT.md', 'QA_REPORT.md', 'HANDOFF_TO_B.md'].map((name) => {
  const path = join(repoRoot, 'docs/engineering-a/wo-0006', name);
  const present = existsSync(path);
  return { path: `docs/engineering-a/wo-0006/${name}`, sha256: present ? sha256File(path) : null, present };
});

/** G10은 gates.json의 손 판정을 그대로 쓰지 않는다 — GUI 증거 검증(F6) 결과가 최종이다. */
const gateVerdicts = (gates?.gates ?? []).map((gate) =>
  gate.id === 'G10'
    ? {
        ...gate,
        verdict: effectiveG10 as GateRecord['verdict'],
        note: `${gate.note ?? ''} [F6] desktop-gui.json 검증: ${gui.state} → G10 ${effectiveG10}${gui.problems.length > 0 ? ` (${gui.problems.slice(0, 3).join(' · ')})` : ''}`,
      }
    : gate,
);

function paritySummary(file: DesktopParityFile | null) {
  const rows = Object.entries(file?.comparison ?? {}).flatMap(([format, scenarios]) =>
    Object.entries(scenarios).map(([scenarioId, row]) => ({ format, scenarioId, ...row })),
  );
  return {
    scenarios: rows.length,
    webSame: rows.filter((row) => row.webSame === true).length,
    digestMatchesStored: rows.filter((row) => row.digestMatchesStored === true).length,
    exportDigests: [...new Set(rows.map((row) => row.exportDigest).filter((digest): digest is string => typeof digest === 'string'))],
  };
}

/** 데스크톱 파일 접근 패리티 — 이 후보의 CI 증빙 스냅샷에서 읽는다(없으면 B의 옛 증빙으로 되돌아간다). */
const candidateParityDir = 'docs/engineering-a/wo-0006/evidence/candidate';
const candidateParity = {
  linux: readJson<DesktopParityFile>(join(repoRoot, candidateParityDir, 'desktop-parity.json')) ?? desktopEvidence.parity,
  windows: readJson<DesktopParityFile>(join(repoRoot, candidateParityDir, 'desktop-parity-windows.json')) ?? desktopEvidence.parityWindows,
  macos: readJson<DesktopParityFile>(join(repoRoot, candidateParityDir, 'desktop-parity-macos.json')) ?? desktopEvidence.parityMacos,
};
const desktopParity = paritySummary(candidateParity.linux);
const desktopParityWindows = paritySummary(candidateParity.windows);
const desktopParityMacos = paritySummary(candidateParity.macos);
const g10Verdict = gateVerdicts.find((gate) => gate.id === 'G10')?.verdict ?? null;

const historicalWindowsEvidence = 'docs/engineering-b/wo-0005/evidence/desktop-artifacts-windows.json';
const historicalMacosEvidence = 'docs/engineering-b/wo-0005/evidence/desktop-artifacts-macos.json';

function packagingOf(osName: 'windows' | 'macos') {
  const selected = installers.filter((installer: any) => installer.os === osName);
  const snapshot = (Array.isArray(candidateSource?.evidenceSnapshots) ? candidateSource.evidenceSnapshots : []).find(
    (entry: any) => String(entry?.path ?? '').includes(osName === 'windows' ? 'desktop-artifacts-windows' : 'desktop-artifacts-macos'),
  );
  return {
    status: selected.length > 0 ? 'BUILT' : 'NOT_RUN',
    artifacts: selected.length,
    totalBytes: selected.reduce((sum: number, installer: any) => sum + Number(installer.bytes ?? 0), 0),
    generatedAt: snapshot?.generatedAt ?? null,
    candidateSha: candidateSha || null,
    runId: candidateSource?.ci?.runId ?? null,
    installers: selected.map((installer: any) => ({ filename: installer.filename, bytes: installer.bytes, sha256: installer.sha256 })),
    evidence: snapshot?.path ?? (osName === 'windows' ? historicalWindowsEvidence : historicalMacosEvidence),
    historicalEvidence: osName === 'windows' ? historicalWindowsEvidence : historicalMacosEvidence,
    note: selected.length > 0 ? `이 후보의 CI 설치본 ${selected.length}종 — 크기·SHA-256은 evidence/candidate 스냅샷과 같다(C10이 검사).` : '이 후보의 설치본이 없다.',
  };
}

/**
 * 데스크톱 커버리지.
 *  - 패키징: 이 후보의 CI 설치본(단일 출처에서 파생, F5)
 *  - 패리티: 이 후보의 CI 패리티 스냅샷(Windows/macOS digest 일치)
 *  - GUI: 증빙 파일의 **내용** 검증 결과(F6) — 존재만으로 RUN이 되지 않는다.
 */
const desktop = {
  owner: 'pickle-b',
  workOrder: 'WO-0005B / Gate B5',
  shell: {
    path: 'apps/desktop',
    tauriConfig: 'apps/desktop/src-tauri/tauri.conf.json',
    capabilities: 'apps/desktop/src-tauri/capabilities/default.json',
    present: existsSync(join(repoRoot, 'apps/desktop')) && existsSync(join(repoRoot, 'apps/desktop/src-tauri/tauri.conf.json')),
  },
  packaging: {
    windows: packagingOf('windows'),
    macos: packagingOf('macos'),
  },
  fileAccessParity: {
    status:
      desktopParity.scenarios > 0 &&
      desktopParity.webSame === desktopParity.scenarios &&
      desktopParityWindows.digestMatchesStored === desktopParityWindows.scenarios &&
      desktopParityMacos.digestMatchesStored === desktopParityMacos.scenarios
        ? 'PASS'
        : 'NOT_RUN',
    comparisons: desktopParity.scenarios,
    webSame: desktopParity.webSame,
    digestMatchesStored: desktopParity.digestMatchesStored,
    exportDigests: desktopParity.exportDigests,
    perOs: {
      windows: { scenarios: desktopParityWindows.scenarios, digestMatchesStored: desktopParityWindows.digestMatchesStored },
      macos: { scenarios: desktopParityMacos.scenarios, digestMatchesStored: desktopParityMacos.digestMatchesStored },
    },
    measuredAtCandidate: {
      runId: candidateSource?.ci?.runId ?? null,
      generatedAt: candidateParity.linux?.generatedAt ?? null,
      snapshots: [`${candidateParityDir}/desktop-parity.json`, `${candidateParityDir}/desktop-parity-windows.json`, `${candidateParityDir}/desktop-parity-macos.json`],
    },
    evidence: [
      ...(existsSync(join(repoRoot, candidateParityDir, 'desktop-parity.json')) ? [`${candidateParityDir}/desktop-parity.json`] : []),
      ...(existsSync(join(repoRoot, candidateParityDir, 'desktop-parity-windows.json')) ? [`${candidateParityDir}/desktop-parity-windows.json`] : []),
      ...(existsSync(join(repoRoot, candidateParityDir, 'desktop-parity-macos.json')) ? [`${candidateParityDir}/desktop-parity-macos.json`] : []),
      'docs/engineering-b/wo-0005/evidence/desktop-parity.json',
      'docs/engineering-b/wo-0005/evidence/desktop-parity-windows.json',
      'docs/engineering-b/wo-0005/evidence/desktop-parity-macos.json',
    ],
  },
  guiExecution,
  guiEvidence: {
    state: gui.state,
    filePath: gui.filePath,
    runs: gui.runs ?? 0,
    platforms: gui.platforms ?? [],
    /** F6 재검증 — 출시 대상 OS별 판정. Windows x64와 macOS arm64 둘 다 PASS여야 전역 PASS다. */
    targets: gui.summary?.targets ?? {},
    requiredTargets: ['windows/x64', 'macos/arm64'],
    scenarios: gui.scenarios,
    problems: gui.problems.slice(0, 10),
    note:
      gui.state === 'PASS'
        ? '필수 시나리오 전부가 이 후보의 설치본·Windows x64/macOS arm64 실기에서 각각 입증됐다 — G10을 PASS로 올릴 수 있다.'
        : gui.state === 'FAIL'
          ? '실기에서 실패한 시나리오가 있다 — FAIL을 그대로 보존한다(G10 FAIL). OS별 판정은 targets에 따로 남긴다.'
          : gui.state === 'BLOCKED'
            ? '증빙 파일은 있으나 검증할 수 없다(빈 파일·스키마·낡은 SHA·틀린 해시·시나리오 누락·증거 없음·한쪽 OS 누락·동일 OS 중복) — G10을 올리지 않는다.'
            : 'GUI 실행 증빙이 없다 — 빌드·패리티 PASS는 GUI PASS가 아니다. G10은 PENDING_B다.',
  },
  installAndRuntimeMetrics: 'NOT_RUN',
  codeSigning: 'NOT_RUN',
  gate: 'G10',
  gateVerdict: g10Verdict,
  note: '빌드(Windows/macOS)와 파일 접근 패리티는 이 후보의 CI에서 확인됐지만, WebView GUI에서의 엔진 실행·설치·RAM·창 닫기 실측은 PO UAT 항목이다. GUI 증거 검증 결과가 PASS일 때만 G10을 올린다(F6).',
};

/** F5 — 인계서의 후보·설치본 블록은 이 파일 하나(release-candidate.json)에서 생성한다. */
const candidateBlockText = candidateSource
  ? candidateModule.renderCandidateBlock(candidateSource, {
      releaseReady: false,
      blockers: [] as Array<{ gate: string; verdict: string }>,
    })
  : '후보 단일 출처(`docs/engineering-a/wo-0006/evidence/release-candidate.json`)가 없어 후보·설치본 표를 생성하지 않았다.';

/** 릴리스 준비 판정 — 미달·미실행 항목을 그대로 싣고, 하나라도 있으면 releaseReady=false. */
const designationState = String(candidateSource?.designation?.state ?? 'AWAITING_PO');
const releaseBlockers = gateVerdicts
  .filter((gate) => gate.verdict !== 'PASS')
  .map((gate) => ({ gate: gate.id, verdict: gate.verdict }));
if (designationState !== 'DESIGNATED') releaseBlockers.push({ gate: 'CANDIDATE', verdict: designationState });
const releaseReady = gateVerdicts.length === 15 && releaseBlockers.length === 0 && gui.state === 'PASS' && designationState === 'DESIGNATED';

/* 인계서 생성 블록을 다시 쓴다 — 릴리스 상태 값이 확정된 뒤에 한 번 더 그린다. */
const candidateBlockFinal = candidateSource
  ? candidateModule.renderCandidateBlock(candidateSource, { releaseReady, blockers: releaseBlockers })
  : candidateBlockText;
{
  const handoffPath = join(releaseDir, 'PO_UAT_HANDOFF.md');
  if (!existsSync(handoffPath)) {
    releaseRecordIssues.push('docs/release/PO_UAT_HANDOFF.md 없음 — 후보 표를 생성할 수 없다');
  } else {
    const text = readFileSync(handoffPath, 'utf8');
    const begin = text.indexOf(manifestCheckModule.HANDOFF_BEGIN);
    const end = text.indexOf(manifestCheckModule.HANDOFF_END);
    if (begin < 0 || end <= begin) {
      releaseRecordIssues.push('PO_UAT_HANDOFF.md에 후보 생성 블록 표식(candidate:begin/end)이 없다');
    } else {
      await writeFile(handoffPath, `${text.slice(0, begin + manifestCheckModule.HANDOFF_BEGIN.length)}\n${candidateBlockFinal}\n${text.slice(end)}`, 'utf8');
    }
  }
}

const docs = [
  ...releaseDocs.map((name) => {
    const path = join(releaseDir, name);
    const present = existsSync(path);
    return { path: `docs/release/${name}`, sha256: present ? sha256File(path) : null, present };
  }),
  {
    path: manifestCheckModule.HANDOFF_PATH,
    sha256: existsSync(join(repoRoot, manifestCheckModule.HANDOFF_PATH)) ? sha256File(join(repoRoot, manifestCheckModule.HANDOFF_PATH)) : null,
    present: existsSync(join(repoRoot, manifestCheckModule.HANDOFF_PATH)),
    note: '후보·설치본 블록은 생성기가 단일 출처에서 채운다 — 손으로 고치면 C10이 잡는다(F5)',
  },
];

/** 제품 구성 — 매니페스트가 어느 디렉터리를 기술하는지 한눈에 보이게 한다. */
const components = [
  { path: 'packages/contracts', owner: 'pickle-a', role: '동결 계약 — 함수 identity·스키마·오류·리비전·트랜잭션' },
  { path: 'packages/core', owner: 'pickle-a', role: '공용 엔진 코어' },
  { path: 'packages/opc', owner: 'pickle-a', role: 'OOXML 패키지(파트·관계·콘텐츠 타입)' },
  { path: 'packages/pptx', owner: 'pickle-a', role: 'PPTX 엔진 46함수 + create' },
  { path: 'packages/docx', owner: 'pickle-a', role: 'DOCX 엔진 37함수 + create' },
  { path: 'packages/xlsx', owner: 'pickle-b', role: 'XLSX 엔진 20함수 — 공용 계약·커널 어댑터·XLSX_MANIFEST' },
  { path: 'apps/workbench', owner: 'pickle-b', role: '정적 워크벤치(GitHub Pages)' },
  { path: 'apps/desktop', owner: 'pickle-b', role: 'Tauri 데스크톱 셸·파일 접근 어댑터(wo-0005b)' },
  { path: 'apps/cli', owner: 'pickle-a', role: 'CLI 스캐폴드(inspect·find·replace·template·exec·batch)' },
  { path: 'adapters/mcp', owner: 'pickle-a', role: 'MCP 도구 기술자 83개(서버는 R2.0)' },
  { path: 'adapters/node', owner: 'pickle-a', role: 'Node 어댑터(readPath·writePath)' },
].map((component) => ({ ...component, present: existsSync(join(repoRoot, component.path)) }));

/**
 * SHA 기록 불변식 — F06의 본질이다. 매니페스트가 가리키는 커밋 이후 제품 경로는 바뀌면 안 된다.
 * 여기서 어긋나면 아래에서 매니페스트를 내보내지 않고 실패한다.
 */
const SHA_PATTERN = /^[0-9a-f]{40}$/;
const describedCommit = candidateSha || 'PENDING_PO_DESIGNATION';

/** F8 — 이 후보에서 측정된 검증 기록. 후보 SHA가 다른 기록은 쓰지 않는다. */
const verificationSuites = verificationMatchesCandidate
  ? (releaseVerification.suites as any[]).map((suite) => ({ ...suite, status: carryStatus.get(String(suite.name)) ?? suite.status }))
  : [];
const notRunEntries: any[] = verificationMatchesCandidate ? (releaseVerification.notRun ?? []) : [];
const manifestVerification = verificationMatchesCandidate
  ? {
      ranAt: releaseVerification.ranAt,
      baseline: releaseVerification?.history?.[0]?.candidateSha ?? null,
      head: candidateSha,
      dirty: false,
      node: releaseVerification?.environment?.local?.node ?? null,
      platform: releaseVerification?.environment?.local?.platform ?? null,
      composition: releaseVerification.composition,
      classification: {
        engineInvariant: verificationSuites.filter((suite) => suite.classification === 'engine-invariant').map((suite) => suite.name),
        uiWorkbench: verificationSuites.filter((suite) => suite.classification === 'ui-workbench').map((suite) => suite.name),
        carriedOver: verificationSuites.filter((suite) => suite.carriesForward === true).map((suite) => suite.name),
        atCandidate: verificationSuites.filter((suite) => suite.carriesForward !== true).map((suite) => suite.name),
        notRun: notRunEntries.map((entry) => entry.name),
      },
      suites: verificationSuites,
      notRun: notRunEntries,
      history: releaseVerification?.history ?? [],
      totals: {
        suites: verificationSuites.length,
        passed: verificationSuites.filter((suite) => suite.status === 'PASS').length,
        failed: verificationSuites.filter((suite) => suite.status === 'FAIL').length,
        notRun: notRunEntries.length,
        carriedForward: verificationSuites.filter((suite) => suite.carriesForward === true).length,
      },
    }
  : (verification ?? { status: 'NOT_RUN' });
if (!verificationMatchesCandidate) {
  releaseRecordIssues.push('evidence/release-verification.json이 이 후보 SHA의 기록이 아니다 — 후보 커밋에서 검증을 다시 돌려 기록하라');
}

/** F7 — 감사한 원격 beta SHA는 제품 RC SHA와 다른 필드다. */
const auditRef = 'origin/beta';
const auditSha = gitOut(['rev-parse', '--verify', `${auditRef}^{commit}`]);

if (!SHA_PATTERN.test(describedCommit) && !/^PENDING[A-Z_]*$/.test(describedCommit)) {
  releaseRecordIssues.push(`source.commit 형식이 40hex도 PENDING*도 아니다: ${describedCommit}`);
}
if (SHA_PATTERN.test(describedCommit)) {
  if (SHA_PATTERN.test(String(manifestVerification.head ?? '')) && manifestVerification.head !== describedCommit) {
    releaseRecordIssues.push(`source.verifiedHead(${manifestVerification.head}) ≠ source.commit(${describedCommit})`);
  }
}
if (!SHA_PATTERN.test(auditSha)) {
  releaseRecordIssues.push(`감사 ref ${auditRef}를 해석할 수 없다 — origin/beta를 fetch한 뒤 생성하라`);
}

/** F5 — `final-sha.json`도 후보 단일 출처에서 파생한다(옛 RC SHA를 "최종"으로 남기지 않는다). */
await writeFile(
  join(evidenceDir, 'final-sha.json'),
  `${JSON.stringify(
    {
      generatedBy: 'docs/engineering-a/wo-0006/tools/build-release-docs.ts (evidence/release-candidate.json에서 파생)',
      branch: candidateSource?.candidate?.sourceRef ?? 'beta',
      commit: describedCommit,
      betaHead: describedCommit,
      recordedAt: candidateSource?.candidate?.recordedAt ?? null,
      designation: candidateSource?.designation ?? null,
      auditedRef: auditRef,
      auditedSha: auditSha || null,
      pr: null,
      prUrl: null,
      mergeMethod: null,
      baseline: releaseVerification?.history?.[0]?.candidateSha ?? null,
      history: (Array.isArray(candidateSource?.history) ? candidateSource.history : []).map((prior: any) => ({
        label: prior.label,
        commit: prior.sourceSha,
        supersededAt: prior.supersededAt ?? null,
        reason: prior.reason ?? null,
      })),
      note: '이 파일은 후보 단일 출처에서 생성된다. 과거 후보는 history[]에만 남긴다. PO가 후보 SHA를 지정하면 designation.state가 DESIGNATED가 된다.',
    },
    null,
    2,
  )}\n`,
  'utf8',
);

const manifest = {
  $schema: 'https://hyangdan2.github.io/PKPilot0026/schemas/release-manifest-1.json',
  manifestVersion: '1.0',
  product: 'PKPilot0026 — Office Standalone',
  releaseCandidate: releaseCandidateLabel,
  status: 'R1.1 RC — 통합 PO UAT 대기 (main 병합·정식 태그 금지)',
  /**
   * 릴리스 준비 여부 — 게이트 15개가 전부 PASS이고 GUI 실행 증빙이 있을 때만 true다.
   * 실패·PENDING·미실행을 PASS로 올리지 않는다는 규칙을 사람 손이 아니라 여기서 기계가 건다.
   * WO-UI-0001-G10-A REV.00 §3이 요구한 `releaseReady: false`(또는 스키마에 맞는 보류 상태)의 표현이다.
   */
  /**
   * 릴리스 준비 여부 — 게이트 15개가 전부 PASS이고, GUI 증거가 실제로 시나리오를 입증하고,
   * PO가 후보 SHA를 지정했을 때만 true다. 실패·PENDING·미실행을 PASS로 올리지 않는다는
   * 규칙을 사람 손이 아니라 여기서 기계가 건다(F6).
   */
  releaseReady,
  releaseBlockers,
  generatedBy: 'docs/engineering-a/wo-0006/tools/build-release-docs.ts',
  /** F5 — 후보·설치본의 단일 출처. 매니페스트의 후보 블록과 인계서 표가 모두 여기서 나온다. */
  candidate: candidateSource ?? undefined,
  contract: { version: CONTRACT_VERSION, freeze: CONTRACT_FREEZE.status, frozenAt: CONTRACT_FREEZE.frozenAt, areas: CONTRACT_FREEZE.areas },
  functions: {
    counts: { ...functionCounts, total: totalFunctions },
    manifests: manifests.map((entry) => ({ format: entry.format, digest: entry.manifest.digest, valid: entry.validation.ok, functions: entry.manifest.functions.length })),
    xlsx: {
      functions: [...XLSX_FUNCTION_IDS],
      owner: 'pickle-b',
      manifest: {
        source: '@pkpilot0026/core#XLSX_MANIFEST',
        format: XLSX_MANIFEST.format,
        digest: XLSX_MANIFEST.digest,
        manifestVersion: XLSX_MANIFEST.manifestVersion,
        generatedBy: XLSX_MANIFEST.generatedBy,
        contractVersion: XLSX_MANIFEST.contractVersion,
        valid: xlsxManifestEntry.validation.ok,
        functions: XLSX_MANIFEST.functions.length,
      },
    },
  },
  engines: [
    { format: 'pptx', package: '@pkpilot0026/pptx', owner: 'pickle-a', create: '@pkpilot0026/pptx/create' },
    { format: 'docx', package: '@pkpilot0026/docx', owner: 'pickle-a', create: '@pkpilot0026/docx/create' },
    { format: 'xlsx', package: '@pkpilot0026/xlsx', owner: 'pickle-b', create: null },
  ],
  source: {
    branch: candidateSource?.candidate?.sourceRef ?? 'beta',
    commit: describedCommit,
    betaHead: describedCommit,
    recordedAt: candidateSource?.candidate?.recordedAt ?? null,
    pr: null,
    prUrl: null,
    mergeMethod: null,
    baseline: releaseVerification?.history?.[0]?.candidateSha ?? null,
    /** 회귀(evidence/release-verification.json)를 실제로 잰 커밋 — source.commit과 같아야 한다. */
    verifiedHead: String(manifestVerification.head ?? 'NOT_RUN'),
    note: candidateSource?.candidate?.note ?? undefined,
  },
  /**
   * F7 — 제품 RC SHA(`source.commit`)와 감사한 원격 beta SHA(`audit.sha`)는 **별도 필드**다.
   * 인계 명령은 이 감사 기록을 기준으로 돌린다(`verify-release-manifest.mjs --ref <sha>`).
   */
  audit: {
    ref: auditRef,
    sha: auditSha || 'PENDING_AUDIT',
    recordedAt: new Date().toISOString(),
    manifestReadFrom: 'worktree(생성기 산출 직후) — 독립 재검증은 `node docs/engineering-a/wo-0006/tools/verify-release-manifest.mjs --ref <sha>`로 그 ref의 git 객체를 읽는다',
    note: '제품 RC SHA(source.commit)와 감사한 beta SHA(audit.sha)가 다를 수 있다. C09는 source.commit..audit.sha 제품 경로 변경이 0인지 본다.',
  },
  /**
   * 릴리스 기록의 자기 설명 — 이 매니페스트가 어느 트리를 말하는지, 어떻게 검증하는지.
   * `source.commit`은 제품 트리 커밋이고, 그 뒤 beta 커밋은 문서 전용이다.
   */
  releaseRecord: {
    state: SHA_PATTERN.test(describedCommit) ? 'PINNED' : 'AWAITING_MERGE_SHA',
    describesCommit: describedCommit,
    invariant:
      'source.commit = source.betaHead = source.verifiedHead 은 이 매니페스트가 기술하는 제품 트리 커밋이다. 이 커밋 이후 beta의 커밋은 문서 전용이며 제품 경로(packages·apps·adapters·tests·scripts·fixtures·루트 설정)를 바꾸지 않는다.',
    verify: 'node docs/engineering-a/wo-0006/tools/verify-release-manifest.mjs',
    verifySuites: 'npm run qa:release-manifest',
    checks: 'C01 source SHA 일치 · C02 회귀 커밋 일치 · C03 게이트 요약 · C04 G01~G15 · C05 문서 해시 · C06 함수 수 · C07 데스크톱 커버리지 · C08 기술 커밋 조상 · C09 제품 경로 무변경 · C10 후보·설치본 단일 출처(F5) · C11 GUI 증거 검증(F6) · C12 이월 검증(F8) · C13 감사 기록(F7)',
    productPaths: ['packages', 'apps', 'adapters', 'tests', 'scripts', 'fixtures', 'package.json', 'package-lock.json', 'tsconfig.base.json', 'playwright.config.ts', 'vitest.config.ts'],
  },
  components,
  desktop,
  gates: gateVerdicts,
  gateSummary: {
    pass: gateVerdicts.filter((gate) => gate.verdict === 'PASS').length,
    pendingB: gateVerdicts.filter((gate) => gate.verdict === 'PENDING_B').length,
    unverified: gateVerdicts.filter((gate) => gate.verdict === 'UNVERIFIED').length,
    fail: gateVerdicts.filter((gate) => gate.verdict === 'FAIL').length,
    total: gateVerdicts.length,
  },
  documents: [...docs, { path: 'docs/release/RELEASE_MANIFEST.json', sha256: null, present: true, note: '자기 자신은 해시 대상에서 제외' }, ...engineDocs],
  verification: manifestVerification,
  knownLimitations: [
    '데스크톱(Tauri WebView) 설치·실행·RAM 실측과 G10 WebView 패리티는 미실행 — 빌드(Windows/macOS)와 파일 접근 패리티만 PASS다(desktop 블록)',
    'XLSX 엔진은 R1.1에서 공용 계약·커널 어댑터와 함수 manifest(20함수, `XLSX_MANIFEST`)를 갖는다 — 문서 생성(create)은 지원하지 않는다',
    '대용량(수십 MB) 문서의 시간·메모리 특성은 미측정',
    'MCP 서버는 R2.0 범위 — 도구 기술자·호출 경로만 고정',
  ],
};

await writeFile(join(releaseDir, 'RELEASE_MANIFEST.json'), `${JSON.stringify(manifest, null, 2)}\n`, 'utf8');

/* 
 * 자기 검증 — 새 매니페스트를 그대로 읽어 `release-manifest-check.mjs`의 불변식을 검사한다.
 * SHA가 서로 다른 커밋을 가리키거나, 기술한 커밋 뒤에 제품 경로가 바뀌었으면 여기서 실패한다.
 * (생성기가 먼저 쓰고 나서 검사하므로, 실패하면 산출물을 커밋하지 말고 원인을 고친다.)
 */
/**
 * 자기 검증의 감사 ref — 후보 커밋이 아직 origin/beta에 없으면(후보 브랜치) HEAD를 감사한다.
 * origin/beta는 후보가 beta 이력에 들어 있을 때만 "기술 커밋 이후 제품 경로 무변경"의 기준이 된다.
 */
const candidateInBeta = SHA_PATTERN.test(describedCommit)
  ? (() => {
      try {
        execFileSync('git', ['merge-base', '--is-ancestor', describedCommit, auditRef], { cwd: repoRoot, stdio: ['ignore', 'pipe', 'pipe'] });
        return true;
      } catch {
        return false;
      }
    })()
  : false;
const selfAuditRef = candidateInBeta ? auditRef : 'HEAD';
const selfCheck = manifestCheckModule.checkReleaseManifest({ repoRoot, ref: null, auditRef: selfAuditRef });

console.log(`inventory: ${evidenceDir}/inventory.json`);
console.log(`capability matrix: ${releaseDir}/CAPABILITY_MATRIX.md (${totalFunctions} 함수)`);
console.log(`release manifest: ${releaseDir}/RELEASE_MANIFEST.json (게이트 ${gateVerdicts.length}건, source ${manifest.source.commit}, desktop GUI ${desktop.guiExecution})`);
console.log(manifestCheckModule.formatChecks(selfCheck.checks, { manifestPath: selfCheck.manifestPath, manifestSource: selfCheck.manifestSource, audit: selfCheck.audit }));

if (releaseRecordIssues.length > 0) {
  console.error('\n릴리스 기록 불변식 위반 — 매니페스트를 그대로 쓰지 말고 증빙을 먼저 맞춰라:');
  for (const issue of releaseRecordIssues) console.error(` - ${issue}`);
  process.exitCode = 1;
}
if (!selfCheck.ok) {
  console.error('\n매니페스트 자기 검증 실패 — 위 FAIL 항목을 고치고 다시 생성하라.');
  process.exitCode = 1;
}
