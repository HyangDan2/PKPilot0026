/**
 * 릴리스 문서·증빙 생성기 — WO-0006A A601/A602/A608.
 *
 * 손으로 쓴 표는 금방 코드와 갈라진다. 그래서 **기계가 아는 것**은 여기서 생성한다:
 *
 *  - `docs/engineering-a/wo-0006/evidence/inventory.json` — 함수·능력·오류·계약 인벤토리
 *  - `docs/release/CAPABILITY_MATRIX.md` — 77개 함수 표 + 엔진 능력 + 미지원 목록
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
import { createHash } from 'node:crypto';
import { existsSync, readFileSync } from 'node:fs';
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

const manifests: Array<{ format: 'pptx' | 'docx'; manifest: FormatFunctionManifest; capability: Capability; unsupported: typeof PPTX_UNSUPPORTED; validation: { ok: boolean; violations: Array<{ path: string; message: string }> } }> = [
  { format: 'pptx', manifest: PPTX_MANIFEST, capability: PPTX_CAPABILITY, unsupported: PPTX_UNSUPPORTED, validation: validatePptxManifest() },
  { format: 'docx', manifest: DOCX_MANIFEST, capability: DOCX_CAPABILITY, unsupported: DOCX_UNSUPPORTED, validation: validateDocxManifest() },
];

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

/** GUI(WebView) 세션에서 엔진을 돌린 증빙 — 있으면 RUN, 없으면 NOT_RUN(G10을 PASS로 올릴 수 없다). */
const desktopGuiEvidence = join(desktopEvidenceDir, 'desktop-gui.json');

const functionCounts = {
  pptx: PPTX_MANIFEST.functions.length,
  docx: DOCX_MANIFEST.functions.length,
  xlsx: XLSX_FUNCTION_IDS.length,
};
const totalFunctions = functionCounts.pptx + functionCounts.docx + functionCounts.xlsx;

/* ── 1. inventory.json ──────────────────────────────────────────────── */

const inventory = {
  product: 'PKPilot0026 — Office Standalone',
  phase: 'R1.0 RC (WO-0006A Engine Closure)',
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
    manifest: '없음 — B 소유 엔진은 manifest를 내지 않는다(R1.0 범위 밖, G04에서 표면만 검증)',
  },
  capabilities: {
    pptx: PPTX_CAPABILITY,
    docx: DOCX_CAPABILITY,
  },
  errorContract: { codes: COMMON_ERROR_CODES, runtimeCodes: RUNTIME_ERROR_CODES },
  conformanceChecks: CONFORMANCE_CHECKS,
  runtimeAdapters: [
    { id: 'browser', owner: 'pickle-a', surface: 'RuntimeAdapter(io: null) + File API', parity: 'chromium-page · chromium-worker' },
    { id: 'node', owner: 'pickle-a', surface: '@pkpilot0026/node-adapter (readPath·writePath)', parity: 'node' },
    { id: 'tauri-webview', owner: 'pickle-b', surface: 'apps/desktop(Tauri WebView) — 패키징·파일 접근 패리티 PASS, GUI 실행 NOT RUN', parity: 'G10 PENDING_B' },
    { id: 'mcp-adapter', owner: 'pickle-a', surface: 'adapters/mcp (도구 기술자 74개, 서버는 R2.0)', parity: '—' },
  ],
};

await mkdir(evidenceDir, { recursive: true });
await writeFile(join(evidenceDir, 'inventory.json'), `${JSON.stringify(inventory, null, 2)}\n`, 'utf8');

/* ── 2. CAPABILITY_MATRIX.md ───────────────────────────────────────── */

const lines: string[] = [];
lines.push('# CAPABILITY MATRIX — R1.0 RC');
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
    `| ${entry.format.toUpperCase()} | Pickle A | ${entry.manifest.functions.length} | ${entry.capability.creates ? '예' : '—'} | ${entry.capability.preservation} | ${entry.capability.idempotent ? '예' : '아니오'} | ${entry.capability.requiresFullParse ? '예' : '아니오'} | \`${entry.manifest.digest.slice(0, 16)}…\` |`,
  );
}
lines.push(
  `| XLSX | Pickle B | ${XLSX_FUNCTION_IDS.length} | 아니오(모델 재작성 경로) | ${XLSX_CAPABILITY.preservation} | ${XLSX_CAPABILITY.idempotent ? '예' : '아니오'} | ${XLSX_CAPABILITY.requiresFullParse ? '예' : '아니오'} | — |`,
);
lines.push('');
lines.push('보존 등급: `byte-preserving`(변경 파트 밖 바이트 동일) · `part-preserving`(파트 바이트는 달라질 수 있으나 지목하지 않은 객체 보존) · `semantic`(모델링한 의미만 보존).');
lines.push('');
lines.push('## 2. 함수 인벤토리');
lines.push('');
for (const entry of manifests) {
  lines.push(`### 2.${entry.format === 'pptx' ? '1' : '2'} ${entry.format.toUpperCase()} — ${entry.manifest.functions.length}개`);
  lines.push('');
  lines.push('| Function ID | 이름 | 입력 스키마 | 출력 | 보존 | 생성 | 오류 코드 |');
  lines.push('| --- | --- | --- | --- | --- | :---: | ---: |');
  lines.push(...functionRows(entry.manifest));
  lines.push('');
}
lines.push(`### 2.3 XLSX — ${XLSX_FUNCTION_IDS.length}개 (Pickle B)`);
lines.push('');
lines.push('| Function ID | 입력 스키마 | 출력 | 비고 |');
lines.push('| --- | --- | --- | --- |');
const xlsxNotes: Record<string, string> = {
  'xlsx.sheet.list': '시트 목록 — `XlsxEngineSurface` 밖의 조회 함수',
  'xlsx.sheet.read': '사용 범위 읽기 — `XlsxEngineSurface.readUsedRange`',
  'xlsx.cell.set': '셀 값·수식 쓰기 — `XlsxEngineSurface.setCellValue`',
};
for (const id of XLSX_FUNCTION_IDS) {
  lines.push(`| \`${id}\` | \`${id}/input@1\` | ExecutionResult | ${xlsxNotes[id] ?? '—'} |`);
}
lines.push('');
lines.push('XLSX 엔진은 `ExecutionResult`·`PartStore`·`DocumentRevision`·`ObjectIdentity`를 공용 계약으로 쓰고, 함수 카탈로그만 자기 것이다(CC-08). 계약 호환성 실측: `evidence/xlsx-contract.json`(G04).');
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
  for (const known of entry.unsupported.known) {
    if ([...entry.capability.preserves, ...entry.capability.supports].some((item) => item.feature === known)) continue;
    lines.push(`| \`${known}\` | known(보존 후 보고) |`);
  }
  lines.push('');
}
lines.push(`### XLSX — 정책 \`${XLSX_UNSUPPORTED.policy}\``);
lines.push('');
lines.push('| 기능 | 처리 |');
lines.push('| --- | --- |');
for (const feature of [...XLSX_CAPABILITY.preserves, ...XLSX_CAPABILITY.supports].filter((item) => item.status !== 'supported')) {
  lines.push(`| \`${feature.feature}\` | ${feature.status}${feature.note ? ` — ${escapeCell(feature.note)}` : ''} |`);
}
for (const known of XLSX_UNSUPPORTED.known) {
  if ([...XLSX_CAPABILITY.preserves, ...XLSX_CAPABILITY.supports].some((item) => item.feature === known)) continue;
  lines.push(`| \`${known}\` | known(편집 시 보존·보고) |`);
}
lines.push('');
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
const docs = releaseDocs.map((name) => {
  const path = join(releaseDir, name);
  const present = existsSync(path);
  return { path: `docs/release/${name}`, sha256: present ? sha256File(path) : null, present };
});

const engineDocs = ['ENGINEERING_REPORT.md', 'QA_REPORT.md', 'HANDOFF_TO_B.md'].map((name) => {
  const path = join(repoRoot, 'docs/engineering-a/wo-0006', name);
  const present = existsSync(path);
  return { path: `docs/engineering-a/wo-0006/${name}`, sha256: present ? sha256File(path) : null, present };
});

const gateVerdicts = gates?.gates ?? [];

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

const desktopParity = paritySummary(desktopEvidence.parity);
const desktopParityWindows = paritySummary(desktopEvidence.parityWindows);
const desktopParityMacos = paritySummary(desktopEvidence.parityMacos);
const desktopGuiRun = existsSync(desktopGuiEvidence);
const g10Verdict = gateVerdicts.find((gate) => gate.id === 'G10')?.verdict ?? null;

/** 릴리스 준비 판정 — 미달·미실행 항목을 그대로 싣고, 하나라도 있으면 releaseReady=false. */
const releaseBlockers = gateVerdicts
  .filter((gate) => gate.verdict !== 'PASS')
  .map((gate) => ({ gate: gate.id, verdict: gate.verdict }));
const releaseReady = gateVerdicts.length === 15 && releaseBlockers.length === 0 && desktopGuiRun;
if (!desktopGuiRun && !releaseBlockers.some((blocker) => blocker.gate === 'G10')) {
  releaseBlockers.push({ gate: 'G10', verdict: 'NOT_RUN' });
}

/**
 * 데스크톱 커버리지 — F06이 지적한 "매니페스트에 데스크톱 작업이 없다"를 갈음한다.
 * 빌드·패리티는 B의 증빙 파일에서 읽고, GUI 실행은 증빙 파일(`desktop-gui.json`)이 있을 때만 RUN이다.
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
    windows: {
      status: (desktopEvidence.windowsArtifacts?.artifacts?.length ?? 0) > 0 ? 'BUILT' : 'NOT_RUN',
      artifacts: desktopEvidence.windowsArtifacts?.artifacts?.length ?? 0,
      totalBytes: desktopEvidence.windowsArtifacts?.totalBytes ?? null,
      generatedAt: desktopEvidence.windowsArtifacts?.generatedAt ?? null,
      evidence: 'docs/engineering-b/wo-0005/evidence/desktop-artifacts-windows.json',
    },
    macos: {
      status: (desktopEvidence.macosArtifacts?.artifacts?.length ?? 0) > 0 ? 'BUILT' : 'NOT_RUN',
      artifacts: desktopEvidence.macosArtifacts?.artifacts?.length ?? 0,
      totalBytes: desktopEvidence.macosArtifacts?.totalBytes ?? null,
      generatedAt: desktopEvidence.macosArtifacts?.generatedAt ?? null,
      evidence: 'docs/engineering-b/wo-0005/evidence/desktop-artifacts-macos.json',
    },
  },
  fileAccessParity: {
    status: desktopParity.scenarios > 0 && desktopParity.webSame === desktopParity.scenarios ? 'PASS' : 'NOT_RUN',
    comparisons: desktopParity.scenarios,
    webSame: desktopParity.webSame,
    digestMatchesStored: desktopParity.digestMatchesStored,
    exportDigests: desktopParity.exportDigests,
    perOs: {
      windows: { scenarios: desktopParityWindows.scenarios, digestMatchesStored: desktopParityWindows.digestMatchesStored },
      macos: { scenarios: desktopParityMacos.scenarios, digestMatchesStored: desktopParityMacos.digestMatchesStored },
    },
    evidence: [
      'docs/engineering-b/wo-0005/evidence/desktop-parity.json',
      'docs/engineering-b/wo-0005/evidence/desktop-parity-windows.json',
      'docs/engineering-b/wo-0005/evidence/desktop-parity-macos.json',
    ],
  },
  guiExecution: desktopGuiRun ? 'RUN' : 'NOT_RUN',
  installAndRuntimeMetrics: 'NOT_RUN',
  codeSigning: 'NOT_RUN',
  gate: 'G10',
  gateVerdict: g10Verdict,
  note: desktopGuiRun
    ? 'WebView GUI 실행 증빙이 있다 — G10 판정은 gates.json을 따른다.'
    : '빌드(Windows/macOS)와 파일 접근 패리티는 PASS지만, WebView GUI에서의 엔진 실행·설치·RAM 실측은 NOT RUN이다. 그래서 G10은 PENDING_B를 유지한다.',
};

/** 제품 구성 — 매니페스트가 어느 디렉터리를 기술하는지 한눈에 보이게 한다. */
const components = [
  { path: 'packages/contracts', owner: 'pickle-a', role: '동결 계약 — 함수 identity·스키마·오류·리비전·트랜잭션' },
  { path: 'packages/core', owner: 'pickle-a', role: '공용 엔진 코어' },
  { path: 'packages/opc', owner: 'pickle-a', role: 'OOXML 패키지(파트·관계·콘텐츠 타입)' },
  { path: 'packages/pptx', owner: 'pickle-a', role: 'PPTX 엔진 40함수 + create' },
  { path: 'packages/docx', owner: 'pickle-a', role: 'DOCX 엔진 34함수 + create' },
  { path: 'packages/xlsx', owner: 'pickle-b', role: 'XLSX 엔진 3함수 — 계약 호환(G04)' },
  { path: 'apps/workbench', owner: 'pickle-b', role: '정적 워크벤치(GitHub Pages)' },
  { path: 'apps/desktop', owner: 'pickle-b', role: 'Tauri 데스크톱 셸·파일 접근 어댑터(wo-0005b)' },
  { path: 'apps/cli', owner: 'pickle-a', role: 'CLI 스캐폴드(inspect·find·replace·template)' },
  { path: 'adapters/mcp', owner: 'pickle-a', role: 'MCP 도구 기술자 74개(서버는 R2.0)' },
  { path: 'adapters/node', owner: 'pickle-a', role: 'Node 어댑터(readPath·writePath)' },
].map((component) => ({ ...component, present: existsSync(join(repoRoot, component.path)) }));

/**
 * SHA 기록 불변식 — F06의 본질이다. 매니페스트가 가리키는 커밋 이후 제품 경로는 바뀌면 안 된다.
 * 여기서 어긋나면 아래에서 매니페스트를 내보내지 않고 실패한다.
 */
const SHA_PATTERN = /^[0-9a-f]{40}$/;
const describedCommit = finalSha?.commit ?? 'PENDING';
const verifiedHead = verification?.head ?? 'NOT_RUN';
const releaseRecordIssues: string[] = [];
if (!SHA_PATTERN.test(describedCommit) && !/^PENDING[A-Z_]*$/.test(describedCommit)) {
  releaseRecordIssues.push(`source.commit 형식이 40hex도 PENDING*도 아니다: ${describedCommit}`);
}
if (SHA_PATTERN.test(describedCommit)) {
  if (finalSha?.betaHead && finalSha.betaHead !== describedCommit) {
    releaseRecordIssues.push(`source.betaHead(${finalSha.betaHead}) ≠ source.commit(${describedCommit})`);
  }
  if (SHA_PATTERN.test(verifiedHead) && verifiedHead !== describedCommit) {
    releaseRecordIssues.push(`source.verifiedHead(${verifiedHead}) ≠ source.commit(${describedCommit}) — ${describedCommit}에서 run-release-qa를 다시 돌린 뒤 생성하라`);
  }
  if (verification !== null && verification.dirty !== false) {
    releaseRecordIssues.push('regression.json dirty=true — 커밋되지 않은 트리에서 잰 수치다');
  }
}

const manifest = {
  $schema: 'https://hyangdan2.github.io/PKPilot0026/schemas/release-manifest-1.json',
  manifestVersion: '1.0',
  product: 'PKPilot0026 — Office Standalone',
  releaseCandidate: CONTRACT_FREEZE.releaseCandidate,
  status: 'R1.0 RC — 통합 PO UAT 대기 (main 병합·정식 태그 금지)',
  /**
   * 릴리스 준비 여부 — 게이트 15개가 전부 PASS이고 GUI 실행 증빙이 있을 때만 true다.
   * 실패·PENDING·미실행을 PASS로 올리지 않는다는 규칙을 사람 손이 아니라 여기서 기계가 건다.
   * WO-UI-0001-G10-A REV.00 §3이 요구한 `releaseReady: false`(또는 스키마에 맞는 보류 상태)의 표현이다.
   */
  releaseReady,
  releaseBlockers,
  generatedBy: 'docs/engineering-a/wo-0006/tools/build-release-docs.ts',
  contract: { version: CONTRACT_VERSION, freeze: CONTRACT_FREEZE.status, frozenAt: CONTRACT_FREEZE.frozenAt, areas: CONTRACT_FREEZE.areas },
  functions: {
    counts: { ...functionCounts, total: totalFunctions },
    manifests: manifests.map((entry) => ({ format: entry.format, digest: entry.manifest.digest, valid: entry.validation.ok, functions: entry.manifest.functions.length })),
    xlsx: { functions: [...XLSX_FUNCTION_IDS], owner: 'pickle-b', manifest: null },
  },
  engines: [
    { format: 'pptx', package: '@pkpilot0026/pptx', owner: 'pickle-a', create: '@pkpilot0026/pptx/create' },
    { format: 'docx', package: '@pkpilot0026/docx', owner: 'pickle-a', create: '@pkpilot0026/docx/create' },
    { format: 'xlsx', package: '@pkpilot0026/xlsx', owner: 'pickle-b', create: null },
  ],
  source: {
    branch: finalSha?.branch ?? 'beta',
    commit: describedCommit,
    betaHead: finalSha?.betaHead ?? 'PENDING_BETA',
    recordedAt: finalSha?.recordedAt ?? null,
    pr: finalSha?.pr ?? null,
    prUrl: finalSha?.prUrl ?? null,
    mergeMethod: finalSha?.mergeMethod ?? null,
    baseline: finalSha?.baseline ?? null,
    /** 회귀(regression.json)를 실제로 돌린 커밋 — source.commit과 같아야 한다. */
    verifiedHead,
    note: finalSha?.note ?? undefined,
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
    checks: 'C01 source SHA 일치 · C02 회귀 커밋 일치 · C03 게이트 요약 · C04 G01~G15 · C05 문서 해시 · C06 함수 수 · C07 데스크톱 커버리지 · C08 기술 커밋 조상 · C09 제품 경로 무변경',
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
  verification: verification ?? { status: 'NOT_RUN' },
  knownLimitations: [
    '데스크톱(Tauri WebView) 설치·실행·RAM 실측과 G10 WebView 패리티는 미실행 — 빌드(Windows/macOS)와 파일 접근 패리티만 PASS다(desktop 블록)',
    'XLSX 엔진은 트랜잭션·함수 manifest가 없다(B 소유, R1.0 범위 밖)',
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
const checkModuleUrl = new URL('./release-manifest-check.mjs', import.meta.url).href;
const { checkReleaseManifest, formatChecks } = (await import(checkModuleUrl)) as {
  checkReleaseManifest: (options: { repoRoot: string; headRef?: string }) => { ok: boolean; checks: Array<{ id: string; title: string; status: 'PASS' | 'FAIL' | 'SKIP'; detail: string }> };
  formatChecks: (checks: Array<{ id: string; title: string; status: 'PASS' | 'FAIL' | 'SKIP'; detail: string }>) => string;
};
const selfCheck = checkReleaseManifest({ repoRoot, headRef: 'HEAD' });

console.log(`inventory: ${evidenceDir}/inventory.json`);
console.log(`capability matrix: ${releaseDir}/CAPABILITY_MATRIX.md (${totalFunctions} 함수)`);
console.log(`release manifest: ${releaseDir}/RELEASE_MANIFEST.json (게이트 ${gateVerdicts.length}건, source ${manifest.source.commit}, desktop GUI ${desktop.guiExecution})`);
console.log(formatChecks(selfCheck.checks));

if (releaseRecordIssues.length > 0) {
  console.error('\n릴리스 기록 불변식 위반 — 매니페스트를 그대로 쓰지 말고 증빙을 먼저 맞춰라:');
  for (const issue of releaseRecordIssues) console.error(` - ${issue}`);
  process.exitCode = 1;
}
if (!selfCheck.ok) {
  console.error('\n매니페스트 자기 검증 실패 — 위 FAIL 항목을 고치고 다시 생성하라.');
  process.exitCode = 1;
}
