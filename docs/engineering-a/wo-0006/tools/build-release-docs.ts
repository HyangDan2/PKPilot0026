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
  commit: string;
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
    { id: 'tauri-webview', owner: 'pickle-b', surface: 'apps/desktop(WebView) — 실행 UNVERIFIED', parity: 'G10 PENDING_B' },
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
const manifest = {
  $schema: 'https://hyangdan2.github.io/PKPilot0026/schemas/release-manifest-1.json',
  manifestVersion: '1.0',
  product: 'PKPilot0026 — Office Standalone',
  releaseCandidate: CONTRACT_FREEZE.releaseCandidate,
  status: 'R1.0 RC — 통합 PO UAT 대기 (main 병합·정식 태그 금지)',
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
    branch: finalSha?.branch ?? 'feat/wo-0006-a',
    commit: finalSha?.commit ?? 'PENDING',
    betaHead: finalSha?.betaHead ?? 'PENDING_BETA',
    recordedAt: finalSha?.recordedAt ?? null,
    pr: finalSha?.pr ?? null,
    prUrl: finalSha?.prUrl ?? null,
    mergeMethod: finalSha?.mergeMethod ?? null,
    baseline: finalSha?.baseline ?? null,
    /** 증빙(regression.json)을 실제로 실행한 커밋 — 엔진 커밋과 다를 수 있다(문서 후속 커밋). */
    verifiedHead: verification?.head ?? 'NOT_RUN',
  },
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
    '데스크톱(Tauri WebView) 실행·패키징은 B/PO 환경 검증 대상(G10)',
    'XLSX 엔진은 트랜잭션·함수 manifest가 없다(B 소유, R1.0 범위 밖)',
    '대용량(수십 MB) 문서의 시간·메모리 특성은 미측정',
    'MCP 서버는 R2.0 범위 — 도구 기술자·호출 경로만 고정',
  ],
};

await writeFile(join(releaseDir, 'RELEASE_MANIFEST.json'), `${JSON.stringify(manifest, null, 2)}\n`, 'utf8');

console.log(`inventory: ${evidenceDir}/inventory.json`);
console.log(`capability matrix: ${releaseDir}/CAPABILITY_MATRIX.md (${totalFunctions} 함수)`);
console.log(`release manifest: ${releaseDir}/RELEASE_MANIFEST.json (게이트 ${gateVerdicts.length}건, source ${manifest.source.commit})`);
