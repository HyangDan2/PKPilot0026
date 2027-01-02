/**
 * Gate A6 — Final Engineering Gate (WO-0006A A601~A610, G01~G15).
 *
 * 여기서 확인하는 것:
 *  1. 계약 동결(A604) — 버전·영역·소스가 고정되고 manifest digest가 재현된다
 *  2. 함수 인벤토리·Capability Matrix(A601/A602) — 77함수, 스키마 물질화, 미지원 보고
 *  3. 엔진 독립 실행과 PPTX·DOCX 왕복(G01~G03), 보존·무결성(G05/G07)
 *  4. XLSX 계약 호환(G04) — B 엔진을 공용 계약으로 관측(14/14, WO-0004B 수정 후 전건 PASS)
 *  5. 트랜잭션·리비전(G06), 런타임 패리티 증거(G08), 보안(G11)
 *  6. OSS 라이선스(G12), 릴리스 문서·매니페스트 정합(G14), 최종 SHA 자리(G15)
 *  7. B 보고 결함 교정(A610) — 'part' 범위의 append-only 생성 연산
 *
 * 브라우저·Worker·Workbench 페이지 4런타임 패리티의 원본 관측은
 * `docs/engineering-a/wo-0005/evidence/parity.json`이고, 여기서는 그 증거의 형식과
 * 수치를 검사한다(재실행은 `npm run qa:parity`).
 */
import { createHash } from 'node:crypto';
import { existsSync, readFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import {
  COMMON_ERROR_CODES,
  CONFORMANCE_CHECKS,
  CONTRACT_AMENDMENTS,
  CONTRACT_FREEZE,
  CONTRACT_FREEZE_HISTORY,
  CONTRACT_FROZEN_AREAS,
  CONTRACT_FROZEN_SOURCES,
  CONTRACT_VERSION,
  DEFAULT_EXECUTION_LIMITS,
  XLSX_FUNCTIONS,
  XLSX_INPUT_SCHEMAS,
  type FormatFunctionManifest,
} from '@pkpilot0026/contracts';
import { XLSX_MANIFEST, validateXlsxManifest } from '@pkpilot0026/core';
import { unzipMap } from '@pkpilot0026/opc';
import { PPTX_FUNCTIONS, PPTX_MANIFEST, PptxDocument, validatePptxManifest } from '@pkpilot0026/pptx';
import { DOCX_FUNCTIONS, DOCX_INPUT_SCHEMAS, DOCX_MANIFEST, DocxDocument, validateDocxManifest } from '@pkpilot0026/docx';
import { XLSX_FUNCTION_IDS, XlsxDocument, xlsxEngine } from '@pkpilot0026/xlsx/session';
import { createPptx } from '@pkpilot0026/pptx/create';
import { createDocx } from '@pkpilot0026/docx/create';

import { verifyXlsxContract } from '../support/xlsx-contract.js';

const repoRoot = resolve(fileURLToPath(new URL('../..', import.meta.url)));
const bytesOf = (relative: string): Uint8Array => new Uint8Array(readFileSync(join(repoRoot, relative)));
const sha256 = (bytes: Uint8Array): string => createHash('sha256').update(bytes).digest('hex');

const PPTX = bytesOf('fixtures/pptx/complex-deck.pptx');
const DOCX = bytesOf('fixtures/docx/complex-report.docx');

/**
 * Contract v1.1.0 additive 개정으로 추가된 26함수(승인 `#issuecomment-7887858525`).
 * 후보 고정 전(`amending`)에는 Capability Matrix·매니페스트가 R1.0 RC(77함수) 기록을 보존하므로
 * R1.0 기록과 대조할 때는 이 목록을 제외한다(고정 후 생성기 재생성 시 103함수 전수 대조).
 */
const R11_NEW_FUNCTIONS: ReadonlySet<string> = new Set([
  // PPTX +6
  'pptx.text.edit',
  'pptx.paragraph.insert',
  'pptx.paragraph.split',
  'pptx.paragraph.merge',
  'pptx.shape.setZOrder',
  'pptx.shape.duplicate',
  // DOCX +3
  'docx.text.edit',
  'docx.paragraph.split',
  'docx.paragraph.merge',
  // XLSX +17
  'xlsx.range.set',
  'xlsx.range.clear',
  'xlsx.range.style',
  'xlsx.range.merge',
  'xlsx.range.unmerge',
  'xlsx.sheet.add',
  'xlsx.sheet.rename',
  'xlsx.sheet.remove',
  'xlsx.history.undo',
  'xlsx.history.redo',
  'xlsx.history.state',
  'xlsx.transaction.begin',
  'xlsx.transaction.apply',
  'xlsx.transaction.commit',
  'xlsx.transaction.abort',
  'xlsx.transaction.status',
  'xlsx.batch.execute',
]);

const evidencePath = (name: string): string => join(repoRoot, 'docs/engineering-a/wo-0006/evidence', name);
const readEvidence = <T>(name: string): T => JSON.parse(readFileSync(evidencePath(name), 'utf8')) as T;

/** 실제로 바이트가 달라진 파트를 원본·산출물 비교로 독립 계산한다. */
function diffParts(before: Uint8Array, after: Uint8Array): { changed: string[]; added: string[]; removed: string[] } {
  const left = unzipMap(before);
  const right = unzipMap(after);
  const changed: string[] = [];
  const added: string[] = [];
  const removed: string[] = [];
  for (const [name, bytes] of left) {
    const other = right.get(name);
    if (other === undefined) removed.push(name);
    else if (sha256(bytes) !== sha256(other)) changed.push(name);
  }
  for (const name of right.keys()) if (!left.has(name)) added.push(name);
  return { changed: changed.sort(), added: added.sort(), removed: removed.sort() };
}

/* ──────────────────────────────────────────────────────────────────── */
/* A604 — Common Contract Freeze                                        */
/* ──────────────────────────────────────────────────────────────────── */

describe('Gate A6 — A604 계약 동결', () => {
  it('계약 1.3.0은 R1.3-RC1 amending(후보 고정 전)이고, R1.0·R1.1·R1.2 동결 기록이 보존된다', () => {
    expect(CONTRACT_VERSION).toBe('1.3.0');
    expect(CONTRACT_FREEZE.version).toBe(CONTRACT_VERSION);
    expect(CONTRACT_FREEZE.releaseCandidate).toBe('R1.3-RC1');
    expect(CONTRACT_FREEZE.status).toBe('amending');
    expect(CONTRACT_FREEZE.frozenAt).toBeNull();
    // candidateSha는 커밋이 자기 SHA를 담을 수 없어 선택 필드다 — 있다면 40hex여야 한다.
    if (CONTRACT_FREEZE.candidateSha !== undefined) expect(CONTRACT_FREEZE.candidateSha).toMatch(/^[0-9a-f]{40}$/);
    const r10 = CONTRACT_FREEZE_HISTORY.find((record) => record.version === '1.0.0');
    expect(r10).toMatchObject({ status: 'rc-frozen', releaseCandidate: 'R1.0-RC1', frozenAt: '2026-12-11' });
    const r11 = CONTRACT_FREEZE_HISTORY.find((record) => record.version === '1.1.0');
    expect(r11).toMatchObject({ status: 'rc-frozen', releaseCandidate: 'R1.1-RC1', frozenAt: '2026-12-21' });
    const r12 = CONTRACT_FREEZE_HISTORY.find((record) => record.version === '1.2.0');
    expect(r12).toMatchObject({ status: 'rc-frozen', releaseCandidate: 'R1.2-RC1', frozenAt: '2026-12-22' });
    const r13 = CONTRACT_FREEZE_HISTORY.find((record) => record.version === '1.3.0');
    expect(r13).toMatchObject({ status: 'amending', releaseCandidate: 'R1.3-RC1', frozenAt: null });
    expect(CONTRACT_FREEZE_HISTORY).toHaveLength(4);
    const amendment = CONTRACT_AMENDMENTS.find((entry) => entry.version === '1.1.0');
    expect(amendment).toMatchObject({
      fromVersion: '1.0.0',
      kind: 'additive',
      status: 'frozen',
      approvalRef: '#issuecomment-7887858525',
    });
    const amendment12 = CONTRACT_AMENDMENTS.find((entry) => entry.version === '1.2.0');
    expect(amendment12).toMatchObject({
      fromVersion: '1.1.0',
      kind: 'additive',
      approvalRef: '#issuecomment-7933052514',
    });
    const amendment13 = CONTRACT_AMENDMENTS.find((entry) => entry.version === '1.3.0');
    expect(amendment13).toMatchObject({
      fromVersion: '1.2.0',
      kind: 'additive',
      approvalRef: '#76',
    });
  });

  it('워크오더 §7의 동결 영역 10개가 모두 선언되고 정본 파일이 지정되어 있다', () => {
    expect([...CONTRACT_FROZEN_AREAS].sort()).toEqual(
      [
        'capability-inventory',
        'document-identity',
        'error-contract',
        'function-identity',
        'input-schema',
        'object-identity',
        'output-schema',
        'revision-contract',
        'runtime-adapter-interface',
        'transaction-semantics',
      ].sort(),
    );
    for (const area of CONTRACT_FROZEN_AREAS) {
      expect(CONTRACT_FROZEN_SOURCES[area].length, area).toBeGreaterThan(0);
    }
    expect(CONTRACT_FREEZE.changePolicy.requiresPoApproval.length).toBeGreaterThan(0);
  });

  it('동결 뒤에도 오류 계약과 적합성 검사가 그대로 남아 있다', () => {
    expect(COMMON_ERROR_CODES).toHaveLength(11);
    expect(COMMON_ERROR_CODES.every((code) => code.documentUnchanged)).toBe(true);
    expect(CONFORMANCE_CHECKS.length).toBeGreaterThanOrEqual(13);
    expect(new Set(CONFORMANCE_CHECKS.map((check) => check.id)).size).toBe(CONFORMANCE_CHECKS.length);
  });
});

/* ──────────────────────────────────────────────────────────────────── */
/* A601/A602 — 함수 인벤토리 · Capability Matrix                        */
/* ──────────────────────────────────────────────────────────────────── */

describe('Gate A6 — A601/A602 함수 인벤토리·Capability', () => {
  it('PPTX 52 · DOCX 43 · XLSX 27 = 122함수가 중복·접두 위반 없이 노출된다', () => {
    expect(PPTX_FUNCTIONS).toHaveLength(52);
    expect(DOCX_FUNCTIONS).toHaveLength(43);
    expect(XLSX_FUNCTIONS).toHaveLength(27);
    expect(Object.keys(XLSX_INPUT_SCHEMAS)).toHaveLength(27);
    expect(XLSX_MANIFEST.functions).toHaveLength(27);

    const pptxIds = PPTX_FUNCTIONS.map((entry) => entry.identity.functionId);
    const docxIds = DOCX_FUNCTIONS.map((entry) => entry.identity.functionId);
    const xlsxIds = XLSX_FUNCTIONS.map((entry) => entry.identity.functionId);
    const all = [...pptxIds, ...docxIds, ...xlsxIds];
    expect(all).toHaveLength(122);
    expect(new Set(all).size).toBe(all.length);
    expect(pptxIds.every((id) => id.startsWith('pptx.'))).toBe(true);
    expect(docxIds.every((id) => id.startsWith('docx.'))).toBe(true);
    expect(xlsxIds.every((id) => id.startsWith('xlsx.'))).toBe(true);
    // B 엔진의 기존 3함수 ID는 계약 카탈로그에 그대로있다.
    for (const id of XLSX_FUNCTION_IDS) expect(xlsxIds).toContain(id);
  });

  it('manifest 3종이 스스로 검증되고 digest가 결정론적이다', () => {
    const pptxValidation = validatePptxManifest();
    const docxValidation = validateDocxManifest();
    const xlsxValidation = validateXlsxManifest();
    expect(pptxValidation.violations).toEqual([]);
    expect(docxValidation.violations).toEqual([]);
    expect(xlsxValidation.violations).toEqual([]);
    expect(pptxValidation.ok && docxValidation.ok && xlsxValidation.ok).toBe(true);
    expect(PPTX_MANIFEST.digest).toMatch(/^[0-9a-f]{64}$/);
    expect(DOCX_MANIFEST.digest).toMatch(/^[0-9a-f]{64}$/);
    expect(XLSX_MANIFEST.digest).toMatch(/^[0-9a-f]{64}$/);
    expect(new Set([PPTX_MANIFEST.digest, DOCX_MANIFEST.digest, XLSX_MANIFEST.digest]).size).toBe(3);
    expect(PPTX_MANIFEST.contractVersion).toBe(CONTRACT_VERSION);
    expect(DOCX_MANIFEST.contractVersion).toBe(CONTRACT_VERSION);
    expect(XLSX_MANIFEST.contractVersion).toBe(CONTRACT_VERSION);

    // digest는 자기 자신을 뺀 정규 JSON의 sha256 — 다시 계산해 같은 값이 나와야 한다.
    for (const manifest of [PPTX_MANIFEST, DOCX_MANIFEST, XLSX_MANIFEST]) {
      const { digest, ...rest } = manifest;
      const canonical = canonicalJson(rest);
      expect(createHash('sha256').update(canonical).digest('hex'), manifest.format).toBe(digest);
    }
  });

  it('모든 함수가 입력 스키마를 실제로 물질화하고 outputKind가 creates와 맞는다', () => {
    for (const manifest of [PPTX_MANIFEST, DOCX_MANIFEST, XLSX_MANIFEST] as FormatFunctionManifest[]) {
      for (const entry of manifest.functions) {
        expect(entry.input.materialized, `${entry.functionId} input`).toBe(true);
        // 출력은 값 스키마가 있으면 물질화되고, 없으면 ExecutionResult 봉투 스키마만 갖는다(계약 허용).
        expect(entry.output.schemaId.endsWith('/output@1'), entry.functionId).toBe(true);
        expect(typeof entry.output.materialized, entry.functionId).toBe('boolean');
        expect(entry.output.schema.type, entry.functionId).toBeDefined();
        if (entry.creates) expect(entry.outputKind, entry.functionId).toBe('document-bytes');
        else expect(entry.outputKind, entry.functionId).toBe('execution-result');
        expect(entry.evidence.length, entry.functionId).toBeGreaterThan(0);
      }
    }
  });

  it('DOCX 6함수는 /input@2(oneOf 2갈래)를 물질화하고 @1을 보존한다(R1.1)', () => {
    const six = [
      'docx.text.set',
      'docx.paragraph.setText',
      'docx.paragraph.delete',
      'docx.table.setCellText',
      'docx.table.insertRow',
      'docx.table.deleteRow',
    ];
    for (const functionId of six) {
      const entry = DOCX_MANIFEST.functions.find((candidate) => candidate.functionId === functionId)!;
      expect(entry.input.schemaId, functionId).toBe(`${functionId}/input@2`);
      expect(entry.input.materialized, functionId).toBe(true);
      expect(Array.isArray(entry.input.schema['oneOf']), functionId).toBe(true);
      expect((entry.input.schema['oneOf'] as unknown[]).length, functionId).toBe(2);
      // @1 스키마도 레지스트리에 물질화·보존된다.
      expect(DOCX_INPUT_SCHEMAS[`${functionId}/input@1`], functionId).toBeDefined();
    }
    expect(DOCX_INPUT_SCHEMAS['docx.text.set/input@1']!['required']).toEqual(['kind', 'runIndex', 'text']);
  });

  it('Capability Matrix는 직전 동결(R1.2, 106함수) 기록을 R1.3 amending 동안 보존한다', () => {
    const matrix = readFileSync(join(repoRoot, 'docs/release/CAPABILITY_MATRIX.md'), 'utf8');
    for (const code of COMMON_ERROR_CODES) expect(matrix, code.code).toContain(code.code);
    if (CONTRACT_FREEZE.status === 'rc-frozen' && CONTRACT_VERSION === '1.3.0') {
      for (const manifest of [PPTX_MANIFEST, DOCX_MANIFEST, XLSX_MANIFEST]) {
        for (const id of manifest.functionIds) expect(matrix, id).toContain(id);
      }
      expect(matrix).toContain('118');
      expect(matrix).toContain('PPTX 51 · DOCX 42 · XLSX 25');
    } else {
      // amending: 생성기 재실행은 후보 게이트 몫 — 문서는 직전 동결(R1.2, 106함수) 기록 그대로다.
      expect(matrix).toContain('106');
      expect(matrix).toContain('PPTX 47 · DOCX 38 · XLSX 21');
    }
  });
});

function canonicalJson(value: unknown): string {
  const normalize = (input: unknown): unknown => {
    if (Array.isArray(input)) return input.map(normalize);
    if (input && typeof input === 'object') {
      return Object.fromEntries(
        Object.entries(input as Record<string, unknown>)
          .filter(([, entry]) => entry !== undefined)
          .sort(([left], [right]) => (left < right ? -1 : left > right ? 1 : 0))
          .map(([key, entry]) => [key, normalize(entry)]),
      );
    }
    return input;
  };
  return JSON.stringify(normalize(value));
}

/* ──────────────────────────────────────────────────────────────────── */
/* G01~G03 — 엔진 독립 실행과 왕복                                     */
/* ──────────────────────────────────────────────────────────────────── */

describe('Gate A6 — G01 엔진 독립 실행', () => {
  it('두 엔진이 바이트만 받아 open→inspect→execute→export를 완주한다', async () => {
    for (const [engine, bytes] of [
      [PptxDocument, PPTX],
      [DocxDocument, DOCX],
    ] as const) {
      const session = engine.open(bytes as Uint8Array);
      expect(session.format).toBe(engine === PptxDocument ? 'pptx' : 'docx');
      const inventory = session.inspect();
      expect(inventory.parts.length).toBeGreaterThan(10);
      expect(inventory.validation.ok).toBe(true);

      const capability = await session.execute({ functionId: `${session.format}.capability.inventory`, request: {} });
      expect(capability.ok).toBe(true);

      const out = await session.export();
      expect(sha256(out)).toBe(sha256(bytes)); // 무변경 문서는 원본 바이트
    }
  });

  it('같은 바이트에서 연 두 세션은 같은 인벤토리·리비전을 본다(런타임 무관)', () => {
    const left = PptxDocument.open(PPTX);
    const right = PptxDocument.open(PPTX);
    expect(left.revision.revision).toBe(right.revision.revision);
    expect(left.identity.contentHash).toBe(right.identity.contentHash);
    expect(left.inspect().objects.length).toBe(right.inspect().objects.length);
  });
});

describe('Gate A6 — G02/G03 PPTX·DOCX 생성·조회·편집·저장·재열기', () => {
  it('PPTX: 생성 → 텍스트 편집 → 내보내기 → 재열기에서 편집이 남고 비대상 파트가 보존된다', async () => {
    const created = await createPptx({ title: 'WO-0006A', slides: [{ title: '첫 장', bullets: ['하나', '둘'] }] });
    const doc = PptxDocument.open(created);
    const run = doc.allRuns()[0]!;
    const result = doc.setText({
      slideIndex: run.slideIndex,
      shapeId: run.shapeId,
      paragraphIndex: run.paragraphIndex,
      runIndex: run.runIndex,
      text: 'RC 제목',
    });
    expect(result.ok).toBe(true);

    const exported = await doc.export();
    const reopened = PptxDocument.open(exported);
    expect(reopened.findRuns('RC 제목').length).toBe(1);
    expect(reopened.slides().length).toBe(doc.slides().length);
    expect(reopened.validate().ok).toBe(true);

    const diff = diffParts(created, exported);
    expect(diff.changed.length + diff.added.length + diff.removed.length).toBeGreaterThan(0);
    expect([...result.meta.changedParts].sort()).toEqual(diff.changed.sort());
    expect(diff.added).toEqual([]);
    expect(diff.removed).toEqual([]);
  });

  it('DOCX: 생성 → 문단 텍스트 편집 → 내보내기 → 재열기', async () => {
    const created = await createDocx({
      title: 'WO-0006A RC',
      paragraphs: [{ text: 'RC 문서', heading: true }, { text: '본문입니다' }],
    });
    const doc = DocxDocument.open(created);
    const set = await doc.execute({
      functionId: 'docx.text.set',
      request: { kind: 'paragraph', paragraphIndex: 1, runIndex: 0, text: 'RC 본문' },
    });
    expect(set.ok).toBe(true);

    const exported = await doc.export();
    const reopened = DocxDocument.open(exported);
    const texts = reopened.inspect().objects.map((entry) => entry.text ?? '').join('|');
    expect(texts).toContain('RC 본문');
    expect(reopened.validate().ok).toBe(true);

    const diff = diffParts(created, exported);
    expect([...set.meta.changedParts].sort()).toEqual(diff.changed.sort());
    expect(diff.removed).toEqual([]);
  });
});

/* ──────────────────────────────────────────────────────────────────── */
/* G04 — B의 XLSX 계약 호환                                             */
/* ──────────────────────────────────────────────────────────────────── */

describe('Gate A6 — G04 XLSX 계약 호환', () => {
  it('B 엔진이 공용 계약 표면·봉투·리비전·오류 계약을 지킨다 (14/14 PASS)', async () => {
    const report = await verifyXlsxContract(repoRoot);
    expect(report.engine).toBe('pickle-b');
    expect(report.contractVersion).toBe(CONTRACT_VERSION);
    expect(report.checks).toHaveLength(14);

    // WO-0004B에서 XC-07(sharedStrings 생성 시 [Content_Types].xml을 changedParts에 보고하지 않음)이
    // 수정됐다. 예외 목록은 비었고, 이제 한 건이라도 실패하면 G04는 FAIL이다.
    const failed = report.checks.filter((check) => !check.ok);
    expect(failed.map((check) => `${check.id}: ${check.detail}`)).toEqual([]);
    expect(report.ok).toBe(true);
    const xc07 = report.checks.find((check) => check.id === 'XC-07')!;
    expect(xc07.ok).toBe(true);
    expect(xc07.detail).toContain('누락=[]');

    expect(report.observed.sheets.length).toBeGreaterThan(0);
    expect(report.observed.actualChangedParts.length).toBeGreaterThan(0);
    expect(report.commandResult.accepted).toBe(true);
    expect(report.commandResult.missingFromContract).toEqual([]);

    // 증빙 파일이 같은 판정을 담고 있어야 한다(테스트와 증빙이 갈라지지 않는다).
    const evidence = readEvidence<{ ok: boolean; checks: Array<{ id: string; ok: boolean }>; contractVersion: string }>('xlsx-contract.json');
    if (CONTRACT_FREEZE.status === 'rc-frozen' && CONTRACT_VERSION === '1.3.0') {
      expect(evidence.contractVersion).toBe(CONTRACT_VERSION);
    } else {
      // amending: 증빙 파일은 직전 동결(R1.2) 기록을 그대로 보존한다(재생성은 후보 게이트).
      expect(evidence.contractVersion).toBe('1.2.0');
    }
    expect(evidence.ok).toBe(true);
    expect(evidence.checks.map((check) => check.id)).toEqual(report.checks.map((check) => check.id));
    expect(evidence.checks.find((check) => check.id === 'XC-07')?.ok).toBe(true);
  });

  it('xlsxEngine이 OfficeEngine 계약(format·open)을 만족한다', async () => {
    expect(xlsxEngine.format).toBe('xlsx');
    expect(xlsxEngine.contractVersion).toBe(CONTRACT_VERSION);
    const session = await xlsxEngine.open(bytesOf('fixtures/xlsx/advanced-workbook.xlsx'));
    expect(session.format).toBe('xlsx');
    expect(typeof session.export).toBe('function');
    expect(XlsxDocument.open(bytesOf('fixtures/xlsx/advanced-workbook.xlsx')).inspect().parts.length).toBeGreaterThan(5);
  });
});

/* ──────────────────────────────────────────────────────────────────── */
/* G05/G07 — 문서 보존·패키지 무결성                                    */
/* ──────────────────────────────────────────────────────────────────── */

describe('Gate A6 — G05/G07 보존·무결성', () => {
  it('복합 PPTX·DOCX의 No-op 내보내기는 원본 바이트를 그대로 돌려준다', async () => {
    for (const [doc, bytes] of [
      [PptxDocument.open(PPTX), PPTX],
      [DocxDocument.open(DOCX), DOCX],
    ] as const) {
      const out = await doc.export();
      expect(sha256(out)).toBe(sha256(bytes));
      expect(out.length).toBe(bytes.length);
    }
  });

  it('편집 후에도 changedParts 밖 파트는 바이트 동일하고 구조 검증이 통과한다', async () => {
    const doc = PptxDocument.open(PPTX);
    const run = doc.allRuns().find((entry) => entry.text.length > 0)!;
    const result = doc.setText({
      slideIndex: run.slideIndex,
      shapeId: run.shapeId,
      paragraphIndex: run.paragraphIndex,
      runIndex: run.runIndex,
      text: 'PRESERVED EDIT',
    });
    expect(result.ok).toBe(true);
    const out = await doc.export();
    const diff = diffParts(PPTX, out);
    expect(diff.changed.sort()).toEqual([...result.meta.changedParts].sort());
    expect(diff.added).toEqual([]);
    expect(diff.removed).toEqual([]);

    const reopened = PptxDocument.open(out);
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.validate().stats.danglingRelationships).toEqual([]);
    expect(reopened.validate().stats.partsWithoutContentType).toEqual([]);
    // 차트·이미지·노트 같은 복합 객체가 살아 있다
    expect(reopened.inspect().objects.length).toBe(doc.inspect().objects.length);
  });

  it('매크로 플래그 픽스처는 vbaProject.bin을 식별만 하고 실행하지 않는다', () => {
    const doc = PptxDocument.open(bytesOf('fixtures/pptx/golden/16-macro-flagged.pptx'));
    expect(doc.validate().stats.macroParts?.length ?? 0).toBeGreaterThan(0);
    expect(doc.inspect().unsupported.some((entry) => entry.feature.startsWith('macro'))).toBe(true);
  });

  it('보존 계측 증빙(WO-0004A)이 35/35이고 비대상 파트 변경 0이다', () => {
    const preservation = JSON.parse(
      readFileSync(join(repoRoot, 'docs/engineering-a/wo-0004/evidence/preservation-metrics.json'), 'utf8'),
    ) as {
      summary: {
        fixtures: number;
        noopBytePreservation: { preserved: number; total: number };
        unrelatedPartChanges: number;
        dataLoss: number;
        imageLoss: number;
        falseSuccess: number;
        reopenSuccess: { preserved: number; total: number };
      };
    };
    expect(preservation.summary.fixtures).toBeGreaterThanOrEqual(35);
    expect(preservation.summary.noopBytePreservation.preserved).toBe(preservation.summary.noopBytePreservation.total);
    expect(preservation.summary.reopenSuccess.preserved).toBe(preservation.summary.reopenSuccess.total);
    expect(preservation.summary.unrelatedPartChanges).toBe(0);
    expect(preservation.summary.dataLoss).toBe(0);
    expect(preservation.summary.imageLoss).toBe(0);
    expect(preservation.summary.falseSuccess).toBe(0);
  });
});

/* ──────────────────────────────────────────────────────────────────── */
/* G06 — Transaction / Revision                                         */
/* ──────────────────────────────────────────────────────────────────── */

describe('Gate A6 — G06 트랜잭션·리비전', () => {
  it('abort는 시작 상태의 바이트를 복원하고 commit은 리비전·파트를 확정한다', async () => {
    const doc = PptxDocument.open(PPTX);
    const before = doc.revision.revision;
    const run = doc.allRuns()[0]!;

    const tx = doc.transactionBegin();
    doc.transactionApply({
      transactionId: tx.transactionId,
      operationId: 'op-1',
      functionId: 'pptx.text.set',
      request: {
        slideIndex: run.slideIndex,
        shapeId: run.shapeId,
        paragraphIndex: run.paragraphIndex,
        runIndex: run.runIndex,
        text: 'TX EDIT',
      },
    });
    expect(doc.revision.revision).not.toBe(before);

    doc.transactionAbort({ transactionId: tx.transactionId });
    expect(doc.revision.revision).toBe(before);
    expect(sha256(await doc.export())).toBe(sha256(PPTX));

    const second = doc.transactionBegin();
    doc.transactionApply({
      transactionId: second.transactionId,
      operationId: 'op-2',
      functionId: 'pptx.text.set',
      request: {
        slideIndex: run.slideIndex,
        shapeId: run.shapeId,
        paragraphIndex: run.paragraphIndex,
        runIndex: run.runIndex,
        text: 'TX COMMIT',
      },
    });
    const committed = doc.transactionCommit({ transactionId: second.transactionId });
    expect(committed.ok).toBe(true);
    const exported = await doc.export();
    expect(committed.revisionAfter).toBe(`sha256:${sha256(exported).slice(0, 12)}:${exported.length}`);
    expect(doc.revision.revision).toBe(committed.revisionAfter);
    expect(committed.changedParts.length).toBeGreaterThan(0);
  });

  it('오래된 리비전은 STALE_REVISION으로 거부되고 문서는 그대로다', async () => {
    const doc = PptxDocument.open(PPTX);
    const stale = doc.revision.revision;
    const run = doc.allRuns()[0]!;
    const first = doc.setText({
      slideIndex: run.slideIndex,
      shapeId: run.shapeId,
      paragraphIndex: run.paragraphIndex,
      runIndex: run.runIndex,
      text: 'FIRST',
    });
    expect(first.ok).toBe(true);
    const snapshot = await doc.export();

    const staleResult = await doc.execute({
      functionId: 'pptx.text.set',
      request: {
        slideIndex: run.slideIndex,
        shapeId: run.shapeId,
        paragraphIndex: run.paragraphIndex,
        runIndex: run.runIndex,
        text: 'STALE',
      },
      expectedRevision: stale,
    });
    expect(staleResult.ok).toBe(false);
    if (!staleResult.ok) expect(staleResult.error.code).toBe('STALE_REVISION');
    expect(sha256(await doc.export())).toBe(sha256(snapshot));
  });

  it('undo/redo가 유효한 상태를 복원한다', async () => {
    const doc = PptxDocument.open(PPTX);
    const run = doc.allRuns()[0]!;
    const original = await doc.export();
    const edit = doc.setText({
      slideIndex: run.slideIndex,
      shapeId: run.shapeId,
      paragraphIndex: run.paragraphIndex,
      runIndex: run.runIndex,
      text: 'UNDO TARGET',
    });
    expect(edit.ok).toBe(true);
    const edited = await doc.export();
    expect(sha256(edited)).not.toBe(sha256(original));

    expect(doc.undo().ok).toBe(true);
    expect(sha256(await doc.export())).toBe(sha256(original));
    expect(doc.redo().ok).toBe(true);
    expect(sha256(await doc.export())).toBe(sha256(edited));
  });
});

/* ──────────────────────────────────────────────────────────────────── */
/* A610 — B 보고 결함 교정: batch conflictScope                         */
/* ──────────────────────────────────────────────────────────────────── */

describe('Gate A6 — A610 배치 conflictScope (B 보고 결함)', () => {
  it("'part' 범위에서도 append-only 슬라이드 추가 2건은 커밋된다", async () => {
    const doc = PptxDocument.open(PPTX);
    const before = doc.slides().length;
    const result = await doc.execute({
      functionId: 'pptx.batch.execute',
      request: {
        batchId: 'gate-a6-part-add',
        atomicity: 'all-or-nothing',
        conflictScope: 'part',
        operations: [
          { operationId: 'a1', functionId: 'pptx.slide.add', request: {} },
          { operationId: 'a2', functionId: 'pptx.slide.add', request: {} },
        ],
      },
    });
    expect(result.ok).toBe(true);
    if (result.ok) {
      const batch = result.value as { committed: boolean; results: unknown[]; changedParts: string[] };
      expect(batch.committed).toBe(true);
      expect(batch.results).toHaveLength(2);
      expect(batch.changedParts).toContain('ppt/presentation.xml');
    }
    expect(doc.slides().length).toBe(before + 2);
  });

  it("'part' 범위에서 같은 인덱스를 두 번 삭제하면 여전히 BATCH_CONFLICT다", async () => {
    const doc = PptxDocument.open(PPTX);
    const before = await doc.export();
    const result = await doc.execute({
      functionId: 'pptx.batch.execute',
      request: {
        batchId: 'gate-a6-part-delete',
        atomicity: 'all-or-nothing',
        conflictScope: 'part',
        operations: [
          { operationId: 'd1', functionId: 'pptx.slide.delete', request: { slideIndex: 1 } },
          { operationId: 'd2', functionId: 'pptx.slide.delete', request: { slideIndex: 1 } },
        ],
      },
    });
    expect(result.ok).toBe(true);
    if (result.ok) {
      const batch = result.value as { committed: boolean; results: Array<{ ok: boolean; error?: { code: string } }> };
      expect(batch.committed).toBe(false);
      expect(batch.results.every((entry) => entry.ok === false)).toBe(true);
      expect(batch.results[0]?.error?.code).toBe('BATCH_CONFLICT');
    }
    expect(sha256(await doc.export())).toBe(sha256(before));
  });

  it("conflictScope를 생략하면 기본값 'object'로 동작하고 results 순서가 operations 순서와 같다", async () => {
    const doc = PptxDocument.open(PPTX);
    const runs = doc.allRuns();
    const first = runs[0]!;
    const other = runs.find((entry) => entry.slideIndex !== first.slideIndex)!;
    const textRequest = (run: typeof first, text: string) => ({
      slideIndex: run.slideIndex,
      shapeId: run.shapeId,
      paragraphIndex: run.paragraphIndex,
      runIndex: run.runIndex,
      text,
    });
    const result = await doc.execute({
      functionId: 'pptx.batch.execute',
      request: {
        operations: [
          { operationId: 'p1', functionId: 'pptx.text.set', request: textRequest(first, 'ORDER 1') },
          { operationId: 'p2', functionId: 'pptx.text.set', request: textRequest(other, 'ORDER 2') },
        ],
      },
    });
    expect(result.ok).toBe(true);
    if (result.ok) {
      const batch = result.value as { committed: boolean; results: Array<{ meta: { functionId: string } }> };
      expect(batch.committed).toBe(true);
      expect(batch.results.map((entry) => entry.meta.functionId)).toEqual(['pptx.text.set', 'pptx.text.set']);
      expect(batch.results.every((entry) => entry.ok)).toBe(true);
    }
  });
});

/* ──────────────────────────────────────────────────────────────────── */
/* G08 — Browser / Node Parity                                          */
/* ──────────────────────────────────────────────────────────────────── */

describe('Gate A6 — G08 런타임 패리티 증거', () => {
  it('4런타임 × 4시나리오 16비교가 차이 0으로 기록되어 있다', () => {
    const path = join(repoRoot, 'docs/engineering-a/wo-0005/evidence/parity.json');
    expect(existsSync(path)).toBe(true);
    const parity = JSON.parse(readFileSync(path, 'utf8')) as {
      pass: boolean;
      runners: string[];
      bundle: { bytes: number; nodeBuiltins: string[] };
      comparison: Record<string, { runners: string[]; scenarios: Record<string, { pass: boolean; differences: number }> }>;
    };

    expect(parity.pass).toBe(true);
    expect(parity.runners).toEqual(['node', 'chromium-page', 'chromium-worker', 'workbench-page']);
    expect(parity.bundle.nodeBuiltins).toEqual([]);

    const scenarios = Object.values(parity.comparison).flatMap((format) => Object.entries(format.scenarios));
    expect(scenarios).toHaveLength(4);
    for (const [id, entry] of scenarios) {
      expect(entry.pass, id).toBe(true);
      expect(entry.differences, id).toBe(0);
    }
    const runnersPerScenario = Object.values(parity.comparison).map((format) => format.runners.length);
    expect(runnersPerScenario).toEqual([4, 4]);
  });
});

/* ──────────────────────────────────────────────────────────────────── */
/* G11 — Security / Invalid Input                                       */
/* ──────────────────────────────────────────────────────────────────── */

describe('Gate A6 — G11 보안·비정상 입력', () => {
  const codeOf = (run: () => unknown): string => {
    try {
      run();
      return 'NO_ERROR';
    } catch (cause) {
      const code = (cause as { code?: unknown }).code;
      return typeof code === 'string' ? code : 'UNKNOWN';
    }
  };

  it('손상·비정상 문서 9종이 모두 구조화 오류로 거부된다', () => {
    const expectations: Array<[string, string]> = [
      ['truncated.pptx', 'INVALID_PACKAGE'],
      ['bad-xml.pptx', 'INVALID_PACKAGE'],
      ['path-traversal.pptx', 'INVALID_PACKAGE'],
      ['missing-content-types.docx', 'INVALID_PACKAGE'],
      ['dangling-relationship.docx', 'INVALID_PACKAGE'],
      ['duplicate-relationship-id.docx', 'INVALID_PACKAGE'],
      ['xxe.docx', 'INVALID_PACKAGE'],
      ['encrypted-stub.docx', 'UNSUPPORTED_FEATURE'],
    ];
    for (const [name, expected] of expectations) {
      const bytes = bytesOf(`fixtures/corrupt/${name}`);
      const engine = name.endsWith('.pptx') ? PptxDocument : DocxDocument;
      expect(codeOf(() => engine.open(bytes)), name).toBe(expected);
    }
    // ZIP Bomb은 전개 전에 한도로 막는다(기본 한도는 정책값이라 별도 축소 한도로 확인).
    const bomb = bytesOf('fixtures/corrupt/zip-bomb.pptx');
    expect(codeOf(() => PptxDocument.open(bomb, { limits: { ...DEFAULT_EXECUTION_LIMITS, maxPartBytes: 1024 * 1024 } }))).toBe('LIMIT_EXCEEDED');
  });

  it('빈 입력·무작위 바이트·잘린 ZIP은 INVALID_PACKAGE', () => {
    expect(codeOf(() => PptxDocument.open(new Uint8Array()))).toBe('INVALID_PACKAGE');
    expect(codeOf(() => PptxDocument.open(new Uint8Array([0x50, 0x4b])))).toBe('INVALID_PACKAGE');
    const truncated = PPTX.slice(0, Math.floor(PPTX.length * 0.6));
    expect(codeOf(() => PptxDocument.open(truncated))).toBe('INVALID_PACKAGE');
  });

  it('실패한 명령은 문서를 바꾸지 않는다(False Success 0)', async () => {
    const doc = PptxDocument.open(PPTX);
    const before = await doc.export();
    const failed = await doc.execute({
      functionId: 'pptx.text.set',
      request: { slideIndex: 9999, shapeId: 'nope', paragraphIndex: 0, runIndex: 0, text: 'x' },
    });
    expect(failed.ok).toBe(false);
    expect(failed.meta.changedParts).toEqual([]);
    expect(sha256(await doc.export())).toBe(sha256(before));
  });
});

/* ──────────────────────────────────────────────────────────────────── */
/* G12 — OSS License                                                    */
/* ──────────────────────────────────────────────────────────────────── */

describe('Gate A6 — G12 OSS 라이선스', () => {
  it('웹 배포물 런타임 의존성은 전부 퍼미시브이고 차단 0건이다', () => {
    const data = readEvidence<{
      runtimePackages: number;
      webRuntimePackages: number;
      byCategory: Record<string, number>;
      blocking: unknown[];
      blockingNodeOnly: Array<{ name: string; license: string | null }>;
      staticBundle: { present: boolean; packages: string[] };
      packages: Array<{ name: string; category: string; channel: string }>;
    }>('oss-licenses.json');

    expect(data.runtimePackages).toBeGreaterThan(100);
    expect(data.webRuntimePackages).toBeGreaterThan(20);
    expect(data.blocking).toEqual([]);
    expect(data.byCategory['strong-copyleft'] ?? 0).toBe(0);
    expect(data.byCategory['weak-copyleft'] ?? 0).toBe(0);

    // 정적 배포물에 실제로 들어간 OSS는 모두 퍼미시브여야 한다.
    expect(data.staticBundle.present).toBe(true);
    for (const name of data.staticBundle.packages) {
      const record = data.packages.find((entry) => entry.name === name);
      expect(record, name).toBeDefined();
      expect(record?.category, name).toBe('permissive');
    }

    // Node 전용 경로의 미확인 라이선스는 문서화된 1건(buffers)뿐이다.
    expect(data.blockingNodeOnly.map((entry) => entry.name)).toEqual(['buffers']);
    expect(data.blockingNodeOnly[0]?.license).toBeNull();
  });

  it('보고서가 패키지 수·채널·차단 여부를 문장으로 남긴다', () => {
    const report = readFileSync(join(repoRoot, 'docs/release/OSS_LICENSE_REPORT.md'), 'utf8');
    expect(report).toContain('OSS LICENSE REPORT');
    expect(report).toContain('배포 차단 사유 없음');
    expect(report).toContain('buffers');
    expect(report).toContain('Node 전용');
  });
});

/* ──────────────────────────────────────────────────────────────────── */
/* G14/G15 — 릴리스 문서·매니페스트                                      */
/* ──────────────────────────────────────────────────────────────────── */

describe('Gate A6 — G14/G15 릴리스 문서·매니페스트', () => {
  const releaseDir = join(repoRoot, 'docs/release');
  const required = ['ENGINE_API.md', 'CAPABILITY_MATRIX.md', 'OSS_LICENSE_REPORT.md', 'RELEASE_MANIFEST.json', 'ENGINE_CLOSURE_REPORT.md'];

  it('docs/release 5종과 wo-0006 산출물 3종이 존재한다', () => {
    for (const name of required) expect(existsSync(join(releaseDir, name)), name).toBe(true);
    for (const name of ['ENGINEERING_REPORT.md', 'QA_REPORT.md', 'HANDOFF_TO_B.md']) {
      expect(existsSync(join(repoRoot, 'docs/engineering-a/wo-0006', name)), name).toBe(true);
    }
  });

  it('매니페스트의 함수 수·digest·계약 버전이 실제 manifest와 일치한다', () => {
    const manifest = JSON.parse(readFileSync(join(releaseDir, 'RELEASE_MANIFEST.json'), 'utf8')) as {
      contract: { version: string; freeze: string };
      releaseReady: boolean;
      functions: { counts: { pptx: number; docx: number; xlsx: number; total: number }; manifests: Array<{ format: string; digest: string; valid: boolean; functions: number }> };
      source: { branch: string; commit: string; betaHead: string };
      gates: Array<{ id: string; verdict: string }>;
      documents: Array<{ path: string; sha256: string | null }>;
      status: string;
    };
    expect(manifest.releaseReady).toBe(false);
    if (CONTRACT_FREEZE.status === 'rc-frozen' && CONTRACT_VERSION === '1.3.0') {
      expect(manifest.contract.version).toBe(CONTRACT_VERSION);
      expect(manifest.contract.freeze).toBe('rc-frozen');
      expect(manifest.functions.counts).toEqual({ pptx: 51, docx: 42, xlsx: 25, total: 118 });
      expect(manifest.functions.manifests.map((entry) => entry.format)).toEqual(['pptx', 'docx', 'xlsx']);
      for (const entry of manifest.functions.manifests) {
        const live = entry.format === 'pptx' ? PPTX_MANIFEST : entry.format === 'docx' ? DOCX_MANIFEST : XLSX_MANIFEST;
        expect(entry.digest, entry.format).toBe(live.digest);
        expect(entry.functions, entry.format).toBe(live.functions.length);
        expect(entry.valid, entry.format).toBe(true);
      }
    } else {
      // amending: RELEASE_MANIFEST.json은 직전 동결(R1.2-RC1) 레코드를 그대로 보존한다(생성기 재실행은 후보 게이트).
      expect(manifest.contract.version).toBe('1.2.0');
      expect(manifest.contract.freeze).toBe('rc-frozen');
      expect(manifest.functions.counts).toEqual({ pptx: 47, docx: 38, xlsx: 21, total: 106 });
      expect(manifest.functions.manifests.map((entry) => [entry.format, entry.functions, entry.valid])).toEqual([
        ['pptx', 47, true],
        ['docx', 38, true],
        ['xlsx', 21, true],
      ]);
    }
  });

  it('매니페스트가 G01~G15 판정과 문서 해시를 갖고, 해시가 실제 파일과 같다', () => {
    const manifest = JSON.parse(readFileSync(join(releaseDir, 'RELEASE_MANIFEST.json'), 'utf8')) as {
      gates: Array<{ id: string; verdict: string; evidence: string }>;
      documents: Array<{ path: string; sha256: string | null; present: boolean }>;
      status: string;
    };
    const ids = manifest.gates.map((gate) => gate.id);
    for (let index = 1; index <= 15; index += 1) {
      expect(ids, `G${String(index).padStart(2, '0')}`).toContain(`G${String(index).padStart(2, '0')}`);
    }
    for (const gate of manifest.gates) {
      expect(['PASS', 'PENDING_B', 'UNVERIFIED', 'FAIL']).toContain(gate.verdict);
      expect(gate.evidence.length, gate.id).toBeGreaterThan(0);
    }
    for (const doc of manifest.documents) {
      expect(existsSync(join(repoRoot, doc.path)), doc.path).toBe(true);
      // amending: 문서 해시는 R1.0 RC5 기록 기준이다 — 문서 본문 변경(ENGINE_API 버전 규칙 등) 중에는
      // 해시 동등을 단언하지 않고 후보 게이트에서 매니페스트 재생성과 함께 다시 조인다.
      if (doc.sha256 !== null && CONTRACT_FREEZE.status === 'rc-frozen') {
        expect(sha256(bytesOf(doc.path)), doc.path).toBe(doc.sha256);
      }
    }
    expect(manifest.status).toContain('PO UAT');
  });

  it('매니페스트의 최종 SHA 자리가 정직하게 채워져 있다(PENDING 또는 40hex)', () => {
    const manifest = JSON.parse(readFileSync(join(releaseDir, 'RELEASE_MANIFEST.json'), 'utf8')) as {
      source: { branch: string; commit: string; betaHead: string };
    };
    expect(manifest.source.branch.length).toBeGreaterThan(0);
    for (const value of [manifest.source.commit, manifest.source.betaHead]) {
      expect(/^(PENDING[A-Z_]*|[0-9a-f]{40})$/.test(value), value).toBe(true);
    }
  });

  it('ENGINE_API·CLOSURE 보고서가 필수 절을 담는다', () => {
    const api = readFileSync(join(releaseDir, 'ENGINE_API.md'), 'utf8');
    for (const heading of ['## 1.', '## 2.', '## 3.', '## 4.', '## 5.', '## 6.', '## 7.']) {
      expect(api, heading).toContain(heading);
    }
    expect(api).toContain('open');
    expect(api).toContain('execute');
    expect(api).toContain('export');

    const closure = readFileSync(join(releaseDir, 'ENGINE_CLOSURE_REPORT.md'), 'utf8');
    expect(closure).toContain('G01');
    expect(closure).toContain('G15');
    expect(closure).toContain('PENDING_B');
  });

  /**
   * MUSE-QF-20261212-002(F06) 재발 방지 — 매니페스트가 기술하는 트리와 증빙이 갈라지지 않게 한다.
   * git 이력이 필요한 검사(제품 경로 무변경)는 `npm run qa:release-manifest`가 담당하고,
   * 여기서는 파일만으로 검증할 수 있는 불변식을 조인다.
   */
  it('매니페스트 source 3종 SHA가 같은 커밋을 가리키고, 회귀 증빙이 그 커밋에서 실행됐다', () => {
    const manifest = JSON.parse(readFileSync(join(releaseDir, 'RELEASE_MANIFEST.json'), 'utf8')) as {
      source: { commit: string; betaHead: string; verifiedHead: string };
      verification: { head?: string; dirty?: boolean };
      releaseRecord: { state: string; describesCommit: string };
    };
    const { commit, betaHead, verifiedHead } = manifest.source;

    // SHA가 고정되었으면 세 값이 같은 커밋이어야 하고, 회귀도 그 커밋에서 돌았어야 한다.
    if (/^[0-9a-f]{40}$/.test(commit)) {
      expect(betaHead, 'source.betaHead').toBe(commit);
      expect(verifiedHead, 'source.verifiedHead').toBe(commit);
      expect(manifest.verification.head, 'verification.head').toBe(commit);
      expect(manifest.verification.dirty, 'verification.dirty').toBe(false);
      expect(manifest.releaseRecord.state).toBe('PINNED');
      expect(manifest.releaseRecord.describesCommit).toBe(commit);
    } else {
      // 아직 머지 커밋을 모르는 상태(PENDING*)만 허용하고, 그 사실을 releaseRecord에 남긴다.
      expect(commit, 'source.commit').toMatch(/^PENDING[A-Z_]*$/);
      expect(manifest.releaseRecord.state).toBe('AWAITING_MERGE_SHA');
    }
  });

  it('매니페스트가 데스크톱(wo-0005b) 작업을 커버하고, GUI 미실행을 G10 PENDING_B로 유지한다', () => {
    const manifest = JSON.parse(readFileSync(join(releaseDir, 'RELEASE_MANIFEST.json'), 'utf8')) as {
      components: Array<{ path: string; present: boolean }>;
      desktop: {
        guiExecution: 'RUN' | 'NOT_RUN';
        packaging: { windows: { status: string; evidence: string }; macos: { status: string; evidence: string } };
        fileAccessParity: { status: string; comparisons: number; evidence: string[] };
      };
      gates: Array<{ id: string; verdict: string; note?: string }>;
      gateSummary: { pass: number; pendingB: number; unverified: number; fail: number; total: number };
    };

    // 데스크톱 영역이 제품 구성에 들어 있고 실제로 존재한다
    const desktopComponent = manifest.components.find((component) => component.path === 'apps/desktop');
    expect(desktopComponent?.present, 'apps/desktop').toBe(true);

    // 빌드·패리티 증빙은 B의 실제 증빙 파일을 가리키고, 그 파일이 있다
    expect(manifest.desktop.packaging.windows.status).toBe('BUILT');
    expect(manifest.desktop.packaging.macos.status).toBe('BUILT');
    expect(manifest.desktop.fileAccessParity.status).toBe('PASS');
    expect(manifest.desktop.fileAccessParity.comparisons).toBeGreaterThan(0);
    for (const path of [
      manifest.desktop.packaging.windows.evidence,
      manifest.desktop.packaging.macos.evidence,
      ...manifest.desktop.fileAccessParity.evidence,
    ]) {
      expect(existsSync(join(repoRoot, path)), path).toBe(true);
    }

    // GUI를 실제로 돌린 증빙이 없으면 G10은 PASS가 될 수 없다
    const g10 = manifest.gates.find((gate) => gate.id === 'G10');
    expect(g10, 'G10').toBeDefined();
    if (manifest.desktop.guiExecution === 'NOT_RUN') {
      expect(g10?.verdict, 'G10').toBe('PENDING_B');
      expect(g10?.note ?? '', 'G10 note').toMatch(/NOT RUN/);
    } else {
      expect(g10?.verdict, 'G10').toBe('PASS');
    }

    // 게이트 요약은 gates[] 집계와 같다
    const counted = {
      pass: manifest.gates.filter((gate) => gate.verdict === 'PASS').length,
      pendingB: manifest.gates.filter((gate) => gate.verdict === 'PENDING_B').length,
      unverified: manifest.gates.filter((gate) => gate.verdict === 'UNVERIFIED').length,
      fail: manifest.gates.filter((gate) => gate.verdict === 'FAIL').length,
      total: manifest.gates.length,
    };
    expect(manifest.gateSummary).toEqual(counted);
  });
});
