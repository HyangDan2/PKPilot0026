/**
 * 계약 적합성 — Gate A0의 A002 산출물을 실행으로 확인한다.
 *
 * 계약서에만 있고 동작이 없는 항목을 잡는 것이 목적이다. 각 검사는 WO-0000A의
 * 12개 계약 영역과 `CC-01`~`CC-08`에 대응한다.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import {
  COMMON_ERROR_CODES,
  CONFORMANCE_CHECKS,
  CONTRACT_VERSION,
  DEFAULT_EXECUTION_LIMITS,
  ERROR_INVARIANTS,
  FORMAT_DESCRIPTORS,
  isDocumentFormat,
} from '@pkpilot0026/contracts';
import {
  contentHash,
  identityFor,
  isSafePartName,
  parseRevision,
  revisionId,
  revisionOf,
  sha256Hex,
  validateSchema,
  verifyDocumentIdentity,
} from '@pkpilot0026/core';
import { PackagePartStore } from '@pkpilot0026/opc';
import { OoxmlPackage } from '@pkpilot0026/opc';
import { pptxEngine } from '@pkpilot0026/pptx';
import { docxEngine } from '@pkpilot0026/docx';

const PPTX = new Uint8Array(readFileSync(fileURLToPath(new URL('../../fixtures/pptx/complex-deck.pptx', import.meta.url))));
const DOCX = new Uint8Array(readFileSync(fileURLToPath(new URL('../../fixtures/docx/complex-report.docx', import.meta.url))));

describe('계약 v0.2 — 표면', () => {
  it('버전·포맷·오류 코드가 고정되어 있다', () => {
    expect(CONTRACT_VERSION).toBe('0.4.0');
    expect(Object.keys(FORMAT_DESCRIPTORS).sort()).toEqual(['docx', 'pptx', 'xlsx']);
    expect(FORMAT_DESCRIPTORS.pptx.mainPart).toBe('ppt/presentation.xml');
    expect(isDocumentFormat('pptx')).toBe(true);
    expect(isDocumentFormat('doc')).toBe(false);
  });

  it('오류 계약 11종은 모두 "문서 무변경"을 보증한다', () => {
    expect(COMMON_ERROR_CODES).toHaveLength(11);
    expect(COMMON_ERROR_CODES.every((definition) => definition.documentUnchanged)).toBe(true);
    expect(COMMON_ERROR_CODES.map((definition) => definition.code)).toEqual(
      expect.arrayContaining([
        'INVALID_PACKAGE',
        'INVALID_REQUEST',
        'PART_NOT_FOUND',
        'TARGET_NOT_FOUND',
        'AMBIGUOUS_TARGET',
        'UNSUPPORTED_VALUE',
        'UNSUPPORTED_FEATURE',
        'BATCH_CONFLICT',
        'STALE_REVISION',
        'LIMIT_EXCEEDED',
        'INTERNAL',
      ]),
    );
    expect(ERROR_INVARIANTS.length).toBeGreaterThanOrEqual(4);
  });

  it('적합성 검사 CC-01~CC-13이 계약에 선언되어 있다', () => {
    expect(CONFORMANCE_CHECKS.map((check) => check.id)).toEqual([
      'CC-01',
      'CC-02',
      'CC-03',
      'CC-04',
      'CC-05',
      'CC-06',
      'CC-07',
      'CC-08',
      'CC-09',
      'CC-10',
      'CC-11',
      'CC-12',
      'CC-13',
    ]);
  });

  it('기본 실행 한도가 있다', () => {
    expect(DEFAULT_EXECUTION_LIMITS.maxParts).toBeGreaterThan(0);
    expect(DEFAULT_EXECUTION_LIMITS.maxTotalBytes).toBeGreaterThan(DEFAULT_EXECUTION_LIMITS.maxPartBytes);
  });
});

describe('계약 v0.2 — 해시·리비전·정체성', () => {
  it('SHA-256은 알려진 벡터와 일치한다', () => {
    const bytes = new Uint8Array([0x61, 0x62, 0x63]); // "abc"
    expect(sha256Hex(bytes)).toBe('ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad');
    expect(contentHash(bytes)).toMatch(/^sha256:[0-9a-f]{64}$/);
  });

  it('리비전은 콘텐츠 주소이며 파싱·비교가 가능하다', () => {
    const bytes = new Uint8Array([1, 2, 3, 4]);
    const revision = revisionOf(bytes);
    expect(revision.revision).toMatch(/^sha256:[0-9a-f]{12}:4$/);
    expect(parseRevision(revision.revision)).toEqual({ hex: revision.revision.slice(7, 19), byteLength: 4 });
    expect(parseRevision('nope')).toBeNull();
    expect(revisionId(bytes)).toBe(revision.revision);
    const child = revisionOf(bytes, revision);
    expect(child.parentRevision).toBe(revision.revision);
  });

  it('문서 정체성은 호출자 id를 유지하고 콘텐츠 해시를 검증한다', () => {
    const identity = identityFor('pptx', PPTX, { documentId: 'doc:user-issued-1', source: { kind: 'upload' } });
    expect(identity.documentId).toBe('doc:user-issued-1');
    expect(identity.contentHash).toBe(contentHash(PPTX));
    expect(verifyDocumentIdentity(identity, PPTX)).toBe(true);
    expect(verifyDocumentIdentity(identity, DOCX)).toBe(false);
    const derived = identityFor('pptx', PPTX);
    expect(derived.documentId).toMatch(/^doc:pptx:[0-9a-f]{12}:\d+$/);
  });

  it('파트 이름 안전성 규칙', () => {
    expect(isSafePartName('ppt/slides/slide1.xml')).toBe(true);
    expect(isSafePartName('../evil.xml')).toBe(false);
    expect(isSafePartName('/abs.xml')).toBe(false);
    expect(isSafePartName('a\\b.xml')).toBe(false);
    expect(isSafePartName('C:/x.xml')).toBe(false);
    expect(isSafePartName('a/./b')).toBe(false);
  });
});

describe('계약 v0.2 — 스키마 검증(CC-02)', () => {
  const schema = {
    type: 'object' as const,
    additionalProperties: false,
    required: ['slideIndex', 'text'],
    properties: {
      slideIndex: { type: 'integer' as const, minimum: 1 },
      text: { type: 'string' as const, maxLength: 5 },
      kind: { type: 'string' as const, enum: ['a', 'b'] },
    },
  };

  it('유효한 요청을 통과시킨다', () => {
    expect(validateSchema({ slideIndex: 2, text: 'abc' }, schema).ok).toBe(true);
  });

  it('필수 필드·타입·범위·열거·추가 필드를 거부한다', () => {
    const missing = validateSchema({ slideIndex: 1 }, schema);
    expect(missing.ok).toBe(false);
    expect(missing.violations[0]?.path).toBe('text');

    expect(validateSchema({ slideIndex: 0, text: 'a' }, schema).ok).toBe(false);
    expect(validateSchema({ slideIndex: 1, text: 'abcdef' }, schema).ok).toBe(false);
    expect(validateSchema({ slideIndex: 1, text: 'a', kind: 'c' }, schema).ok).toBe(false);
    expect(validateSchema({ slideIndex: 1, text: 'a', extra: 1 }, schema).ok).toBe(false);
    expect(validateSchema({ slideIndex: 1.5, text: 'a' }, schema).ok).toBe(false);
  });
});

describe('계약 v0.2 — 엔진 표면(DocumentSession)', () => {
  it('pptx·docx 엔진이 같은 모양의 세션을 돌려준다', async () => {
    const pptx = await pptxEngine.open(PPTX);
    const docx = await docxEngine.open(DOCX);

    for (const session of [pptx, docx]) {
      expect(session.format === 'pptx' || session.format === 'docx').toBe(true);
      expect(typeof session.inspect).toBe('function');
      expect(typeof session.execute).toBe('function');
      expect(typeof session.export).toBe('function');
      const inventory = session.inspect();
      expect(inventory.identity.documentId.length).toBeGreaterThan(0);
      expect(inventory.revision.revision).toBe(session.revision.revision);
      expect(inventory.parts.length).toBeGreaterThan(10);
    }
    expect(pptxEngine.contractVersion).toBe(CONTRACT_VERSION);
    expect(docxEngine.contractVersion).toBe(CONTRACT_VERSION);
    // 생성 경로는 별도 엔트리다 — 본 엔진에는 create가 없다.
    expect(pptxEngine.create).toBeUndefined();
    expect(docxEngine.create).toBeUndefined();
  });

  it('execute()가 함수 id로 디스패치하고, 모르는 함수는 UNSUPPORTED_FEATURE', async () => {
    const session = await pptxEngine.open(PPTX);
    const unknown = await session.execute({ functionId: 'pptx.chart.set', request: {} });
    expect(unknown.ok).toBe(false);
    if (!unknown.ok) expect(unknown.error.code).toBe('UNSUPPORTED_FEATURE');
    expect(unknown.meta.changedParts).toEqual([]);
  });

  it('expectedRevision이 다르면 STALE_REVISION으로 거부한다', async () => {
    const session = await pptxEngine.open(PPTX);
    const result = await session.execute({
      functionId: 'pptx.text.set',
      expectedRevision: 'sha256:000000000000:1',
      request: { slideIndex: 1, paragraphIndex: 0, runIndex: 0, text: 'x' },
    });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error.code).toBe('STALE_REVISION');
  });
});

describe('계약 v0.2 — 공용 경계(CC-08, B의 xlsx가 쓰는 자리)', () => {
  it('PackagePartStore가 계약 PartStore 메서드를 모두 구현한다', async () => {
    const pkg = OoxmlPackage.open(PPTX);
    const store = new PackagePartStore(pkg);
    const parts = await store.listParts();
    expect(parts).toContain('ppt/presentation.xml');
    expect(await store.hasPart('ppt/presentation.xml')).toBe(true);
    expect((await store.readPart('[Content_Types].xml')).length).toBeGreaterThan(0);
    expect(await store.contentTypesOf('ppt/presentation.xml')).toBe(
      'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml',
    );
    const rels = await store.relationshipsOf('');
    expect(rels.some((rel) => rel.type.endsWith('/officeDocument'))).toBe(true);
    expect(await store.partDigest('[Content_Types].xml')).toMatch(/^[0-9a-f]{64}$/);
    const bytes = await store.toPackage();
    expect(OoxmlPackage.open(bytes).size).toBe(pkg.size);

    // 쓰기/삭제도 같은 저장소 위에서 동작한다.
    await store.writePart('docProps/extra.xml', new Uint8Array([60, 97, 47, 62]));
    expect(await store.hasPart('docProps/extra.xml')).toBe(true);
    await store.deletePart('docProps/extra.xml');
    expect(await store.hasPart('docProps/extra.xml')).toBe(false);
  });
});
