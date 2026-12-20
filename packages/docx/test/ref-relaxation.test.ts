/**
 * R1.1 Contract v1.1.0 — DOCX 6함수 `ref` 완화 음성 계약 30케이스 + 양성/회귀/이중 방어.
 *
 * REV.01 §1.3·REV.01-A §A.1: 5경우 × 6함수 = 30케이스.
 *  ① ref+주소 동시 ② 둘 다 없음 ③ kind 불일치 ④ 다른 포맷 ref → INVALID_REQUEST
 *  ⑤ moved/stale ref → STALE_REVISION(details.canonicalRef) / TARGET_NOT_FOUND
 * 모든 실패는 changedParts []·리비전 불변·문서 바이트 동일·violations 비어 있지 않음.
 */
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { validateSchema } from '@pkpilot0026/core';
import { DocxDocument, DOCX_INPUT_SCHEMAS } from '@pkpilot0026/docx';

const INPUT = new Uint8Array(
  readFileSync(fileURLToPath(new URL('../../../fixtures/docx/complex-report.docx', import.meta.url))),
);
const sha256 = (bytes: Uint8Array): string => createHash('sha256').update(bytes).digest('hex');
const OTHER_FORMAT_REF = 'pkref1:pptx:shape:ppt/slides/slide1.xml?shapeId=2&slideIndex=1';
const MISSING_TABLE_REF = 'pkref1:docx:table:word/document.xml?table=9';

interface Refs {
  paragraph: string;
  run: string;
  tableCell: string;
  table: string;
}

function refsOf(doc: DocxDocument): Refs {
  const objects = doc.inspect().objects;
  const paragraph = objects.find((entry) => entry.object.kind === 'paragraph' && entry.text === 'bullet two')!.ref!;
  const run = objects.find((entry) => entry.object.kind === 'run' && entry.text === 'REPLACE_ME_DOCX')!.ref!;
  const tableCell = objects.find((entry) => entry.object.kind === 'tableCell')!.ref!;
  const table = objects.find((entry) => entry.object.kind === 'table')!.ref!;
  return { paragraph, run, tableCell, table };
}

/** 문서를 바꾸는 문단 삽입으로 기존 ref를 moved로 만든다. */
function shiftDocument(doc: DocxDocument): void {
  const inserted = doc.insertParagraph({ index: 0, text: 'shift' });
  expect(inserted.ok).toBe(true);
}

type Case = {
  fn: string;
  id: string;
  /** ① ref + 주소 동시 */
  both: (refs: Refs) => Record<string, unknown>;
  /** ② 둘 다 없음(주소 필수 누락) */
  neither: () => Record<string, unknown>;
  /** ③ kind 불일치 ref (스키마 통과 → checkRequest) */
  wrongKind: (refs: Refs) => Record<string, unknown>;
  /** ④ 다른 포맷 ref */
  otherFormat: (refs: Refs) => Record<string, unknown>;
  /** ⑤ moved/stale ref 실행 함수 */
  stale: (refs: Refs) => Record<string, unknown>;
  /** ⑤에서 moved → STALE_REVISION 기대인지(true), 아니면 TARGET_NOT_FOUND(false) */
  staleExpectsMoved: boolean;
};

const CASES: Case[] = [
  {
    fn: 'docx.text.set',
    id: 'text.set',
    both: (r) => ({ ref: r.run, kind: 'paragraph', runIndex: 0, text: 'x' }),
    neither: () => ({ text: 'x' }),
    wrongKind: (r) => ({ ref: r.paragraph, text: 'x' }),
    otherFormat: () => ({ ref: OTHER_FORMAT_REF, text: 'x' }),
    stale: (r) => ({ ref: r.run, text: 'x' }),
    staleExpectsMoved: true,
  },
  {
    fn: 'docx.paragraph.setText',
    id: 'paragraph.setText',
    both: (r) => ({ ref: r.paragraph, index: 2, text: 'x' }),
    neither: () => ({ text: 'x' }),
    wrongKind: (r) => ({ ref: r.run, text: 'x' }),
    otherFormat: () => ({ ref: OTHER_FORMAT_REF, text: 'x' }),
    stale: (r) => ({ ref: r.paragraph, text: 'x' }),
    staleExpectsMoved: true,
  },
  {
    fn: 'docx.paragraph.delete',
    id: 'paragraph.delete',
    both: (r) => ({ ref: r.paragraph, index: 2 }),
    neither: () => ({}),
    wrongKind: (r) => ({ ref: r.run }),
    otherFormat: () => ({ ref: OTHER_FORMAT_REF }),
    stale: (r) => ({ ref: r.paragraph }),
    staleExpectsMoved: true,
  },
  {
    fn: 'docx.table.setCellText',
    id: 'table.setCellText',
    both: (r) => ({ ref: r.table, table: 0, row: 1, col: 1, text: 'x' }),
    neither: () => ({ row: 1, col: 1, text: 'x' }),
    wrongKind: (r) => ({ ref: r.paragraph, row: 1, col: 1, text: 'x' }),
    otherFormat: () => ({ ref: OTHER_FORMAT_REF, row: 1, col: 1, text: 'x' }),
    stale: () => ({ ref: MISSING_TABLE_REF, row: 1, col: 1, text: 'x' }),
    staleExpectsMoved: false,
  },
  {
    fn: 'docx.table.insertRow',
    id: 'table.insertRow',
    both: (r) => ({ ref: r.table, table: 0 }),
    neither: () => ({}),
    wrongKind: (r) => ({ ref: r.paragraph }),
    otherFormat: () => ({ ref: OTHER_FORMAT_REF }),
    stale: () => ({ ref: MISSING_TABLE_REF }),
    staleExpectsMoved: false,
  },
  {
    fn: 'docx.table.deleteRow',
    id: 'table.deleteRow',
    both: (r) => ({ ref: r.table, table: 0, row: 1 }),
    neither: () => ({ row: 1 }),
    wrongKind: (r) => ({ ref: r.paragraph, row: 1 }),
    otherFormat: () => ({ ref: OTHER_FORMAT_REF, row: 1 }),
    stale: () => ({ ref: MISSING_TABLE_REF, row: 1 }),
    staleExpectsMoved: false,
  },
];

describe('R1.1 DOCX ref 완화 — 음성 계약 30케이스 (N-<함수>-01..05)', () => {
  for (const spec of CASES) {
    it(`N-${spec.id}-01 ref+주소 동시 지정 → INVALID_REQUEST`, async () => {
      const doc = DocxDocument.open(INPUT);
      const refs = refsOf(doc);
      const beforeBytes = sha256(doc.save());
      const before = doc.revision.revision;
      const result = await doc.execute({ functionId: spec.fn, request: spec.both(refs) });
      expect(result.ok).toBe(false);
      if (result.ok) return;
      expect(result.error.code).toBe('INVALID_REQUEST');
      expect((result.error.details?.['violations'] as unknown[] | undefined)?.length).toBeGreaterThan(0);
      expect(result.meta.changedParts).toEqual([]);
      expect(result.meta.revisionAfter).toBe(before);
      expect(sha256(doc.save())).toBe(beforeBytes);
    });

    it(`N-${spec.id}-02 둘 다 없음(주소 필수 누락) → INVALID_REQUEST`, async () => {
      const doc = DocxDocument.open(INPUT);
      const beforeBytes = sha256(doc.save());
      const before = doc.revision.revision;
      const result = await doc.execute({ functionId: spec.fn, request: spec.neither() });
      expect(result.ok).toBe(false);
      if (result.ok) return;
      expect(result.error.code).toBe('INVALID_REQUEST');
      expect((result.error.details?.['violations'] as unknown[] | undefined)?.length).toBeGreaterThan(0);
      expect(result.meta.changedParts).toEqual([]);
      expect(result.meta.revisionAfter).toBe(before);
      expect(sha256(doc.save())).toBe(beforeBytes);
    });

    it(`N-${spec.id}-03 kind 불일치 → INVALID_REQUEST(checkRequest 2차 방어)`, async () => {
      const doc = DocxDocument.open(INPUT);
      const refs = refsOf(doc);
      const request = spec.wrongKind(refs);
      // 스키마(oneOf ref형)는 통과한다 — checkRequest가 막아야 한다.
      const schemaId = `${spec.fn}/input@2`;
      expect(validateSchema(request, DOCX_INPUT_SCHEMAS[schemaId]!).ok).toBe(true);
      const beforeBytes = sha256(doc.save());
      const before = doc.revision.revision;
      const result = await doc.execute({ functionId: spec.fn, request });
      expect(result.ok).toBe(false);
      if (result.ok) return;
      expect(result.error.code).toBe('INVALID_REQUEST');
      expect((result.error.details?.['violations'] as unknown[] | undefined)?.length).toBeGreaterThan(0);
      expect(result.meta.changedParts).toEqual([]);
      expect(result.meta.revisionAfter).toBe(before);
      expect(sha256(doc.save())).toBe(beforeBytes);
    });

    it(`N-${spec.id}-04 다른 포맷 ref → INVALID_REQUEST`, async () => {
      const doc = DocxDocument.open(INPUT);
      const refs = refsOf(doc);
      const request = spec.otherFormat(refs);
      expect(validateSchema(request, DOCX_INPUT_SCHEMAS[`${spec.fn}/input@2`]!).ok).toBe(true);
      const beforeBytes = sha256(doc.save());
      const before = doc.revision.revision;
      const result = await doc.execute({ functionId: spec.fn, request });
      expect(result.ok).toBe(false);
      if (result.ok) return;
      expect(result.error.code).toBe('INVALID_REQUEST');
      expect((result.error.details?.['violations'] as unknown[] | undefined)?.length).toBeGreaterThan(0);
      expect(result.meta.changedParts).toEqual([]);
      expect(result.meta.revisionAfter).toBe(before);
      expect(sha256(doc.save())).toBe(beforeBytes);
    });

    it(`N-${spec.id}-05 moved/stale ref → ${spec.staleExpectsMoved ? 'STALE_REVISION' : 'TARGET_NOT_FOUND'}`, async () => {
      const doc = DocxDocument.open(INPUT);
      const refs = refsOf(doc);
      if (spec.staleExpectsMoved) shiftDocument(doc);
      const beforeBytes = sha256(doc.save());
      const before = doc.revision.revision;
      const result = await doc.execute({ functionId: spec.fn, request: spec.stale(refs) });
      expect(result.ok).toBe(false);
      if (result.ok) return;
      if (spec.staleExpectsMoved) {
        expect(result.error.code).toBe('STALE_REVISION');
        expect(result.error.details).toMatchObject({ status: 'moved', reason: 'index-shifted' });
        expect(typeof result.error.details?.['canonicalRef']).toBe('string');
      } else {
        expect(result.error.code).toBe('TARGET_NOT_FOUND');
        expect(result.error.details).toMatchObject({ ref: MISSING_TABLE_REF });
      }
      expect(result.meta.changedParts).toEqual([]);
      expect(result.meta.revisionAfter).toBe(before);
      expect(sha256(doc.save())).toBe(beforeBytes);
    });
  }
});

describe('R1.1 DOCX ref 완화 — 양성·회귀·수명주기', () => {
  it('P-01: ref 단독 성공 6건(문서 반영·재개방 확인)', () => {
    {
      const doc = DocxDocument.open(INPUT);
      const refs = refsOf(doc);
      const result = doc.setText({ ref: refs.run, text: 'REPLACED' });
      expect(result.ok).toBe(true);
      if (result.ok) expect(result.value.target).toMatchObject({ kind: 'paragraph', paragraphIndex: 1, runIndex: 5 });
      const reopened = DocxDocument.open(doc.save());
      expect(reopened.paragraphs()[1]!.text).toContain('REPLACED');
    }
    {
      const doc = DocxDocument.open(INPUT);
      const refs = refsOf(doc);
      const result = doc.setText({ ref: refs.tableCell, text: 'CELL_REPLACED' });
      expect(result.ok).toBe(true);
      if (result.ok) expect(result.value.target.kind).toBe('tableCell');
      expect(DocxDocument.open(doc.save()).validate().ok).toBe(true);
    }
    {
      const doc = DocxDocument.open(INPUT);
      const refs = refsOf(doc);
      const result = doc.setParagraphText({ ref: refs.paragraph, text: 'REF_SET' });
      expect(result.ok).toBe(true);
      const reopened = DocxDocument.open(doc.save());
      expect(reopened.paragraphs().find((paragraph) => paragraph.text === 'REF_SET')).toBeDefined();
    }
    {
      const doc = DocxDocument.open(INPUT);
      const refs = refsOf(doc);
      const countBefore = doc.paragraphs().length;
      const result = doc.deleteParagraph({ ref: refs.paragraph });
      expect(result.ok).toBe(true);
      const reopened = DocxDocument.open(doc.save());
      expect(reopened.paragraphs().length).toBe(countBefore - 1);
      expect(reopened.paragraphs().some((paragraph) => paragraph.text === 'bullet two')).toBe(false);
    }
    {
      const doc = DocxDocument.open(INPUT);
      const refs = refsOf(doc);
      const result = doc.setTableCellText({ ref: refs.table, row: 1, col: 1, text: 'TABLE_REF' });
      expect(result.ok).toBe(true);
      const reopened = DocxDocument.open(doc.save());
      expect(reopened.validate().ok).toBe(true);
    }
    {
      const doc = DocxDocument.open(INPUT);
      const refs = refsOf(doc);
      const inserted = doc.insertTableRow({ ref: refs.table, at: 1 });
      expect(inserted.ok).toBe(true);
      const deleted = doc.deleteTableRow({ ref: refs.table, row: 1 });
      expect(deleted.ok).toBe(true);
      expect(DocxDocument.open(doc.save()).validate().ok).toBe(true);
    }
  });

  it('P-02: v1.0.0 무-ref 요청 6건은 @2 스키마를 통과해 그대로 성공한다(동등 회귀)', async () => {
    const requests: Array<{ fn: string; request: Record<string, unknown> }> = [
      { fn: 'docx.text.set', request: { kind: 'paragraph', paragraphIndex: 1, runIndex: 5, text: 'X1', expectedText: 'REPLACE_ME_DOCX' } },
      { fn: 'docx.paragraph.setText', request: { index: 2, text: 'X2' } },
      { fn: 'docx.paragraph.delete', request: { index: 2 } },
      { fn: 'docx.table.setCellText', request: { table: 0, row: 1, col: 1, text: 'X3' } },
      { fn: 'docx.table.insertRow', request: { table: 0, at: 1 } },
      { fn: 'docx.table.deleteRow', request: { table: 0, row: 1 } },
    ];
    for (const { fn, request } of requests) {
      // v1.0.0 @1 스키마도 그대로 받고, @2도 받는다.
      expect(validateSchema(request, DOCX_INPUT_SCHEMAS[`${fn}/input@1`]!).ok).toBe(true);
      expect(validateSchema(request, DOCX_INPUT_SCHEMAS[`${fn}/input@2`]!).ok).toBe(true);
    }
    for (const { fn, request } of requests) {
      const doc = DocxDocument.open(INPUT);
      const result = await doc.execute({ functionId: fn, request });
      expect(result.ok).toBe(true);
    }
  });

  it('P-03: docx.text.set ref + expectedText 낙관적 잠금 유지', () => {
    const doc = DocxDocument.open(INPUT);
    const refs = refsOf(doc);
    const wrong = doc.setText({ ref: refs.run, text: 'NEW', expectedText: 'NOT_THE_TEXT' });
    expect(wrong.ok).toBe(false);
    if (!wrong.ok) expect(wrong.error.code).toBe('STALE_REVISION');
    const right = doc.setText({ ref: refs.run, text: 'NEW', expectedText: 'REPLACE_ME_DOCX' });
    expect(right.ok).toBe(true);
    if (right.ok) expect(right.value.after).toBe('NEW');
  });

  it('V-01: 문단 삽입으로 밀린(moved) ref → STALE_REVISION + canonicalRef, 갱신 ref로 재시도 성공', () => {
    const doc = DocxDocument.open(INPUT);
    const refs = refsOf(doc);
    shiftDocument(doc);
    const moved = doc.setParagraphText({ ref: refs.paragraph, text: 'MOVED_TARGET' });
    expect(moved.ok).toBe(false);
    if (moved.ok) return;
    expect(moved.error.code).toBe('STALE_REVISION');
    const canonical = moved.error.details?.['canonicalRef'] as string;
    expect(typeof canonical).toBe('string');
    expect(canonical).not.toBe(refs.paragraph);
    const retried = doc.setParagraphText({ ref: canonical, text: 'MOVED_TARGET' });
    expect(retried.ok).toBe(true);
    expect(doc.paragraphs().find((paragraph) => paragraph.text === 'MOVED_TARGET')).toBeDefined();
  });

  it('V-02: 삭제된 대상 ref → TARGET_NOT_FOUND (invalidated)', () => {
    const doc = DocxDocument.open(INPUT);
    const refs = refsOf(doc);
    const calloutRef = doc.inspect().objects.find((entry) => entry.object.kind === 'paragraph' && entry.text?.startsWith('Callout'))!.ref!;
    const deleted = doc.deleteParagraph({ index: 3 });
    expect(deleted.ok).toBe(true);
    const stale = doc.setParagraphText({ ref: calloutRef, text: 'X' });
    expect(stale.ok).toBe(false);
    if (stale.ok) return;
    expect(stale.error.code).toBe('TARGET_NOT_FOUND');
    expect(stale.error.details).toMatchObject({ ref: calloutRef, status: 'invalidated' });
    void refs;
  });

  it('봉투 expectedRevision 불일치는 커널 1단계에서 STALE_REVISION이다', async () => {
    const doc = DocxDocument.open(INPUT);
    const refs = refsOf(doc);
    const result = await doc.execute({
      functionId: 'docx.table.setCellText',
      request: { ref: refs.table, row: 1, col: 1, text: 'X' },
      expectedRevision: 'sha256:000000000000:1',
    });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error.code).toBe('STALE_REVISION');
  });

  it('S-01: 무-ref 필수 필드 누락은 6함수 모두 INVALID_REQUEST(violations 비어 있지 않음)로 막힌다', async () => {
    const requests: Array<{ fn: string; request: Record<string, unknown> }> = [
      { fn: 'docx.text.set', request: { text: 'x' } },
      { fn: 'docx.paragraph.setText', request: { text: 'x' } },
      { fn: 'docx.paragraph.delete', request: {} },
      { fn: 'docx.table.setCellText', request: { row: 1, col: 1, text: 'x' } },
      { fn: 'docx.table.insertRow', request: {} },
      { fn: 'docx.table.deleteRow', request: { row: 1 } },
    ];
    for (const { fn, request } of requests) {
      // @2 스키마 oneOf 두 갈래 모두 실패(주소형 필수 누락 + ref 없음).
      expect(validateSchema(request, DOCX_INPUT_SCHEMAS[`${fn}/input@2`]!).ok).toBe(false);
      const doc = DocxDocument.open(INPUT);
      const result = await doc.execute({ functionId: fn, request });
      expect(result.ok).toBe(false);
      if (!result.ok) {
        expect(result.error.code).toBe('INVALID_REQUEST');
        expect((result.error.details?.['violations'] as unknown[] | undefined)?.length).toBeGreaterThan(0);
      }
    }
  });

  it('M-01: 6함수 @2 스키마가 물질화되어 있고 @1은 그대로 보존된다', () => {
    const v2 = [
      'docx.text.set/input@2',
      'docx.paragraph.setText/input@2',
      'docx.paragraph.delete/input@2',
      'docx.table.setCellText/input@2',
      'docx.table.insertRow/input@2',
      'docx.table.deleteRow/input@2',
    ];
    for (const id of v2) {
      expect(DOCX_INPUT_SCHEMAS[id]).toBeDefined();
      const schema = DOCX_INPUT_SCHEMAS[id]!;
      expect(Array.isArray(schema['oneOf'])).toBe(true);
      expect((schema['oneOf'] as unknown[]).length).toBe(2);
    }
    // @1 required 동결 확인(대표 2건).
    expect(DOCX_INPUT_SCHEMAS['docx.text.set/input@1']!['required']).toEqual(['kind', 'runIndex', 'text']);
    expect(DOCX_INPUT_SCHEMAS['docx.paragraph.delete/input@1']!['required']).toEqual(['index']);
  });
});
