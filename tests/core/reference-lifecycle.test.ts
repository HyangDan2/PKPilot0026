/**
 * WO-0003A A307 — Stable Object Reference 수명주기.
 *
 * | 판정 | 의미 | 이 파일의 검사 |
 * | --- | --- | --- |
 * | valid | 같은 객체, 같은 주소 | 문서 변경 전·무관한 편집 뒤 |
 * | moved | 객체 생존, 주소 변경 | 문단 삽입(인덱스 이동), 슬라이드 이동 |
 * | invalidated | 객체 소멸/특정 불가 | 문단 삭제, 같은 지문 다수(ambiguous), 미지 참조 |
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { DocxDocument } from '@pkpilot0026/docx';
import { PptxDocument } from '@pkpilot0026/pptx';
import { ReferenceLedger, checkReference, fingerprintOf } from '@pkpilot0026/core';
import type { ObjectSummary } from '@pkpilot0026/contracts';

const PPTX = new Uint8Array(
  readFileSync(fileURLToPath(new URL('../../fixtures/pptx/complex-deck.pptx', import.meta.url))),
);
const DOCX = new Uint8Array(
  readFileSync(fileURLToPath(new URL('../../fixtures/docx/complex-report.docx', import.meta.url))),
);

describe('A307 — 판정 규칙', () => {
  it('미지 참조는 invalidated(unknown-reference)이며 found:false다', () => {
    const doc = PptxDocument.open(PPTX);
    const checked = doc.referenceCheck('pkref1:pptx:shape:ppt/slides/slide99.xml?shapeId=1&slideIndex=99');
    expect(checked.status).toBe('invalidated');
    expect(checked.found).toBe(false);
    expect(checked.reason).toBe('unknown-reference');
    expect(checked.outdated).toBe(true);
  });

  it('무관한 편집은 참조를 흔들지 않는다(valid)', () => {
    const doc = DocxDocument.open(DOCX);
    const ref = doc.inspect().objects.find(
      (entry) => entry.object.kind === 'paragraph' && entry.object.locator['paragraphIndex'] === 3,
    )!.ref!;
    expect(doc.referenceCheck(ref).status).toBe('valid');
    expect(doc.setTableCellText({ table: 0, row: 1, col: 1, text: 'REF_UNCHANGED' }).ok).toBe(true);
    const checked = doc.referenceCheck(ref);
    expect(checked.status).toBe('valid');
    expect(checked.outdated).toBe(false);
    expect(checked.revision).toBe(doc.revision.revision);
  });

  it('같은 지문이 둘이면 moved가 아니라 invalidated(ambiguous)다', () => {
    const doc = DocxDocument.open(DOCX);
    doc.insertParagraph({ index: 1, text: 'DUP_TOKEN' });
    const ref = doc.inspect().objects.find(
      (entry) => entry.object.kind === 'paragraph' && entry.text === 'DUP_TOKEN',
    )!.ref!;
    expect(doc.referenceCheck(ref).status).toBe('valid');
    // 같은 지문 문단을 둘 더 만들고 원래 자리를 다른 텍스트로 바꾼다 → 후보 2개(ambiguous).
    doc.insertParagraph({ index: 2, text: 'DUP_TOKEN' });
    doc.insertParagraph({ index: 3, text: 'DUP_TOKEN' });
    doc.setParagraphText({ index: 1, text: 'CHANGED_AWAY' });
    const checked = doc.referenceCheck(ref);
    expect(checked.status).toBe('invalidated');
    expect(checked.found).toBe(false);
    expect(checked.reason).toContain('ambiguous');
  });

  it('장부는 발급 지문을 덮어쓰지 않고 rebind/invalidate를 제공한다', () => {
    const ledger = new ReferenceLedger();
    const summary: ObjectSummary = {
      object: { partName: 'word/document.xml', kind: 'paragraph', locator: { paragraphIndex: 0 } },
      text: 'A',
      ref: 'pkref1:docx:paragraph:word/document.xml?paragraphIndex=0',
    };
    const fingerprint = ledger.remember(summary)!;
    expect(fingerprint.text).toBe('A');
    const overwritten = ledger.remember({ ...summary, text: 'B' })!;
    expect(overwritten.text).toBe('A');

    ledger.rebind(summary.ref!, { ...fingerprint, ref: 'pkref1:docx:paragraph:word/document.xml?paragraphIndex=1', index: 1 });
    expect(ledger.get(summary.ref!)).toBeUndefined();
    expect(ledger.get('pkref1:docx:paragraph:word/document.xml?paragraphIndex=1')!.index).toBe(1);
    ledger.invalidate('pkref1:docx:paragraph:word/document.xml?paragraphIndex=1');
    expect(ledger.size()).toBe(0);
  });

  it('checkReference는 순수 함수로도 같은 판정을 낸다', () => {
    const doc = PptxDocument.open(PPTX);
    const summary = doc.inspect().objects.find((entry) => entry.object.kind === 'slide')!;
    const ledger = new ReferenceLedger();
    ledger.remember(summary);
    const checked = checkReference({
      ref: summary.ref!,
      revision: doc.revision.revision,
      resolve: (ref) => doc.resolveReference(ref),
      objects: () => doc.inspect().objects,
      canonicalRef: (resolved) => resolved.ref,
      ledger,
    });
    expect(checked.status).toBe('valid');
    expect(checked.found).toBe(true);
    expect(fingerprintOf(summary).kind).toBe('slide');
  });

  it('같은 지문의 표 쌍둥이가 자기 자리에 살아 있으면 다른 주소의 표를 moved로 오판하지 않고 invalidated다 (m-1)', () => {
    const table = (index: number, text: string): ObjectSummary => ({
      object: { partName: 'word/document.xml', kind: 'table', locator: { table: index } },
      text,
      ref: `pkref1:docx:table:word/document.xml?table=${index}`,
    });
    const ref0 = table(0, '5x3:Part').ref!;
    const current = [table(0, '5x3:CHANGED'), table(1, '5x3:Part')];
    const resolve = (ref: string) => {
      const found = current.find((entry) => entry.ref === ref);
      return found
        ? { ref, partName: 'word/document.xml', kind: 'table', slideIndex: null, shapeId: null, found: true, text: found.text ?? null }
        : { ref, partName: 'word/document.xml', kind: 'table', slideIndex: null, shapeId: null, found: false, text: null };
    };
    const checkWith = (ledger: ReferenceLedger) =>
      checkReference({
        ref: ref0,
        revision: 'rev-2',
        resolve,
        objects: () => current,
        canonicalRef: (resolved) => (resolved.found ? resolved.ref : null),
        ledger,
      });

    // 둘 다 발급 지문을 알고 있는 경우: 표 1은 제자리의 쌍둥이 — 표 0은 이동이 아니라 변경/충돌이다.
    const both = new ReferenceLedger();
    both.remember(table(0, '5x3:Part'));
    both.remember(table(1, '5x3:Part'));
    const collision = checkWith(both);
    expect(collision.status).toBe('invalidated');
    expect(collision.found).toBe(false);
    expect(collision.reason).toContain('ambiguous');
    expect(collision.canonicalRef ?? null).toBeNull();

    // 표 1의 지문을 모르면(발급 전이거나 장부에 없음) 기존대로 유일한 지문 일치를 moved로 찾는다.
    const onlyFirst = new ReferenceLedger();
    onlyFirst.remember(table(0, '5x3:Part'));
    const moved = checkWith(onlyFirst);
    expect(moved.status).toBe('moved');
    expect(moved.found).toBe(true);
    expect(moved.canonicalRef).toBe('pkref1:docx:table:word/document.xml?table=1');
  });
});

describe('A307 — 참조지향 편집', () => {
  it('moved 참조의 canonicalRef로 곧바로 편집할 수 있다', () => {
    const doc = DocxDocument.open(DOCX);
    const ref = doc.inspect().objects.find(
      (entry) => entry.object.kind === 'paragraph' && entry.object.locator['paragraphIndex'] === 3,
    )!.ref!;
    doc.insertParagraph({ index: 1, text: 'shift' });
    const moved = doc.referenceRefresh(ref);
    expect(moved.status).toBe('moved');
    expect(moved.changed).toBe(true);
    const updated = doc.setParagraphText({ index: 4, text: 'THROUGH_CANONICAL' });
    expect(updated.ok).toBe(true);
    const reopened = DocxDocument.open(doc.save());
    expect(reopened.paragraphs()[4]!.text).toBe('THROUGH_CANONICAL');
    expect(moved.ref).toContain('paragraphIndex=4');
  });

  it('PPTX 도형 참조는 partName+shapeId 기준이라 순서 변경에도 살아 있다', () => {
    const doc = PptxDocument.open(PPTX);
    const shape = doc.inspect().objects.find(
      (entry) => entry.object.kind === 'shape' && entry.object.locator['slideIndex'] === 2,
    )!;
    const partName = shape.object.partName;
    doc.moveSlide({ slideIndex: 1, toIndex: 3 });
    const checked = doc.referenceCheck(shape.ref!);
    expect(checked.status).toBe('moved');
    expect(checked.partName).toBe(partName);
    expect(checked.found).toBe(true);
    const edit = doc.setShapeGeometry({ ref: checked.canonicalRef!, y: 12345 });
    expect(edit.ok).toBe(true);
  });
});
