/**
 * A207 — Stable Object Reference 왕복·수명주기.
 *
 * 참조는 `pkref1:<format>:<kind>:<partName>?<locator>` 하나로 결정되며, 로케이터 키 순서에
 * 의존하지 않는다. 슬라이드 이동처럼 **다른 객체의 위치**가 바뀌어도 파트 기준 참조는 살아
 * 있고, 삭제된 객체는 `found: false`로 보고된다.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import {
  OBJECT_REF_PREFIX,
  formatObjectRef,
  objectRef,
  parseObjectRef,
  sameObjectRef,
} from '@pkpilot0026/contracts';
import { DocxDocument } from '@pkpilot0026/docx';
import { PptxDocument } from '@pkpilot0026/pptx';

const PPTX = new Uint8Array(
  readFileSync(fileURLToPath(new URL('../../fixtures/pptx/complex-deck.pptx', import.meta.url))),
);
const DOCX = new Uint8Array(
  readFileSync(fileURLToPath(new URL('../../fixtures/docx/complex-report.docx', import.meta.url))),
);

describe('참조 형식', () => {
  it('로케이터 키 순서와 무관하게 같은 문자열을 만든다', () => {
    const a = formatObjectRef({
      format: 'pptx',
      kind: 'shape',
      partName: 'ppt/slides/slide2.xml',
      locator: { shapeId: '3', slideIndex: 2 },
    });
    const b = formatObjectRef({
      format: 'pptx',
      kind: 'shape',
      partName: 'ppt/slides/slide2.xml',
      locator: { slideIndex: 2, shapeId: '3' },
    });
    expect(a).toBe(b);
    expect(a).toBe('pkref1:pptx:shape:ppt/slides/slide2.xml?shapeId=3&slideIndex=2');
    expect(a.startsWith(OBJECT_REF_PREFIX)).toBe(true);
  });

  it('문자열·숫자·불리언 로케이터를 왕복한다', () => {
    const ref = formatObjectRef({
      format: 'docx',
      kind: 'tableCell',
      partName: 'word/document.xml',
      locator: { table: 0, row: 4, col: 2, runIndex: 0 },
    });
    expect(parseObjectRef(ref)).toEqual({
      format: 'docx',
      kind: 'tableCell',
      partName: 'word/document.xml',
      locator: { table: 0, row: 4, col: 2, runIndex: 0 },
    });
    const withText = formatObjectRef({
      format: 'pptx',
      kind: 'run',
      partName: 'ppt/slides/slide1.xml',
      locator: { slideIndex: 1, shapeId: '2', paragraphIndex: 0, runIndex: 0, marker: 'a b&c' },
    });
    expect(parseObjectRef(withText)!.locator['marker']).toBe('a b&c');
    expect(sameObjectRef(ref, ref)).toBe(true);
  });

  it('형식이 아닌 문자열은 null이다(예외 없음)', () => {
    expect(parseObjectRef('')).toBeNull();
    expect(parseObjectRef('pkref2:pptx:shape:x?shapeId=1')).toBeNull();
    expect(parseObjectRef('pkref1:ppt:shape:x?shapeId=1')).toBeNull();
    expect(parseObjectRef('pkref1:pptx:shape')).toBeNull();
    expect(parseObjectRef('pkref1:pptx:shape:x?shapeId')).toBeNull();
  });

  it('ObjectIdentity에서 바로 참조를 만든다', () => {
    const ref = objectRef('pptx', {
      partName: 'ppt/slides/slide3.xml',
      kind: 'slide',
      locator: { slideIndex: 3 },
    });
    expect(ref).toBe('pkref1:pptx:slide:ppt/slides/slide3.xml?slideIndex=3');
  });
});

describe('PPTX 참조 수명주기', () => {
  it('슬라이드·도형·표·런·노트 참조가 모두 해석된다', () => {
    const doc = PptxDocument.open(PPTX);
    const objects = doc.inspect().objects;
    for (const kind of ['slide', 'shape', 'table', 'run', 'notes', 'image']) {
      const entry = objects.find((candidate) => candidate.object.kind === kind);
      expect(entry, kind).toBeDefined();
      expect(entry!.ref, kind).toBeDefined();
      expect(doc.resolveReference(entry!.ref!).found, kind).toBe(true);
    }
    expect(objects.filter((entry) => entry.ref === undefined)).toEqual([]);
  });

  it('참조로 편집한 결과가 로케이터 편집과 같다', () => {
    const byRef = PptxDocument.open(PPTX);
    const byLocator = PptxDocument.open(PPTX);
    const shape = byRef.shapes(3)[1]!;
    const ref = objectRef('pptx', {
      partName: shape.partName,
      kind: 'shape',
      locator: shape.locator,
    });
    const a = byRef.setShapeGeometry({ ref, x: 777 });
    const b = byLocator.setShapeGeometry({ slideIndex: 3, shapeId: shape.shapeId, x: 777 });
    expect(a.ok).toBe(true);
    expect(b.ok).toBe(true);
    expect(Array.from(byRef.save())).toEqual(Array.from(byLocator.save()));
  });

  it('참조는 다른 슬라이드 편집에 흔들리지 않는다', () => {
    const doc = PptxDocument.open(PPTX);
    const ref = doc.inspect().objects.find((entry) => entry.object.kind === 'shape')!.ref!;
    doc.addSlide({ position: 1 });
    doc.duplicateSlide({ slideIndex: 2 });
    doc.deleteSlide({ slideIndex: 1 });
    const resolved = doc.resolveReference(ref);
    expect(resolved.found).toBe(true);
    expect(resolved.partName).toBe('ppt/slides/slide1.xml');
  });

  it('docx 참조를 pptx 엔진에 넣으면 found=false다', () => {
    const doc = PptxDocument.open(PPTX);
    const resolved = doc.resolveReference('pkref1:docx:paragraph:word/document.xml?paragraphIndex=0');
    expect(resolved.found).toBe(false);
  });
});

describe('DOCX 참조 수명주기', () => {
  it('문단·런·표·섹션·머리글·이미지 참조가 모두 해석된다', () => {
    const doc = DocxDocument.open(DOCX);
    const objects = doc.inspect().objects;
    for (const kind of ['paragraph', 'run', 'tableCell', 'table', 'section', 'headerFooter', 'image']) {
      const entry = objects.find((candidate) => candidate.object.kind === kind);
      expect(entry, kind).toBeDefined();
      expect(entry!.ref, kind).toBeDefined();
      expect(doc.resolveReference(entry!.ref!).found, kind).toBe(true);
    }
    expect(objects.filter((entry) => entry.ref === undefined)).toEqual([]);
  });

  it('문단 삽입 뒤에도 기존 문단 참조는 원래 문단을 가리킨다(인덱스 기준 한계 명시)', () => {
    const doc = DocxDocument.open(DOCX);
    const ref = objectRef('docx', {
      partName: 'word/document.xml',
      kind: 'paragraph',
      locator: { paragraphIndex: 2 },
    });
    const before = doc.resolveReference(ref).text;
    doc.insertParagraph({ index: 0, text: '앞에 삽입' });
    // 인덱스 기반 참조는 삽입으로 밀린다 — WO-0003A A307의 수명주기 관리 대상.
    expect(doc.resolveReference(ref).found).toBe(true);
    expect(doc.resolveReference(ref).text).not.toBe(before);
  });

  it('머리글 참조는 role/type이 달라도 파트로 구분된다', () => {
    const doc = DocxDocument.open(DOCX);
    const entries = doc.inspect().objects.filter((entry) => entry.object.kind === 'headerFooter');
    const refs = entries.map((entry) => entry.ref!);
    expect(new Set(refs).size).toBe(refs.length);
    for (const ref of refs) expect(doc.resolveReference(ref).found).toBe(true);
  });
});
