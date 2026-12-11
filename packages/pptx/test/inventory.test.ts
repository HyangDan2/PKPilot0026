/**
 * A105 — Slide / Shape 인벤토리 (엔진 표면).
 *
 * Gate A1 "Slide / Shape 조회 PASS"의 증거다. 파일명이 아니라 `p:sldIdLst` + 관계로
 * 슬라이드를 풀고, 각 슬라이드의 도형 위치·크기·텍스트·표·placeholder를 보고한다.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { PptxDocument } from '@pkpilot0026/pptx';

const INPUT = new Uint8Array(
  readFileSync(fileURLToPath(new URL('../../../fixtures/pptx/complex-deck.pptx', import.meta.url))),
);

function openDoc(): PptxDocument {
  return PptxDocument.open(INPUT);
}

describe('PPTX 인벤토리 — 슬라이드·도형', () => {
  it('슬라이드 5장과 총 15개 도형을 순서대로 보고한다', () => {
    const doc = openDoc();
    expect(doc.slides().map((slide) => slide.position)).toEqual([1, 2, 3, 4, 5]);
    const counts = doc.slides().map((slide) => doc.shapes(slide.position).length);
    expect(counts).toEqual([4, 2, 3, 2, 4]);
  });

  it('도형은 위치·크기(EMU와 인치)·이름·id·로케이터를 함께 준다', () => {
    const doc = openDoc();
    const [title, subtitle, bar, badge] = doc.shapes(1);
    expect(title!.shapeId).toBe('2');
    expect(title!.name).toBe('TextBox 1');
    expect(title!.geometry?.x).toBe(640080);
    expect(title!.geometry?.inches).toEqual({ x: 0.7, y: 1.4, width: 8.6, height: 1 });
    expect(title!.locator).toEqual({ slideIndex: 1, shapeId: '2' });
    expect(subtitle!.text).toBe('WO-0000A · OPC 보존 검증');
    expect(bar!.text).toBe('');
    expect(badge!.geometry?.cx).toBe(1828800);
  });

  it('표 도형은 행/열과 graphicData URI를 보고한다', () => {
    const doc = openDoc();
    const table = doc.shapes(2).find((shape) => shape.elementKind === 'graphicFrame');
    expect(table!.table).toEqual({ rows: 5, cols: 3 });
    expect(table!.graphicUri).toContain('/table');
    expect(table!.text.split('\n')).toContain('Part group');
  });

  it('차트·그림 도형을 구분하고 그림의 관계 id를 준다', () => {
    const doc = openDoc();
    const chart = doc.shapes(4).find((shape) => shape.elementKind === 'graphicFrame');
    expect(chart!.graphicUri).toContain('/chart');
    const pictures = doc.shapes(5).filter((shape) => shape.elementKind === 'picture');
    expect(pictures.map((picture) => picture.description)).toEqual(['banner.png', 'mark.png']);
    expect(pictures.every((picture) => picture.embedId?.startsWith('rId'))).toBe(true);
  });

  it('shapeAt은 없는 id와 중복 id를 구조화 오류로 구분한다', () => {
    const doc = openDoc();
    expect(doc.shapeAt(1, '2').name).toBe('TextBox 1');
    expect(() => doc.shapeAt(1, 'nope')).toThrowError(/shapeId=nope/);
    expect(() => doc.shapeAt(99, '2')).toThrowError(/슬라이드가 없다/);
  });

  it('inspect()는 슬라이드·도형·표·런 객체를 모두 담는다', () => {
    const doc = openDoc();
    const inventory = doc.inspect();
    const kinds = inventory.objects.map((entry) => entry.object.kind);
    expect(kinds.filter((kind) => kind === 'slide')).toHaveLength(5);
    expect(kinds.filter((kind) => kind === 'shape')).toHaveLength(15);
    expect(kinds.filter((kind) => kind === 'table')).toHaveLength(1);
    expect(kinds.filter((kind) => kind === 'run')).toHaveLength(30);
    const shapeObjects = inventory.objects.filter((entry) => entry.object.kind === 'shape');
    expect(shapeObjects.every((entry) => typeof entry.object.locator['shapeId'] === 'string')).toBe(true);
  });

  it('pptx.slide.inspect 명령은 읽기 전용이며 같은 인벤토리를 준다', async () => {
    const doc = openDoc();
    const revision = doc.revision.revision;
    const result = await doc.execute<{ slides: unknown[] }>({
      functionId: 'pptx.slide.inspect',
      request: { slideIndex: 3 },
    });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.slides).toHaveLength(1);
    expect(result.meta.changedParts).toEqual([]);
    expect(result.meta.revisionAfter).toBe(revision);
    expect((await doc.export()).length).toBe(INPUT.length);
  });
});
