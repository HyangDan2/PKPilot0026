/**
 * WO-0002A A205·A206·A207 — PPTX 객체 제어.
 *
 *  - 도형: 텍스트 상자 추가, 위치/크기/회전(`a:xfrm`), 텍스트 본문, 삭제
 *  - 표: 셀 텍스트, 행 삽입/삭제 (셀 서식·다른 셀 보존)
 *  - 노트: 발표자 노트 편집·생성
 *  - 그림: 대체 텍스트, 바이트 교체
 *  - Stable Object Reference: 조회 → 참조 → 재지목, 삭제된 객체 거부
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { buildManifest, diffManifests, unzipMap } from '@pkpilot0026/opc';
import { PptxDocument } from '@pkpilot0026/pptx';

const INPUT = new Uint8Array(
  readFileSync(fileURLToPath(new URL('../../../fixtures/pptx/complex-deck.pptx', import.meta.url))),
);
const PNG = new Uint8Array(
  readFileSync(fileURLToPath(new URL('../../../fixtures/pptx/replacement.png', import.meta.url))),
);
const BASE = buildManifest(unzipMap(INPUT));

function opened(): PptxDocument {
  return PptxDocument.open(INPUT);
}

function diffOf(bytes: Uint8Array) {
  return diffManifests(BASE, buildManifest(unzipMap(bytes)));
}

function textOf(bytes: Uint8Array, partName: string): string {
  const data = unzipMap(bytes).get(partName);
  if (!data) throw new Error(`${partName} 없음`);
  return new TextDecoder().decode(data);
}

describe('A205 — 도형 위치·크기·회전', () => {
  it('텍스트 상자를 만들고 a:xfrm 값(EMU·회전)을 그대로 읽는다', () => {
    const doc = opened();
    const result = doc.addTextBox({
      slideIndex: 1,
      x: 100_000,
      y: 200_000,
      cx: 3_000_000,
      cy: 500_000,
      rotation: 15,
      text: '새 텍스트 상자',
      name: 'WO-0002A Box',
    });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const shape = doc.shapeAt(1, result.value.shapeId);
    expect(shape.elementKind).toBe('shape');
    expect(shape.name).toBe('WO-0002A Box');
    expect(shape.geometry).toMatchObject({ x: 100_000, y: 200_000, cx: 3_000_000, cy: 500_000, rotation: 15 });
    expect(shape.text).toBe('새 텍스트 상자');

    // 같은 슬라이드의 다른 도형 수는 1만 늘고, 다른 슬라이드는 그대로다.
    expect(doc.shapes(1)).toHaveLength(5);
    expect(doc.shapes(2)).toHaveLength(2);
    const diff = diffOf(doc.save());
    expect(diff.changed).toEqual(['ppt/slides/slide1.xml']);
    expect(diff.added).toEqual([]);
  });

  it('위치·크기·회전을 부분 수정하고, 같은 값을 다시 쓰면 파트가 바뀌지 않는다', () => {
    const doc = opened();
    const title = doc.shapes(1).find((shape) => shape.text === 'Office Standalone')!;
    const moved = doc.setShapeGeometry({ slideIndex: 1, shapeId: title.shapeId, x: 0, cx: 9_000_000, rotation: 90 });
    expect(moved.ok).toBe(true);
    if (!moved.ok) return;
    expect(moved.value.after).toMatchObject({ x: 0, cx: 9_000_000, rotation: 90 });
    expect(moved.value.before).toMatchObject({ x: title.geometry!.x, cx: title.geometry!.cx });
    expect(doc.shapeAt(1, title.shapeId).geometry!.y).toBe(title.geometry!.y);

    const bytes = doc.save();
    const again = doc.setShapeGeometry({ slideIndex: 1, shapeId: title.shapeId, x: 0, cx: 9_000_000, rotation: 90 });
    expect(again.ok).toBe(true);
    if (!again.ok) return;
    expect(again.meta.changedParts).toEqual([]);
    expect(again.meta.revisionAfter).toBe(again.meta.revisionBefore);
    expect(Array.from(doc.save())).toEqual(Array.from(bytes));

    const xml = textOf(bytes, 'ppt/slides/slide1.xml');
    expect(xml).toContain('rot="5400000"');
    expect(xml).toContain(`<a:off x="0" y="${title.geometry!.y}"/>`);
  });

  it('회전을 0으로 되돌리면 rot 속성을 제거한다', () => {
    const doc = opened();
    const title = doc.shapes(1).find((shape) => shape.text === 'Office Standalone')!;
    const turned = doc.setShapeGeometry({ slideIndex: 1, shapeId: title.shapeId, rotation: 45 });
    expect(turned.ok).toBe(true);
    expect(textOf(doc.save(), 'ppt/slides/slide1.xml')).toContain('rot="2700000"');
    const reset = doc.setShapeGeometry({ slideIndex: 1, shapeId: title.shapeId, rotation: 0 });
    expect(reset.ok).toBe(true);
    expect(textOf(doc.save(), 'ppt/slides/slide1.xml')).not.toContain('a:xfrm rot=');
  });

  it('그림과 표 프레임의 xfrm도 바꾼다(그림은 spPr, 표는 p:xfrm)', () => {
    const doc = opened();
    const picture = doc.shapes(5).find((shape) => shape.elementKind === 'picture')!;
    expect(doc.setShapeGeometry({ slideIndex: 5, shapeId: picture.shapeId, cx: 1_000_000 }).ok).toBe(true);
    const chart = doc.shapes(4).find((shape) => shape.elementKind === 'graphicFrame')!;
    expect(doc.setShapeGeometry({ slideIndex: 4, shapeId: chart.shapeId, y: 500_000 }).ok).toBe(true);
    const out = doc.save();
    expect(PptxDocument.open(out).shapeAt(5, picture.shapeId).geometry!.cx).toBe(1_000_000);
    expect(PptxDocument.open(out).shapeAt(4, chart.shapeId).geometry!.y).toBe(500_000);
    expect(PptxDocument.open(out).validate().ok).toBe(true);
  });

  it('음수 크기·빈 요청은 쓰기 전에 거부된다', () => {
    const doc = opened();
    const title = doc.shapes(1)[0]!;
    const negative = doc.setShapeGeometry({ slideIndex: 1, shapeId: title.shapeId, cx: -1 } as never);
    expect(negative.ok).toBe(false);
    if (!negative.ok) expect(negative.error.code).toBe('INVALID_REQUEST');
    const empty = doc.setShapeGeometry({ slideIndex: 1, shapeId: title.shapeId });
    expect(empty.ok).toBe(false);
    if (!empty.ok) expect(empty.error.code).toBe('INVALID_REQUEST');
    expect(diffOf(doc.save()).identicalPayload).toBe(true);
  });
});

describe('A206 — 도형 텍스트·삭제', () => {
  it('문단 여러 개를 쓰고 a:bodyPr를 유지한다', () => {
    const doc = opened();
    const title = doc.shapes(1).find((shape) => shape.text === 'Office Standalone')!;
    const result = doc.setShapeText({
      slideIndex: 1,
      shapeId: title.shapeId,
      paragraphs: ['첫 문단', '둘째 문단'],
    });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.before).toBe('Office Standalone');
    expect(result.value.after).toBe('첫 문단\n둘째 문단');
    expect(doc.shapeAt(1, title.shapeId).text).toBe('첫 문단\n둘째 문단');
    const xml = textOf(doc.save(), 'ppt/slides/slide1.xml');
    expect(xml).toContain('<a:bodyPr wrap="square"><a:spAutoFit/></a:bodyPr>');
    expect(xml).toContain('<a:t>첫 문단</a:t>');
    expect(PptxDocument.open(doc.save()).findRuns('둘째 문단')).toHaveLength(1);
  });

  it('도형을 지우면 그 도형만 사라지고 같은 슬라이드의 다른 도형은 남는다', () => {
    const doc = opened();
    const before = doc.shapes(2);
    const target = before.find((shape) => shape.table)!;
    const result = doc.deleteShape({ slideIndex: 2, shapeId: target.shapeId });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.elementKind).toBe('graphicFrame');
    const after = doc.shapes(2);
    expect(after).toHaveLength(before.length - 1);
    expect(after.map((shape) => shape.shapeId)).toEqual(
      before.filter((shape) => shape.shapeId !== target.shapeId).map((shape) => shape.shapeId),
    );
    expect(doc.runs(2).some((run) => run.text.includes('byte-identical unless targeted'))).toBe(false);
    // 표 1개가 사라졌으니 인벤토리도 그에 맞게 바뀐다.
    expect(doc.inspect().objects.some((entry) => entry.object.kind === 'table')).toBe(false);
    expect(PptxDocument.open(doc.save()).validate().ok).toBe(true);
  });

  it('그림에는 텍스트 본문을 만들지 않는다(UNSUPPORTED_FEATURE, 문서 무변경)', () => {
    const doc = opened();
    const picture = doc.shapes(5).find((shape) => shape.elementKind === 'picture')!;
    const result = doc.setShapeText({ slideIndex: 5, shapeId: picture.shapeId, text: 'no' });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error.code).toBe('UNSUPPORTED_FEATURE');
    expect(diffOf(doc.save()).identicalPayload).toBe(true);
  });

  it('없는 도형은 TARGET_NOT_FOUND다', () => {
    const doc = opened();
    const result = doc.setShapeText({ slideIndex: 1, shapeId: '999', text: 'x' });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error.code).toBe('TARGET_NOT_FOUND');
  });
});

describe('A206 — 표 편집', () => {
  it('셀 텍스트를 바꾸고 다른 셀·셀 서식은 보존한다', () => {
    const doc = opened();
    const table = doc.shapes(2).find((shape) => shape.table)!;
    const result = doc.setTableCellText({
      slideIndex: 2,
      shapeId: table.shapeId,
      row: 1,
      col: 2,
      text: 'EDITED_CELL',
    });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.before).toBe('byte-identical unless targeted');
    expect(result.value.after).toBe('EDITED_CELL');

    const xml = textOf(doc.save(), 'ppt/slides/slide2.xml');
    expect(xml).toContain('<a:t>EDITED_CELL</a:t>');
    expect(xml).toContain('<a:t>Part group</a:t>');
    expect(xml).toContain('<a:t>never re-serialised</a:t>');
    expect(xml).toContain('<a:defRPr sz="1200" b="0"/>');
    expect(doc.runs(2).filter((run) => run.cell !== null)).toHaveLength(15);
    expect(diffOf(doc.save()).changed).toEqual(['ppt/slides/slide2.xml']);
  });

  it('행을 넣고 지운다 — 행 수·구조가 맞고 텍스트는 비어 있다', () => {
    const doc = opened();
    const table = doc.shapes(2).find((shape) => shape.table)!;
    const inserted = doc.insertTableRow({ slideIndex: 2, shapeId: table.shapeId, at: 4 });
    expect(inserted.ok).toBe(true);
    if (!inserted.ok) return;
    expect(inserted.value.rows).toBe(6);
    expect(doc.shapeAt(2, table.shapeId).table).toEqual({ rows: 6, cols: 3 });
    // 새 행(5번째)의 셀 텍스트는 모두 비어 있다(서식 구조만 복제).
    const insertedRuns = doc.runs(2).filter((run) => run.cell?.row === 5);
    expect(insertedRuns).toHaveLength(3);
    expect(insertedRuns.every((run) => run.text === '')).toBe(true);

    const deleted = doc.deleteTableRow({ slideIndex: 2, shapeId: table.shapeId, row: 5 });
    expect(deleted.ok).toBe(true);
    if (!deleted.ok) return;
    expect(deleted.value.rows).toBe(5);
    expect(doc.shapeAt(2, table.shapeId).table).toEqual({ rows: 5, cols: 3 });
    expect(PptxDocument.open(doc.save()).validate().ok).toBe(true);
  });

  it('마지막 행 삭제·범위 밖 셀은 거부되고 문서가 바뀌지 않는다', () => {
    const doc = opened();
    const table = doc.shapes(2).find((shape) => shape.table)!;
    const outside = doc.setTableCellText({ slideIndex: 2, shapeId: table.shapeId, row: 9, col: 0, text: 'x' });
    expect(outside.ok).toBe(false);
    if (!outside.ok) expect(outside.error.code).toBe('TARGET_NOT_FOUND');

    for (let row = 4; row >= 1; row -= 1) {
      expect(doc.deleteTableRow({ slideIndex: 2, shapeId: table.shapeId, row }).ok).toBe(true);
    }
    const last = doc.deleteTableRow({ slideIndex: 2, shapeId: table.shapeId, row: 0 });
    expect(last.ok).toBe(false);
    if (!last.ok) expect(last.error.code).toBe('INVALID_REQUEST');
    expect(doc.shapeAt(2, table.shapeId).table!.rows).toBe(1);
  });

  it('표가 아닌 도형은 TARGET_NOT_FOUND다', () => {
    const doc = opened();
    const title = doc.shapes(1)[0]!;
    expect(doc.setTableCellText({ slideIndex: 1, shapeId: title.shapeId, row: 0, col: 0, text: 'x' }).ok).toBe(false);
  });
});

describe('A206 — 발표자 노트', () => {
  it('기존 노트를 편집하고 노트 파트만 바뀐다', () => {
    const doc = opened();
    const notesPart = doc.slides()[0]!.notesPartName!;
    const result = doc.setNotesText({ slideIndex: 1, paragraphs: ['노트 1줄', '노트 2줄'] });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.created).toBe(false);
    expect(result.value.before).toContain('발표자 노트 1');
    expect(result.value.partName).toBe(notesPart);
    expect(diffOf(doc.save()).changed).toEqual([notesPart]);

    const inspected = doc.inspectNotes({ slideIndex: 1 });
    expect(inspected.ok).toBe(true);
    if (!inspected.ok) return;
    expect(inspected.value.notes[0]!.text).toBe('노트 1줄\n노트 2줄');
    expect(PptxDocument.open(doc.save()).runs(1).every((run) => !run.text.includes('발표자 노트 1'))).toBe(true);
  });

  it('노트가 없는 슬라이드는 노트 슬라이드를 만들어 붙인다(관계·콘텐츠 타입 포함)', () => {
    const doc = opened();
    expect(doc.slides()[3]!.notesPartName).toBeNull();
    const result = doc.setNotesText({ slideIndex: 4, text: '새 노트' });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.created).toBe(true);
    expect(result.value.partName).toBe('ppt/notesSlides/notesSlide3.xml');

    const out = doc.save();
    const parts = unzipMap(out);
    expect(parts.has('ppt/notesSlides/notesSlide3.xml')).toBe(true);
    expect(parts.has('ppt/notesSlides/_rels/notesSlide3.xml.rels')).toBe(true);
    expect(new TextDecoder().decode(parts.get('[Content_Types].xml'))).toContain(
      '/ppt/notesSlides/notesSlide3.xml',
    );
    const slideRels = new TextDecoder().decode(parts.get('ppt/slides/_rels/slide4.xml.rels'));
    expect(slideRels).toContain('notesSlide3.xml');

    const reopened = PptxDocument.open(out);
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.slides()[3]!.notesPartName).toBe('ppt/notesSlides/notesSlide3.xml');
    expect(reopened.inspectNotes({ slideIndex: 4 }).ok).toBe(true);
    if (reopened.inspectNotes({ slideIndex: 4 }).ok) {
      expect((reopened.inspectNotes({ slideIndex: 4 }) as { value: { notes: Array<{ text: string }> } }).value.notes[0]!.text).toBe(
        '새 노트',
      );
    }
  });
});

describe('A206 — 그림', () => {
  it('대체 텍스트는 descr만 바꾸고 그림 바이트는 그대로 둔다', () => {
    const doc = opened();
    const picture = doc.shapes(5).find((shape) => shape.elementKind === 'picture')!;
    const result = doc.setImageAltText({ slideIndex: 5, shapeId: picture.shapeId, description: '배너 이미지' });
    expect(result.ok).toBe(true);
    expect(doc.shapeAt(5, picture.shapeId).description).toBe('배너 이미지');
    const diff = diffOf(doc.save());
    expect(diff.changed).toEqual(['ppt/slides/slide5.xml']);
    expect(diff.changed).not.toContain('ppt/media/image1.png');
  });

  it('그림 데이터를 같은 포맷으로 교체하면 미디어 파트만 바뀐다', () => {
    const doc = opened();
    const picture = doc.shapes(5).find((shape) => shape.elementKind === 'picture')!;
    const result = doc.replaceImage({
      slideIndex: 5,
      shapeId: picture.shapeId,
      dataBase64: Buffer.from(PNG).toString('base64'),
    });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.partName).toBe('ppt/media/image1.png');
    expect(result.value.bytesAfter).toBe(PNG.length);
    const out = doc.save();
    expect(unzipMap(out).get('ppt/media/image1.png')).toEqual(PNG);
    expect(unzipMap(out).get('ppt/media/image2.png')).toEqual(unzipMap(INPUT).get('ppt/media/image2.png'));
    const diff = diffOf(out);
    expect(diff.changed).toEqual(['ppt/media/image1.png']);
    expect(diff.removed).toEqual([]);
    expect(PptxDocument.open(out).validate().ok).toBe(true);
  });

  it('포맷이 다른 바이트는 UNSUPPORTED_VALUE로 거부한다', () => {
    const doc = opened();
    const picture = doc.shapes(5).find((shape) => shape.elementKind === 'picture')!;
    const jpeg = new Uint8Array([0xff, 0xd8, 0xff, 0x00, 0x10]);
    const result = doc.replaceImage({
      slideIndex: 5,
      shapeId: picture.shapeId,
      dataBase64: Buffer.from(jpeg).toString('base64'),
    });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error.code).toBe('UNSUPPORTED_VALUE');
    expect(diffOf(doc.save()).identicalPayload).toBe(true);
  });

  it('그림이 아닌 도형의 이미지 교체는 TARGET_NOT_FOUND다', () => {
    const doc = opened();
    const title = doc.shapes(1)[0]!;
    const result = doc.replaceImage({ slideIndex: 1, shapeId: title.shapeId, dataBase64: 'AAAA' });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error.code).toBe('TARGET_NOT_FOUND');
  });
});

describe('A207 — Stable Object Reference', () => {
  it('inspect가 돌려준 ref로 같은 도형을 다시 지목한다', () => {
    const doc = opened();
    const summary = doc.inspect().objects.find((entry) => entry.object.kind === 'shape' && entry.ref)!;
    expect(summary.ref).toMatch(/^pkref1:pptx:shape:ppt\/slides\/slide\d+\.xml\?/);
    const resolved = doc.resolveReference(summary.ref!);
    expect(resolved.found).toBe(true);
    expect(resolved.slideIndex).toBe(summary.object.locator['slideIndex']);

    const moved = doc.setShapeGeometry({ ref: summary.ref!, y: 42 });
    expect(moved.ok).toBe(true);
    expect(moved.ok && moved.value.shapeId).toBe(String(summary.object.locator['shapeId']));
  });

  it('슬라이드 순서가 바뀌어도 ref는 같은 객체를 가리킨다(파트 기준)', () => {
    const doc = opened();
    const ref = doc.inspect().objects.find((entry) => entry.object.kind === 'slide' && entry.object.locator['slideIndex'] === 5)!
      .ref!;
    expect(doc.moveSlide({ slideIndex: 5, toIndex: 1 }).ok).toBe(true);
    const resolved = doc.resolveReference(ref);
    expect(resolved.found).toBe(true);
    expect(resolved.slideIndex).toBe(1);
    expect(resolved.partName).toBe('ppt/slides/slide5.xml');
  });

  it('삭제된 객체의 ref는 found=false로 보고하고 편집은 TARGET_NOT_FOUND다', () => {
    const doc = opened();
    const ref = doc.inspect().objects.find((entry) => entry.object.kind === 'shape')!.ref!;
    const shapeId = String(doc.inspect().objects.find((entry) => entry.ref === ref)!.object.locator['shapeId']);
    const slideIndex = Number(doc.inspect().objects.find((entry) => entry.ref === ref)!.object.locator['slideIndex']);
    expect(doc.deleteShape({ slideIndex, shapeId }).ok).toBe(true);
    expect(doc.resolveReference(ref).found).toBe(false);
    const edit = doc.setShapeGeometry({ ref, y: 1 });
    expect(edit.ok).toBe(false);
    if (!edit.ok) expect(edit.error.code).toBe('TARGET_NOT_FOUND');
  });

  it('ref와 slideIndex/shapeId를 함께 주면 INVALID_REQUEST다', () => {
    const doc = opened();
    const ref = doc.inspect().objects.find((entry) => entry.object.kind === 'shape')!.ref!;
    const result = doc.setShapeGeometry({ ref, slideIndex: 1, shapeId: '2', y: 1 });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error.code).toBe('INVALID_REQUEST');
  });

  it('형식이 아닌 참조는 INVALID_REQUEST다', () => {
    const doc = opened();
    const result = doc.setShapeGeometry({ ref: 'not-a-ref', y: 1 });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error.code).toBe('INVALID_REQUEST');
  });
});
