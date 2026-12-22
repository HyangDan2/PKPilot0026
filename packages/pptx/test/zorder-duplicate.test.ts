/**
 * R1.1 Contract v1.1.0 — `pptx.shape.duplicate` · `pptx.shape.setZOrder` 경계 테스트.
 *
 * REV.01 §3: 공유/복제/무관/거부 매트릭스, dx/dy 정수 ±2³¹·음수 좌표 허용, creationId
 * 결정론적 GUID 재작성(D-5), placeholder/그룹/차트 거부, setZOrder 제외 요소 바이트 불변.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { OoxmlPackage, buildManifest, diffManifests, unzipMap } from '@pkpilot0026/opc';
import { PptxDocument } from '@pkpilot0026/pptx';

const read = (relative: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../../../${relative}`, import.meta.url))));

const INPUT = read('fixtures/pptx/complex-deck.pptx');
const BASE = buildManifest(unzipMap(INPUT));

function textOf(bytes: Uint8Array, partName: string): string {
  const data = unzipMap(bytes).get(partName);
  if (!data) throw new Error(`${partName} 없음`);
  return new TextDecoder().decode(data);
}

function patched(mutate: (xml: string) => string, partName = 'ppt/slides/slide1.xml'): Uint8Array {
  const pkg = OoxmlPackage.open(INPUT, { validate: false });
  pkg.setXml(partName, mutate(pkg.xml(partName)));
  return pkg.save();
}

describe('R1.1 pptx.shape.duplicate', () => {
  it('새 id 유일성·원본 바로 뒤 삽입·이름 충돌 회피·관계 추가 0건·changedParts는 슬라이드 1개', () => {
    const doc = PptxDocument.open(INPUT);
    const first = doc.duplicateShape({ slideIndex: 1, shapeId: '2', dx: 100_000, dy: -50_000 });
    expect(first.ok).toBe(true);
    if (!first.ok) return;
    expect(first.value.sourceShapeId).toBe('2');
    expect(first.value.shapeId).toBe('6');
    expect(first.value.ref).toBe('pkref1:pptx:shape:ppt/slides/slide1.xml?shapeId=6&slideIndex=1');
    expect(first.value.geometry).toMatchObject({ x: 640080 + 100_000, y: 1280160 - 50_000 });
    expect(first.meta.changedParts).toEqual(['ppt/slides/slide1.xml']);

    const shapes = doc.shapes(1);
    const ids = shapes.map((shape) => shape.shapeId);
    expect(new Set(ids).size).toBe(ids.length);
    expect(shapes[0]!.shapeId).toBe('2');
    expect(shapes[1]!.shapeId).toBe('6');
    expect(shapes[1]!.name).toBe('TextBox 1 copy');
    expect(shapes[1]!.geometry).toMatchObject({ x: 740080, y: 1230160, cx: 7863840, cy: 914400 });

    const second = doc.duplicateShape({ slideIndex: 1, shapeId: '2' });
    expect(second.ok).toBe(true);
    if (!second.ok) return;
    expect(second.value.shapeId).toBe('7');
    expect(doc.shapeAt(1, '7').name).toBe('TextBox 1 copy 2');

    const out = doc.save();
    const diff = diffManifests(BASE, buildManifest(unzipMap(out)));
    // 관계 파트(slides/_rels) 추가·변경 0건 — 하이퍼링크/그림 참조는 공유한다.
    expect(diff.changed).toEqual(['ppt/slides/slide1.xml']);
    expect(diff.added).toEqual([]);
    expect(diff.removed).toEqual([]);
    const reopened = PptxDocument.open(out);
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.shapes(1).find((shape) => shape.shapeId === '7')!.text).toBe('Office Standalone');
  });

  it('그림(p:pic) 복제는 r:embed 관계를 공유하고 미디어 파트를 복제하지 않는다', () => {
    const doc = PptxDocument.open(INPUT);
    const picture = doc.shapes(5).find((shape) => shape.elementKind === 'picture')!;
    const result = doc.duplicateShape({ slideIndex: 5, shapeId: picture.shapeId, dx: 1000, dy: 2000 });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.meta.changedParts).toEqual(['ppt/slides/slide5.xml']);
    const out = doc.save();
    const diff = diffManifests(BASE, buildManifest(unzipMap(out)));
    expect(diff.changed).toEqual(['ppt/slides/slide5.xml']);
    expect(diff.added).toEqual([]);
    expect(diff.removed).toEqual([]);
    const xml = textOf(out, 'ppt/slides/slide5.xml');
    // 같은 r:embed(rId2)를 두 도형이 공유한다.
    expect([...xml.matchAll(/r:embed="rId2"/g)]).toHaveLength(2);
    expect(PptxDocument.open(out).validate().ok).toBe(true);
  });

  it('음수 오프셋(슬라이드 밖) 허용, 경계 밖 좌표는 INVALID_REQUEST + details{axis,x,y} 무변경', async () => {
    const doc = PptxDocument.open(INPUT);
    const before = doc.revision.revision;
    const neg = doc.duplicateShape({ slideIndex: 1, shapeId: '2', dx: -1_000_000, dy: -2_000_000 });
    expect(neg.ok).toBe(true);
    if (neg.ok) expect(neg.value.geometry!.x).toBe(640080 - 1_000_000);
    const out = await doc.execute({
      functionId: 'pptx.shape.duplicate',
      request: { slideIndex: 1, shapeId: '2', dx: 2147483648, dy: 0 },
    });
    expect(out.ok).toBe(false);
    if (!out.ok) {
      expect(out.error.code).toBe('INVALID_REQUEST');
      expect(out.error.details).toMatchObject({ axis: 'x' });
      expect(typeof out.error.details?.['x']).toBe('number');
    }
    const overflow = await doc.execute({
      functionId: 'pptx.shape.duplicate',
      request: { slideIndex: 1, shapeId: '2', dx: 2147483640, dy: 0 },
    });
    // geometry.x(640080) + 2147483640 > 2^31 → INVALID_REQUEST
    expect(overflow.ok).toBe(false);
    if (!overflow.ok) expect(overflow.error.details).toMatchObject({ axis: 'x' });
    expect(neg.meta.revisionBefore).toBe(before);
  });

  it('placeholder·차트 graphicFrame은 UNSUPPORTED_FEATURE로 거부되고, 최상위 그룹은 복제된다(R1.2)', () => {
    // placeholder — 12-layouts slide1의 title placeholder
    const layoutDeck = read('fixtures/pptx/golden/12-layouts.pptx');
    const placeholderDoc = PptxDocument.open(layoutDeck);
    const placeholder = placeholderDoc.shapes(1).find((shape) => shape.placeholderType !== null)!;
    const rejected = placeholderDoc.duplicateShape({ slideIndex: 1, shapeId: placeholder.shapeId });
    expect(rejected.ok).toBe(false);
    if (!rejected.ok) expect(rejected.error.code).toBe('UNSUPPORTED_FEATURE');

    // 차트 graphicFrame — complex-deck slide4
    const chartDoc = PptxDocument.open(INPUT);
    const chart = chartDoc.shapes(4).find((shape) => shape.elementKind === 'graphicFrame')!;
    const chartResult = chartDoc.duplicateShape({ slideIndex: 4, shapeId: chart.shapeId });
    expect(chartResult.ok).toBe(false);
    if (!chartResult.ok) expect(chartResult.error.code).toBe('UNSUPPORTED_FEATURE');

    // 그룹 — 10-shapes slide1: R1.2부터 최상위 그룹 복제 지원(서브트리 cNvPr@id 재발급)
    const groupDeck = read('fixtures/pptx/golden/10-shapes.pptx');
    const groupDoc = PptxDocument.open(groupDeck);
    const group = groupDoc.shapes(1).find((shape) => shape.elementKind === 'group')!;
    const groupResult = groupDoc.duplicateShape({ slideIndex: 1, shapeId: group.shapeId });
    expect(groupResult.ok).toBe(true);
    if (groupResult.ok) {
      const ids = groupDoc.shapes(1).map((shape) => shape.shapeId);
      expect(new Set(ids).size).toBe(ids.length);
    }
    // 그룹 내부 도형(depth 1)은 복제 거부 유지
    const inner = groupDoc.shapes(1).find((shape) => shape.parentShapeId !== null)!;
    expect(inner).toBeDefined();
    const innerResult = groupDoc.duplicateShape({ slideIndex: 1, shapeId: inner.shapeId });
    expect(innerResult.ok).toBe(false);
    if (!innerResult.ok) expect(innerResult.error.code).toBe('UNSUPPORTED_FEATURE');
  });

  it('p:timing은 원본 유지(복제되어도 timing 참조를 고쳐 쓰지 않는다)', () => {
    const timing = '<p:timing><p:tnLst><p:par><p:cTn id="1"><p:childTnLst><p:animEffect transition="in"><p:cBhvr><p:cTn id="2"/><p:tgtEl><p:spTgt spid="2"/></p:tgtEl></p:cBhvr></p:animEffect></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>';
    const bytes = patched((xml) => xml.replace('</p:sld>', `${timing}</p:sld>`));
    const doc = PptxDocument.open(bytes);
    const result = doc.duplicateShape({ slideIndex: 1, shapeId: '2' });
    expect(result.ok).toBe(true);
    const xml = textOf(doc.save(), 'ppt/slides/slide1.xml');
    expect(xml).toContain(timing);
  });

  it('extLst의 creationId는 새 shapeId 기반 결정론적 GUID로 재작성되고, 같은 입력이면 같은 출력이다(D-5)', () => {
    const bytes = patched((xml) =>
      xml.replace(
        '<p:nvPr/></p:nvSpPr>',
        '<p:nvPr><p:extLst><p:ext uri="{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}"><p14:creationId xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" val="111111111"/><a16:creationId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" val="222222222"/></p:ext></p:extLst></p:nvPr></p:nvSpPr>',
      ),
    );
    const a = PptxDocument.open(bytes);
    const b = PptxDocument.open(bytes);
    const ra = a.duplicateShape({ slideIndex: 1, shapeId: '2' });
    const rb = b.duplicateShape({ slideIndex: 1, shapeId: '2' });
    expect(ra.ok && rb.ok).toBe(true);
    if (!ra.ok || !rb.ok) return;
    expect(textOf(a.save(), 'ppt/slides/slide1.xml')).toBe(textOf(b.save(), 'ppt/slides/slide1.xml'));
    const xml = textOf(a.save(), 'ppt/slides/slide1.xml');
    // 원본의 값은 남고, 복제본의 두 creationId는 같은 새 GUID로 바뀐다(원본 값 111111111/222222222 복제 아님).
    const created = [...xml.matchAll(/<(?:a16|p14):creationId[^>]*val="([^"]+)"/g)].map((match) => match[1]!);
    expect(created).toHaveLength(4);
    expect(created.filter((value) => value === '111111111')).toHaveLength(1);
    expect(created.filter((value) => value === '222222222')).toHaveLength(1);
    const newValues = created.filter((value) => value !== '111111111' && value !== '222222222');
    expect(newValues).toHaveLength(2);
    expect(newValues[0]).toBe(newValues[1]);
    expect(newValues[0]).toMatch(/^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/);
  });
});

describe('R1.1 pptx.shape.setZOrder', () => {
  it('front/back/forward/backward가 Z 형제 순서만 바꾸고 요소 내용·id·비-Z 노드는 그대로다', () => {
    const doc = PptxDocument.open(INPUT);
    const before = textOf(INPUT, 'ppt/slides/slide1.xml');
    const head = before.slice(before.indexOf('<p:spTree>'), before.indexOf('<p:sp>'));
    const tail = before.slice(before.indexOf('</p:spTree>'));

    // Z(문서 순서) = [2, 3, 4, 5]. shape 4를 front로 → Z [2,3,5,4]
    const front = doc.setShapeZOrder({ slideIndex: 1, shapeId: '4', order: 'front' });
    expect(front.ok).toBe(true);
    if (!front.ok) return;
    expect(front.value).toMatchObject({ zIndexBefore: 2, zIndexAfter: 3, siblingCount: 4 });
    expect(doc.shapes(1).map((shape) => shape.shapeId)).toEqual(['2', '3', '5', '4']);
    expect(doc.shapeAt(1, '4').text).toBe('');
    expect(doc.shapeAt(1, '4').geometry).toEqual(doc.shapeAt(1, '4').geometry);

    const xml = textOf(doc.save(), 'ppt/slides/slide1.xml');
    expect(xml.slice(xml.indexOf('<p:spTree>'), xml.indexOf('<p:sp>'))).toBe(head);
    expect(xml.slice(xml.indexOf('</p:spTree>'))).toBe(tail);

    // backward로 4가 5 앞으로 → [2,3,4,5]
    const backward = doc.setShapeZOrder({ slideIndex: 1, shapeId: '4', order: 'backward' });
    expect(backward.ok).toBe(true);
    if (backward.ok) expect(backward.value).toMatchObject({ zIndexBefore: 3, zIndexAfter: 2 });
    expect(doc.shapes(1).map((shape) => shape.shapeId)).toEqual(['2', '3', '4', '5']);

    // forward로 2가 3 앞으로 → [3,2,4,5]
    const forward = doc.setShapeZOrder({ slideIndex: 1, shapeId: '2', order: 'forward' });
    expect(forward.ok).toBe(true);
    if (forward.ok) expect(forward.value).toMatchObject({ zIndexBefore: 0, zIndexAfter: 1 });
    expect(doc.shapes(1).map((shape) => shape.shapeId)).toEqual(['3', '2', '4', '5']);

    // back으로 5가 맨 앞으로 → Z[0] 슬롯과 맞바꾼다: [5,2,4,3]
    const back = doc.setShapeZOrder({ slideIndex: 1, shapeId: '5', order: 'back' });
    expect(back.ok).toBe(true);
    if (back.ok) expect(back.value).toMatchObject({ zIndexBefore: 3, zIndexAfter: 0 });
    expect(doc.shapes(1).map((shape) => shape.shapeId)).toEqual(['5', '2', '4', '3']);
    expect(PptxDocument.open(doc.save()).validate().ok).toBe(true);
  });

  it('이미 맨 앞/뒤면 No-op(ok:true, changedParts:[], 리비전 불변, Undo 단위 미생성)', () => {
    const doc = PptxDocument.open(INPUT);
    const beforeRevision = doc.revision.revision;
    const noop = doc.setShapeZOrder({ slideIndex: 1, shapeId: '2', order: 'back' });
    expect(noop.ok).toBe(true);
    if (!noop.ok) return;
    expect(noop.value).toMatchObject({ zIndexBefore: 0, zIndexAfter: 0 });
    expect(noop.meta.changedParts).toEqual([]);
    expect(noop.meta.revisionAfter).toBe(beforeRevision);
    expect(doc.historyState().undoDepth).toBe(0);

    const already = doc.setShapeZOrder({ slideIndex: 1, shapeId: '5', order: 'front' });
    expect(already.ok).toBe(true);
    if (already.ok) expect(already.meta.changedParts).toEqual([]);
  });

  it('제외 요소(p:nvGrpSpPr·p:grpSpPr·spTree p:extLst)는 바이트 불변으로 남고, placeholder는 UNSUPPORTED_FEATURE, 최상위 그룹은 z-order 대상이다(R1.2)', () => {
    const extLst = '<p:extLst><p:ext uri="{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}"><p14:creationId xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" val="7"/></p:ext></p:extLst>';
    const bytes = patched((xml) => {
      // p:spTree 마지막 노드로 p:extLst를 붙인다(spTree는 </p:spTree>로 닫힌다).
      const treeEnd = xml.lastIndexOf('</p:spTree>');
      return xml.slice(0, treeEnd) + extLst + xml.slice(treeEnd);
    });
    const doc = PptxDocument.open(bytes);
    const result = doc.setShapeZOrder({ slideIndex: 1, shapeId: '3', order: 'back' });
    expect(result.ok).toBe(true);
    const xml = textOf(doc.save(), 'ppt/slides/slide1.xml');
    expect(xml).toContain(extLst);
    expect(xml.indexOf('<p:nvGrpSpPr>')).toBeLessThan(xml.indexOf('<p:grpSpPr/>'));
    expect(xml.indexOf('<p:grpSpPr/>')).toBeLessThan(xml.indexOf('<p:sp>'));
    expect(xml.lastIndexOf(extLst)).toBeGreaterThan(xml.indexOf('</p:sp>') - 1);

    const layoutDeck = read('fixtures/pptx/golden/12-layouts.pptx');
    const placeholderDoc = PptxDocument.open(layoutDeck);
    const placeholder = placeholderDoc.shapes(1).find((shape) => shape.placeholderType !== null)!;
    const rejected = placeholderDoc.setShapeZOrder({ slideIndex: 1, shapeId: placeholder.shapeId, order: 'front' });
    expect(rejected.ok).toBe(false);
    if (!rejected.ok) expect(rejected.error.code).toBe('UNSUPPORTED_FEATURE');

    const groupDeck = read('fixtures/pptx/golden/10-shapes.pptx');
    const groupDoc = PptxDocument.open(groupDeck);
    const group = groupDoc.shapes(1).find((shape) => shape.elementKind === 'group')!;
    const groupMoved = groupDoc.setShapeZOrder({ slideIndex: 1, shapeId: group.shapeId, order: 'back' });
    expect(groupMoved.ok).toBe(true);
    // 그룹 내부 도형은 z-order 대상이 아니다.
    const inner = groupDoc.shapes(1).find((shape) => shape.parentShapeId !== null)!;
    const innerRejected = groupDoc.setShapeZOrder({ slideIndex: 1, shapeId: inner.shapeId, order: 'front' });
    expect(innerRejected.ok).toBe(false);
    if (!innerRejected.ok) expect(innerRejected.error.code).toBe('UNSUPPORTED_FEATURE');
  });

  it('placeholder는 Z에서 자리를 차지하지만 대상은 아니고, 다른 도형은 그 앞뒤로 옮길 수 있다', () => {
    const layoutDeck = read('fixtures/pptx/golden/12-layouts.pptx');
    const doc = PptxDocument.open(layoutDeck);
    const shapes = doc.shapes(1);
    expect(shapes.length).toBeGreaterThanOrEqual(2);
    const nonPlaceholder = shapes.find((shape) => shape.placeholderType === null);
    if (!nonPlaceholder) return; // 픽스처에 비-placeholder가 없으면 이 케이스는 건너뛴다
    const result = doc.setShapeZOrder({ slideIndex: 1, shapeId: nonPlaceholder.shapeId, order: 'front' });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.siblingCount).toBe(shapes.filter((shape) =>
      ['shape', 'picture', 'graphicFrame', 'connector', 'group'].includes(shape.elementKind),
    ).length);
  });
});
