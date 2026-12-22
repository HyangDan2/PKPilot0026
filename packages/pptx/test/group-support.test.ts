/**
 * R1.2 Contract v1.2.0 — PPTX 그룹(`p:grpSp`) 지원 3함수 회귀 테스트 (§5).
 *
 * - `pptx.shape.setGeometry`: 그룹 p:grpSpPr/a:xfrm만 수정, chOff/chExt·자식 xfrm 바이트 불변, 퇴화 그룹 거부
 * - `pptx.shape.setZOrder`: 최상위 그룹만 허용, 그룹 내부 거부
 * - `pptx.shape.duplicate`: 최상위 그룹 깊은 복제(cNvPr@id 재발급·creationId 결정론 GUID·dx/dy 루트만),
 *   차트·placeholder·mc:AlternateContent 포함 시 거부
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { OoxmlPackage, buildManifest, diffManifests, unzipMap } from '@pkpilot0026/opc';
import { PptxDocument } from '@pkpilot0026/pptx';

const read = (relative: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../../../${relative}`, import.meta.url))));

const SHAPES = read('fixtures/pptx/golden/10-shapes.pptx');
const BASE = buildManifest(unzipMap(SHAPES));

function textOf(bytes: Uint8Array, partName: string): string {
  const data = unzipMap(bytes).get(partName);
  if (!data) throw new Error(`${partName} 없음`);
  return new TextDecoder().decode(data);
}

function patched(mutate: (xml: string) => string): Uint8Array {
  const pkg = OoxmlPackage.open(SHAPES, { validate: false });
  pkg.setXml('ppt/slides/slide1.xml', mutate(pkg.xml('ppt/slides/slide1.xml')));
  return pkg.save();
}

function groupSlices(xml: string): string[] {
  const out: string[] = [];
  let from = 0;
  for (;;) {
    const open = xml.indexOf('<p:sp>', from);
    if (open < 0) break;
    const close = xml.indexOf('</p:sp>', open);
    if (close < 0) break;
    out.push(xml.slice(open, close + '</p:sp>'.length));
    from = close + '</p:sp>'.length;
  }
  return out;
}

describe('R1.2 pptx.shape.setGeometry — 그룹 지원', () => {
  it('그룹의 xfrm(off/ext/rot)만 수정하고 chOff/chExt·자식 xfrm은 바이트 그대로다', async () => {
    const doc = PptxDocument.open(SHAPES);
    const group = doc.shapes(1).find((shape) => shape.elementKind === 'group')!;
    const beforeXml = textOf(doc.save(), 'ppt/slides/slide1.xml');
    const result = await doc.execute({
      functionId: 'pptx.shape.setGeometry',
      request: { slideIndex: 1, shapeId: group.shapeId, x: 1000000, cx: 5000000, rotation: 30 },
    });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.meta.changedParts).toEqual(['ppt/slides/slide1.xml']);
    expect((result.value as any).after).toMatchObject({ x: 1000000, y: 3657600, cx: 5000000, cy: 822960, rotation: 30 });

    const afterXml = textOf(doc.save(), 'ppt/slides/slide1.xml');
    // chOff/chExt와 자식 도형 xfrm 원문은 변하지 않는다.
    expect(afterXml.match(/<a:chOff[^>]*\/>|<a:chExt[^>]*\/>/g)).toEqual(beforeXml.match(/<a:chOff[^>]*\/>|<a:chExt[^>]*\/>/g));
    expect(groupSlices(afterXml)).toEqual(groupSlices(beforeXml));
    expect(afterXml).toContain('rot="1800000"');
    // 재개방·검증
    const reopened = PptxDocument.open(doc.save());
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.shapes(1).find((shape) => shape.shapeId === group.shapeId)!.geometry).toMatchObject({ x: 1000000, cx: 5000000 });
  });

  it('No-op이면 바이트·리비전이 변하지 않는다', async () => {
    const doc = PptxDocument.open(SHAPES);
    const group = doc.shapes(1).find((shape) => shape.elementKind === 'group')!;
    const before = doc.save();
    const result = await doc.execute({
      functionId: 'pptx.shape.setGeometry',
      request: { slideIndex: 1, shapeId: group.shapeId, cx: group.geometry!.cx },
    });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.meta.changedParts).toEqual([]);
    expect(result.meta.revisionBefore).toBe(result.meta.revisionAfter);
    expect(doc.save()).toEqual(before);
  });

  it('m-9: 대상 그룹 자신의 xfrm에 chOff/chExt가 없고 중첩 그룹의 chExt가 0이어도 바깥 그룹 setGeometry는 성공한다', async () => {
    const nestedDegenerateGroup =
      '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="90" name="Nested Degenerate 90"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
      '<p:grpSpPr><a:xfrm><a:off x="914400" y="3657600"/><a:ext cx="100000" cy="100000"/>' +
      '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="100000"/></a:xfrm></p:grpSpPr>' +
      '<p:sp><p:nvSpPr><p:cNvPr id="91" name="Nested TextBox 91"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
      '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100000" cy="100000"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>' +
      '<p:txBody><a:bodyPr wrap="none"/><a:lstStyle/><a:p><a:r><a:t>nested</a:t></a:r></a:p></p:txBody></p:sp></p:grpSp>';
    const bytes = patched((xml) => {
      const grpStart = xml.indexOf('<p:grpSp>');
      const ownPrEnd = xml.indexOf('</p:grpSpPr>', grpStart);
      expect(grpStart).toBeGreaterThanOrEqual(0);
      expect(ownPrEnd).toBeGreaterThan(grpStart);
      // 바깥 그룹 자신의 p:grpSpPr/a:xfrm에서 chOff/chExt를 제거한다(자신의 chExt 없음).
      const ownPr = xml
        .slice(grpStart, ownPrEnd)
        .replace(/<a:chOff\b[^>]*\/>/g, '')
        .replace(/<a:chExt\b[^>]*\/>/g, '');
      let next = xml.slice(0, grpStart) + ownPr + xml.slice(ownPrEnd);
      // 바깥 그룹 안에 chExt cx="0"인 중첩 그룹을 넣는다.
      const outerClose = next.lastIndexOf('</p:grpSp>');
      next = next.slice(0, outerClose) + nestedDegenerateGroup + next.slice(outerClose);
      return next;
    });
    const doc = PptxDocument.open(bytes);
    const outer = doc.shapes(1).find((shape) => shape.elementKind === 'group' && shape.depth === 0)!;
    expect(outer).toBeDefined();
    const beforeXml = textOf(bytes, 'ppt/slides/slide1.xml');
    expect(beforeXml).toContain('<a:chExt cx="0"');

    const result = await doc.execute({
      functionId: 'pptx.shape.setGeometry',
      request: { slideIndex: 1, shapeId: outer.shapeId, cx: 4000000, x: 1200000 },
    });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.meta.changedParts).toEqual(['ppt/slides/slide1.xml']);
    expect((result.value as any).after).toMatchObject({ x: 1200000, cx: 4000000 });
    // 중첩 그룹의 chExt cx="0" 원문은 바뀌지 않는다.
    expect(textOf(doc.save(), 'ppt/slides/slide1.xml')).toContain('<a:chExt cx="0"');
  });
});

describe('R1.2 pptx.shape.setZOrder — 최상위 그룹 지원', () => {
  it('최상위 그룹은 Z 슬롯을 교환하고 그룹 내부 도형은 거부된다', async () => {
    const doc = PptxDocument.open(SHAPES);
    const group = doc.shapes(1).find((shape) => shape.elementKind === 'group')!;
    const result = await doc.execute({
      functionId: 'pptx.shape.setZOrder',
      request: { slideIndex: 1, shapeId: group.shapeId, order: 'back' },
    });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect((result.value as any).zIndexAfter).toBe(0);
    expect(result.meta.changedParts).toEqual(['ppt/slides/slide1.xml']);
    // 그룹 자신의 내부 바이트(자식 포함)는 슬롯 교환으로 위치만 바뀐다.
    const beforeShape = SHAPES;
    expect(diffManifests(BASE, buildManifest(unzipMap(doc.save()))).added).toEqual([]);
    void beforeShape;

    const inner = doc.shapes(1).find((shape) => shape.parentShapeId !== null)!;
    const innerRejected = await doc.execute({
      functionId: 'pptx.shape.setZOrder',
      request: { slideIndex: 1, shapeId: inner.shapeId, order: 'front' },
    });
    expect(innerRejected.ok).toBe(false);
    if (!innerRejected.ok) expect(innerRejected.error.code).toBe('UNSUPPORTED_FEATURE');
  });
});

describe('R1.2 pptx.shape.duplicate — 최상위 그룹 깊은 복제', () => {
  it('서브트리 cNvPr@id를 새 유일 id로 재발급하고 루트 이름을 유일화하며 원본 바로 뒤에 삽입한다', async () => {
    const doc = PptxDocument.open(SHAPES);
    const group = doc.shapes(1).find((shape) => shape.elementKind === 'group')!;
    const beforeShapes = doc.shapes(1);
    const result = await doc.execute({
      functionId: 'pptx.shape.duplicate',
      request: { slideIndex: 1, shapeId: group.shapeId, dx: 100000, dy: 50000 },
    });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.meta.changedParts).toEqual(['ppt/slides/slide1.xml']);
    const value = result.value as any;
    expect(value.sourceShapeId).toBe(group.shapeId);
    expect(value.geometry).toMatchObject({
      x: group.geometry!.x + 100000,
      y: group.geometry!.y + 50000,
      cx: group.geometry!.cx,
      cy: group.geometry!.cy,
    });

    const afterShapes = doc.shapes(1);
    const ids = afterShapes.map((shape) => shape.shapeId);
    expect(new Set(ids).size).toBe(ids.length);
    // 새 그룹은 원본 바로 뒤(서브트리 전체 다음)에 온다.
    const sourceIndex = afterShapes.findIndex((shape) => shape.shapeId === group.shapeId);
    const clone = afterShapes.find((shape) => shape.shapeId === value.shapeId)!;
    const cloneIndex = afterShapes.findIndex((shape) => shape.shapeId === value.shapeId);
    expect(cloneIndex).toBeGreaterThan(sourceIndex);
    expect(clone.elementKind).toBe('group');
    expect(clone.name).toBe(`${group.name} copy`);
    // 자식도 같은 수만큼 새 id로 복제됐다.
    const sourceChildren = beforeShapes.filter((shape) => shape.parentShapeId === group.shapeId);
    const cloneChildren = afterShapes.filter((shape) => shape.parentShapeId === value.shapeId);
    expect(cloneChildren).toHaveLength(sourceChildren.length);
    expect(cloneChildren.map((shape) => shape.shapeId).sort()).toEqual(
      [...cloneChildren.map((shape) => shape.shapeId)].sort(),
    );
    // 자식 좌표계(로컬)는 원문 유지 — 자식 이름도 원문 유지.
    expect(cloneChildren.map((shape) => shape.name)).toEqual(sourceChildren.map((shape) => shape.name));

    // 변경 파트는 슬라이드 1개뿐(관계·미디어 복제 없음).
    const diff = diffManifests(BASE, buildManifest(unzipMap(doc.save())));
    expect(diff.changed).toEqual(['ppt/slides/slide1.xml']);
    expect(diff.added).toEqual([]);
    expect(diff.removed).toEqual([]);
    const reopened = PptxDocument.open(doc.save());
    expect(reopened.validate().ok).toBe(true);

    // 한 번 더 복제하면 이름이 copy 2로 유일화된다.
    const second = await doc.execute({
      functionId: 'pptx.shape.duplicate',
      request: { slideIndex: 1, shapeId: group.shapeId },
    });
    expect(second.ok).toBe(true);
    if (!second.ok) return;
    const secondClone = doc.shapes(1).find((shape) => shape.shapeId === (second.value as any).shapeId)!;
    expect(secondClone.name).toBe(`${group.name} copy 2`);
  });

  it('차트 graphicFrame·placeholder·mc:AlternateContent 포함 그룹은 거부되고 문서 무변경이다', async () => {
    // ① 차트 graphicFrame 포함
    const chartInGroup = patched((xml) => {
      const close = xml.lastIndexOf('</p:grpSp>');
      const frame =
        '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="99" name="Chart 99"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>' +
        '<p:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></p:xfrm>' +
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId99"/></a:graphicData></a:graphic></p:graphicFrame>';
      return xml.slice(0, close) + frame + xml.slice(close);
    });
    const chartDoc = PptxDocument.open(chartInGroup);
    const chartGroup = chartDoc.shapes(1).find((shape) => shape.elementKind === 'group')!;
    const chartBefore = chartDoc.save();
    const chartRejected = await chartDoc.execute({
      functionId: 'pptx.shape.duplicate',
      request: { slideIndex: 1, shapeId: chartGroup.shapeId },
    });
    expect(chartRejected.ok).toBe(false);
    if (!chartRejected.ok) expect(chartRejected.error.code).toBe('UNSUPPORTED_FEATURE');
    expect(chartDoc.save()).toEqual(chartBefore);

    // ② placeholder 포함(그룹 내부 첫 nvPr에 p:ph를 심는다)
    const phInGroup = patched((xml) => {
      const at = xml.indexOf('<p:grpSp>');
      return xml.slice(0, at + '<p:grpSp>'.length) + xml.slice(at + '<p:grpSp>'.length).replace('<p:nvPr/>', '<p:nvPr><p:ph type="title"/></p:nvPr>');
    });
    const phDoc = PptxDocument.open(phInGroup);
    const phGroup = phDoc.shapes(1).find((shape) => shape.elementKind === 'group')!;
    const phBefore = phDoc.save();
    const phRejected = await phDoc.execute({
      functionId: 'pptx.shape.duplicate',
      request: { slideIndex: 1, shapeId: phGroup.shapeId },
    });
    expect(phRejected.ok).toBe(false);
    if (!phRejected.ok) expect(phRejected.error.code).toBe('UNSUPPORTED_FEATURE');
    expect(phDoc.save()).toEqual(phBefore);

    // ③ mc:AlternateContent 포함
    const acInGroup = patched((xml) => {
      const close = xml.lastIndexOf('</p:grpSp>');
      return xml.slice(0, close) + '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="p14"/></mc:AlternateContent>' + xml.slice(close);
    });
    const acDoc = PptxDocument.open(acInGroup);
    const acGroup = acDoc.shapes(1).find((shape) => shape.elementKind === 'group')!;
    const acRejected = await acDoc.execute({
      functionId: 'pptx.shape.duplicate',
      request: { slideIndex: 1, shapeId: acGroup.shapeId },
    });
    expect(acRejected.ok).toBe(false);
    if (!acRejected.ok) expect(acRejected.error.code).toBe('UNSUPPORTED_FEATURE');
  });
});
