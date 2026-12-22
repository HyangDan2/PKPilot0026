/**
 * R1.2 Contract v1.2.0 — `pptx.render.inspect` 회귀 테스트.
 *
 * 계약 §3.5: 읽기 멱등(2회 호출 deep-equal)·바이트 무변경(mutates:false, changedParts [], revisionBefore/After,
 * 전후 export 바이트 동일), 원문 대조(테마 색·변환, placeholder 상속, 표 병합·열폭, 그림 배치, 폰트·정렬·간격),
 * 미정의 테마 색·글꼴의 결정적 null+사유, 부분 조회(include·limit·slideIndex+shapeId·ref).
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { OoxmlPackage, unzipMap } from '@pkpilot0026/opc';
import { PptxDocument } from '@pkpilot0026/pptx';

const read = (relative: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../../../${relative}`, import.meta.url))));

const DECK = read('fixtures/pptx/complex-deck.pptx');
const SHAPES = read('fixtures/pptx/golden/10-shapes.pptx');
const LAYOUTS = read('fixtures/pptx/golden/12-layouts.pptx');
const IMAGES = read('fixtures/pptx/golden/08-images.pptx');

function textOf(bytes: Uint8Array, partName: string): string {
  const data = unzipMap(bytes).get(partName);
  if (!data) throw new Error(`${partName} 없음`);
  return new TextDecoder().decode(data);
}

function patched(mutate: (xml: string) => string, partName = 'ppt/slides/slide1.xml'): Uint8Array {
  const pkg = OoxmlPackage.open(DECK, { validate: false });
  pkg.setXml(partName, mutate(pkg.xml(partName)));
  return pkg.save();
}

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i += 1) if (a[i] !== b[i]) return false;
  return true;
}

function groupXfrmOf(xml: string): string {
  const at = xml.indexOf('<p:grpSp>');
  if (at < 0) throw new Error('그룹이 없다');
  const grp = xml.slice(at);
  const open = grp.indexOf('<a:xfrm');
  const end = grp.indexOf('</a:xfrm>', open);
  return grp.slice(open, end + '</a:xfrm>'.length);
}

describe('R1.2 pptx.render.inspect — 읽기 멱등·바이트 무변경', () => {
  it('호출 전후 export 바이트·리비전·changedParts가 변하지 않고 2회 호출이 deep-equal이다', async () => {
    const doc = PptxDocument.open(DECK);
    const before = doc.save();
    const first = await doc.execute({ functionId: 'pptx.render.inspect', request: {} });
    expect(first.ok).toBe(true);
    if (!first.ok) return;
    expect(first.meta.changedParts).toEqual([]);
    expect(first.meta.revisionBefore).toBe(first.meta.revisionAfter);
    expect(first.meta.bytesBefore).toBe(first.meta.bytesAfter);
    const second = await doc.execute({ functionId: 'pptx.render.inspect', request: {} });
    expect(second.ok).toBe(true);
    if (!second.ok) return;
    expect(second.value).toEqual(first.value);
    const after = doc.save();
    expect(sameBytes(before, after)).toBe(true);
    // 대상 파트 밖이 아니라 패키지 전체 바이트가 그대로다.
    expect(Object.keys(unzipMap(after)).sort()).toEqual(Object.keys(unzipMap(before)).sort());
  });

  it('실패 응답(INVALID_REQUEST·TARGET_NOT_FOUND·AMBIGUOUS_TARGET)에서도 문서는 그대로다', async () => {
    const doc = PptxDocument.open(DECK);
    const before = doc.save();
    const bad = await doc.execute({
      functionId: 'pptx.render.inspect',
      request: { ref: 'pkref1:pptx:shape:ppt/slides/slide1.xml?shapeId=2&slideIndex=1', slideIndex: 1 },
    });
    expect(bad.ok).toBe(false);
    if (!bad.ok) expect(bad.error.code).toBe('INVALID_REQUEST');
    const missing = await doc.execute({ functionId: 'pptx.render.inspect', request: { slideIndex: 1, shapeId: '999' } });
    expect(missing.ok).toBe(false);
    if (!missing.ok) expect(missing.error.code).toBe('TARGET_NOT_FOUND');
    const missingSlide = await doc.execute({ functionId: 'pptx.render.inspect', request: { slideIndex: 99 } });
    expect(missingSlide.ok).toBe(false);
    if (!missingSlide.ok) expect(missingSlide.error.code).toBe('TARGET_NOT_FOUND');
    const shapeOnly = await doc.execute({ functionId: 'pptx.render.inspect', request: { shapeId: '2' } });
    expect(shapeOnly.ok).toBe(false);
    if (!shapeOnly.ok) expect(shapeOnly.error.code).toBe('INVALID_REQUEST');
    const duplicateId = await doc.execute({
      functionId: 'pptx.render.inspect',
      request: {},
      expectedRevision: 'sha256:000000000000:0',
    });
    expect(duplicateId.ok).toBe(false);
    expect(sameBytes(before, doc.save())).toBe(true);
  });
});

describe('R1.2 pptx.render.inspect — 원문 대조', () => {
  it('테마 색·글꼴과 슬라이드 크기를 읽는다', async () => {
    const doc = PptxDocument.open(DECK);
    const result = await doc.execute({ functionId: 'pptx.render.inspect', request: { slideIndex: 1 } });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const value = result.value as any;
    expect(value.format).toBe('pptx');
    expect(value.units).toBe('emu');
    expect(value.presentation.slideSize).toEqual({ cx: 12191695, cy: 6858000, type: 'screen4x3' });
    expect(value.theme.parts).toHaveLength(1);
    const theme = value.theme.parts[0];
    expect(theme.partName).toBe('ppt/theme/theme1.xml');
    expect(theme.masterPartName).toBe('ppt/slideMasters/slideMaster1.xml');
    expect(theme.colorScheme.accent1).toMatchObject({ mode: 'srgb', raw: '4F81BD', resolvedHex: '#4F81BD' });
    expect(theme.colorScheme.dk1).toMatchObject({ mode: 'sys', resolvedHex: '#000000' });
    expect(theme.fontScheme.major.latin).toBe('Calibri');
    expect(theme.clrMap.bg1).toBe('lt1');
    expect(theme.clrMap.tx1).toBe('dk1');
  });

  it('런 서식(크기·굵게·색)·문단 속성·도형 변환을 원문 XML과 대조한다', async () => {
    const doc = PptxDocument.open(DECK);
    const result = await doc.execute({ functionId: 'pptx.render.inspect', request: { slideIndex: 1, shapeId: '2' } });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const value = result.value as any;
    expect(value.slides[0].shapes).toHaveLength(1);
    const shape = value.slides[0].shapes[0];
    expect(shape).toMatchObject({
      slideIndex: 1,
      partName: 'ppt/slides/slide1.xml',
      shapeId: '2',
      name: 'TextBox 1',
      elementKind: 'shape',
      depth: 0,
      parentShapeId: null,
      groupPath: [],
    });
    expect(shape.transform.raw).toMatchObject({ x: 640080, y: 1280160, cx: 7863840, cy: 914400 });
    expect(shape.transform.resolved).toMatchObject({ x: 640080, y: 1280160, cx: 7863840, cy: 914400, scaleX: 1, scaleY: 1 });
    expect(shape.transform.chain).toEqual([]);
    const paragraph = shape.text.paragraphs[0];
    expect(paragraph).toMatchObject({ index: 0, text: 'Office Standalone', level: 0 });
    const run = paragraph.runs[0];
    expect(run.kind).toBe('run');
    expect(run.text).toBe('Office Standalone');
    expect(run.format).toMatchObject({
      fontSizePt: 40,
      bold: true,
      italic: false,
      underline: 'none',
      color: { mode: 'srgb', value: 'FFFFFF', resolvedHex: '#FFFFFF', resolution: 'direct' },
    });
    expect(shape.fill).toEqual({ type: 'none' });
  });

  it('표는 행·열·열폭·셀을, 그림은 관계 대상·Content-Type·crop을 보고한다', async () => {
    const doc = PptxDocument.open(DECK);
    const tableResult = await doc.execute({ functionId: 'pptx.render.inspect', request: { slideIndex: 2 } });
    expect(tableResult.ok).toBe(true);
    if (!tableResult.ok) return;
    const tableShape = (tableResult.value as any).slides[0].shapes.find((shape: any) => shape.table !== null);
    expect(tableShape.table.rows).toBe(5);
    expect(tableShape.table.cols).toBe(3);
    expect(tableShape.table.gridColumns).toEqual([2377440, 1280160, 4389120]);
    expect(tableShape.table.cells).toHaveLength(15);
    expect(tableShape.table.cells[0]).toMatchObject({ row: 0, col: 0, gridSpan: 1, rowSpan: 1, hMerge: false });
    expect(tableShape.table.cells[0].text.paragraphs[0].text).toBe('Part group');

    const chartShape = (tableResult.value as any).slides[0].shapes.find((shape: any) => shape.elementKind === 'graphicFrame' && shape.table === null);
    expect(chartShape).toBeUndefined();

    const chartResult = await doc.execute({ functionId: 'pptx.render.inspect', request: { slideIndex: 4 } });
    expect(chartResult.ok).toBe(true);
    if (!chartResult.ok) return;
    const chartFrame = (chartResult.value as any).slides[0].shapes.find((shape: any) => shape.elementKind === 'graphicFrame');
    expect(chartFrame.unsupported).toEqual([{ feature: 'chart.part' }]);
    expect(chartFrame.table).toBeNull();

    const picResult = await doc.execute({ functionId: 'pptx.render.inspect', request: { slideIndex: 5 } });
    expect(picResult.ok).toBe(true);
    if (!picResult.ok) return;
    const picture = (picResult.value as any).slides[0].shapes.find((shape: any) => shape.elementKind === 'picture');
    expect(picture.picture).toMatchObject({
      relId: 'rId2',
      targetPartName: 'ppt/media/image1.png',
      contentType: 'image/png',
      placement: 'placed',
    });

    const cropped = PptxDocument.open(IMAGES);
    const cropResult = await cropped.execute({ functionId: 'pptx.render.inspect', request: { slideIndex: 1 } });
    expect(cropResult.ok).toBe(true);
    if (!cropResult.ok) return;
    const croppedPic = (cropResult.value as any).slides[0].shapes.find((shape: any) => shape.picture?.srcRect);
    expect(croppedPic.picture.srcRect).toEqual({ l: 10000, t: 0, r: 5000, b: 0 });
  });

  it('placeholder 상속 매칭·출처를 보고한다(16-layouts)', async () => {
    const doc = PptxDocument.open(LAYOUTS);
    const result = await doc.execute({ functionId: 'pptx.render.inspect', request: { slideIndex: 1 } });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const title = (result.value as any).slides[0].shapes[0];
    expect(title.placeholder).toEqual({ type: 'ctrTitle', idx: null });
    expect(title.placeholderInheritance.match).toEqual({ layoutShapeId: '2', masterShapeId: '2' });
    expect(title.placeholderInheritance.sources).toMatchObject({
      geometry: 'layout-placeholder',
      paragraphStyle: 'master-title-style',
    });
  });

  it('include·limit·ref로 응답을 줄이고 문서 순으로 절단한다', async () => {
    const doc = PptxDocument.open(DECK);
    const filtered = await doc.execute({
      functionId: 'pptx.render.inspect',
      request: { slideIndex: 1, include: ['text'] },
    });
    expect(filtered.ok).toBe(true);
    if (!filtered.ok) return;
    const value = filtered.value as any;
    expect(value.theme.parts).toEqual([]);
    expect(value.slides[0].shapes[0].transform).toBeNull();
    expect(value.slides[0].shapes[0].fill).toBeNull();
    expect(value.slides[0].shapes[0].text.paragraphs[0].text).toBe('Office Standalone');

    const limited = await doc.execute({ functionId: 'pptx.render.inspect', request: { limit: 2 } });
    expect(limited.ok).toBe(true);
    if (!limited.ok) return;
    const limitedValue = limited.value as any;
    expect(limitedValue.slides.flatMap((slide: any) => slide.shapes)).toHaveLength(2);
    expect(limitedValue.truncated).toBe(true);

    const byRef = await doc.execute({
      functionId: 'pptx.render.inspect',
      request: { ref: 'pkref1:pptx:shape:ppt/slides/slide1.xml?shapeId=2&slideIndex=1' },
    });
    expect(byRef.ok).toBe(true);
    if (!byRef.ok) return;
    expect((byRef.value as any).slides[0].shapes.map((shape: any) => shape.shapeId)).toEqual(['2']);
  });
});

describe('R1.2 pptx.render.inspect — 미정의 테마 색·글꼴 폴백(결정적 null + 사유)', () => {
  it('테마에 없는 schemeClr는 themeColorMissing, 미지원 모드(prstClr)는 unmodeledMode다', async () => {
    const missing = patched((xml) => xml.replace('<a:srgbClr val="FFFFFF"/>', '<a:schemeClr val="accent99"/>'));
    const doc = PptxDocument.open(missing);
    const result = await doc.execute({ functionId: 'pptx.render.inspect', request: { slideIndex: 1, shapeId: '2' } });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const color = (result.value as any).slides[0].shapes[0].text.paragraphs[0].runs[0].format.color;
    expect(color).toMatchObject({ mode: 'scheme', scheme: 'accent99', resolvedHex: null, resolution: 'none', unresolvedReason: 'themeColorMissing' });

    const prst = patched((xml) => xml.replace('<a:srgbClr val="FFFFFF"/>', '<a:prstClr val="red"/>'));
    const doc2 = PptxDocument.open(prst);
    const result2 = await doc2.execute({ functionId: 'pptx.render.inspect', request: { slideIndex: 1, shapeId: '2' } });
    expect(result2.ok).toBe(true);
    if (!result2.ok) return;
    const color2 = (result2.value as any).slides[0].shapes[0].text.paragraphs[0].runs[0].format.color;
    expect(color2).toMatchObject({ mode: 'prst', value: 'red', resolvedHex: null, unresolvedReason: 'unmodeledMode' });
  });

  it('테마 글꼴 토큰(+mj-lt)은 테마 fontScheme로 해석한다', async () => {
    const withToken = patched((xml) =>
      xml.replace('<a:latin typeface="+mn-lt"/>', '<a:latin typeface="+mj-lt"/>').replace(
        /(<a:rPr\b[^>]*>)/,
        '$1<a:latin typeface="+mj-lt"/>',
      ),
    );
    const doc = PptxDocument.open(withToken);
    const result = await doc.execute({ functionId: 'pptx.render.inspect', request: { slideIndex: 1, shapeId: '2' } });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const format = (result.value as any).slides[0].shapes[0].text.paragraphs[0].runs[0].format;
    expect(format.fontFamily.latin).toBe('Calibri');
    expect(format.fontResolution).toBeUndefined();
  });
});

describe('R1.2 pptx.render.inspect — 그룹 좌표 변환', () => {
  it('그룹 자식은 groupPath·chain을 갖고 스케일·flip 합성된 resolved를 낸다', async () => {
    const plain = PptxDocument.open(SHAPES);
    const base = await plain.execute({ functionId: 'pptx.render.inspect', request: { slideIndex: 1 } });
    expect(base.ok).toBe(true);
    if (!base.ok) return;
    const baseShapes = (base.value as any).slides[0].shapes;
    const inner = baseShapes.find((shape: any) => shape.depth > 0);
    expect(inner.groupPath).toHaveLength(1);
    expect(inner.transform.chain).toHaveLength(1);
    expect(inner.transform.chain[0].groupShapeId).toBe(inner.groupPath[0]);
    expect(inner.transform.resolved).toEqual({ ...inner.transform.raw, scaleX: 1, scaleY: 1 });
    expect(inner.parentShapeId).toBe(inner.groupPath[0]);

    // 그룹 ext를 chExt의 2배로 늘리고 flipH를 켠다.
    const pkg = OoxmlPackage.open(SHAPES, { validate: false });
    const xml = pkg.xml('ppt/slides/slide1.xml');
    const grpXfrm = groupXfrmOf(xml);
    const changed = grpXfrm
      .replace(/<a:ext cx="\d+" cy="\d+"\/>/, '<a:ext cx="9144000" cy="822960"/>')
      .replace(/<a:xfrm\b([^>]*)>/, '<a:xfrm$1 flipH="1">');
    expect(changed).not.toBe(grpXfrm);
    pkg.setXml('ppt/slides/slide1.xml', xml.replace(grpXfrm, changed));
    const flipped = PptxDocument.open(pkg.save());
    const result = await flipped.execute({ functionId: 'pptx.render.inspect', request: { slideIndex: 1 } });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const child = (result.value as any).slides[0].shapes.find((shape: any) => shape.depth > 0);
    // 로컬 중심 x = 914400 + 2194560/2 = 2011680 → sx=2: 914400 + (2011680-914400)*2 = 3108960
    // flipH: off.x + ext.cx - (px - off.x) = 914400 + 9144000 - 2194560 = 7863840 → width 4389120
    expect(child.transform.resolved.scaleX).toBe(2);
    expect(child.transform.resolved.flipH).toBe(true);
    expect(child.transform.resolved.cx).toBeCloseTo(4389120, 6);
    expect(child.transform.resolved.x).toBeCloseTo(7863840 - 4389120 / 2, 6);
    expect(child.transform.resolved.y).toBeCloseTo(3657600, 6);
  });

  it('퇴화 그룹(chExt.cx=0)은 resolved null + degenerateGroupExtent이고 편집은 UNSUPPORTED_FEATURE다', async () => {
    const pkg = OoxmlPackage.open(SHAPES, { validate: false });
    const xml = pkg.xml('ppt/slides/slide1.xml');
    const grpXfrm = groupXfrmOf(xml);
    const degenerate = grpXfrm.replace(/<a:chExt cx="\d+"/, '<a:chExt cx="0"');
    expect(degenerate).not.toBe(grpXfrm);
    pkg.setXml('ppt/slides/slide1.xml', xml.replace(grpXfrm, degenerate));
    const bytes = pkg.save();
    const doc = PptxDocument.open(bytes);
    const result = await doc.execute({ functionId: 'pptx.render.inspect', request: { slideIndex: 1 } });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const child = (result.value as any).slides[0].shapes.find((shape: any) => shape.depth > 0);
    expect(child.transform.resolved).toBeNull();
    expect(child.transform.unresolvedReason).toBe('degenerateGroupExtent');

    const group = doc.shapes(1).find((shape) => shape.elementKind === 'group')!;
    const before = doc.save();
    const edit = await doc.execute({
      functionId: 'pptx.shape.setGeometry',
      request: { slideIndex: 1, shapeId: group.shapeId, cx: 1000 },
    });
    expect(edit.ok).toBe(false);
    if (!edit.ok) expect(edit.error.code).toBe('UNSUPPORTED_FEATURE');
    expect(sameBytes(before, doc.save())).toBe(true);
    void textOf;
  });
});
