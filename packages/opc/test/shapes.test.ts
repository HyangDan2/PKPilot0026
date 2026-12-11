/**
 * A105 — 도형 인벤토리 스캐너.
 *
 * 실제 덱(`complex-deck.pptx`)뿐 아니라 손으로 쓴 슬라이드 XML로 placeholder·그룹·
 * 연결선·회전·그림·표를 검증한다(실제 Office 문서에 다 있는 요소들).
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { unzipMap, partText, scanPptxShapes } from '@pkpilot0026/opc';

const FIXTURE = new Uint8Array(
  readFileSync(fileURLToPath(new URL('../../../fixtures/pptx/complex-deck.pptx', import.meta.url))),
);
const PARTS = unzipMap(FIXTURE);

function shapesOf(partName: string) {
  return scanPptxShapes(partText(PARTS.get(partName)!), partName);
}

describe('도형 스캐너 — 실제 덱', () => {
  it('슬라이드 1: 도형 4개, 위치·크기(EMU)·이름·텍스트가 원문과 같다', () => {
    const shapes = shapesOf('ppt/slides/slide1.xml');
    expect(shapes.map((shape) => shape.name)).toEqual(['TextBox 1', 'TextBox 2', 'Rectangle 3', 'Oval 4']);
    expect(shapes.map((shape) => shape.elementKind)).toEqual(['shape', 'shape', 'shape', 'shape']);
    expect(shapes[0]!.geometry).toMatchObject({ x: 640080, y: 1280160, cx: 7863840, cy: 914400 });
    expect(shapes[0]!.text).toBe('Office Standalone');
    expect(shapes[2]!.text).toBe('');
    expect(shapes.every((shape) => shape.shapeId !== null)).toBe(true);
  });

  it('슬라이드 2: 표 graphicFrame은 행/열과 표 URI를 보고한다', () => {
    const shapes = shapesOf('ppt/slides/slide2.xml');
    const table = shapes.find((shape) => shape.elementKind === 'graphicFrame');
    expect(table).toBeDefined();
    expect(table!.table).toEqual({ rows: 5, cols: 3 });
    expect(table!.graphicUri).toContain('/table');
    expect(table!.geometry).toMatchObject({ x: 548640, y: 1097280, cx: 8046720, cy: 2743200 });
    expect(table!.text).toContain('Part group');
  });

  it('슬라이드 4: 차트 graphicFrame은 차트 URI를 보고한다', () => {
    const shapes = shapesOf('ppt/slides/slide4.xml');
    const chart = shapes.find((shape) => shape.elementKind === 'graphicFrame');
    expect(chart!.graphicUri).toContain('/chart');
    expect(chart!.table).toBeNull();
  });

  it('슬라이드 5: 그림은 r:embed 관계 id를 보고한다', () => {
    const shapes = shapesOf('ppt/slides/slide5.xml');
    const pictures = shapes.filter((shape) => shape.elementKind === 'picture');
    expect(pictures).toHaveLength(2);
    expect(pictures[0]!.embedId).toMatch(/^rId\d+$/);
    expect(pictures[0]!.description).toBe('banner.png');
    expect(pictures[0]!.geometry).toMatchObject({ cx: 4206240, cy: 2377440 });
  });
});

const SYNTHETIC = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:cSld><p:spTree>
<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>
<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="100" y="200"/><a:ext cx="3000" cy="400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="2400"/><a:t>Hello</a:t></a:r><a:fld><a:t>Field</a:t></a:fld></a:p><a:p><a:r><a:t>Second</a:t></a:r></a:p></p:txBody></p:sp>
<p:grpSp><p:nvGrpSpPr><p:cNvPr id="3" name="Group 1"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm rot="5400000"><a:off x="10" y="20"/><a:ext cx="100" cy="200"/><a:chOff x="0" y="0"/><a:chExt cx="100" cy="200"/></a:xfrm></p:grpSpPr>
<p:sp><p:nvSpPr><p:cNvPr id="4" name="Child"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="30" y="40"/><a:ext cx="50" cy="60"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Child text</a:t></a:r></a:p></p:txBody></p:sp>
</p:grpSp>
<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="5" name="Connector"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm><a:off x="1" y="2"/><a:ext cx="3" cy="4"/></a:xfrm></p:spPr></p:cxnSp>
<p:pic><p:nvPicPr><p:cNvPr id="6" name="Pic"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId7"/></p:blipFill><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9" cy="9"/></a:xfrm></p:spPr></p:pic>
<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="7" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="5" y="6"/><a:ext cx="700" cy="800"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblGrid><a:gridCol/><a:gridCol/><a:gridCol/></a:tblGrid><a:tr><a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>a</a:t></a:r></a:p></a:txBody></a:tc><a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>b</a:t></a:r></a:p></a:txBody></a:tc><a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>c</a:t></a:r></a:p></a:txBody></a:tc></a:tr><a:tr><a:tc/><a:tc/><a:tc/></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>
</p:spTree></p:cSld></p:sld>`;

describe('도형 스캐너 — 합성 슬라이드', () => {
  const shapes = scanPptxShapes(SYNTHETIC, 'ppt/slides/synthetic.xml');

  it('도형·그룹·연결선·그림·표를 모두 찾는다', () => {
    expect(shapes.map((shape) => [shape.elementKind, shape.shapeId])).toEqual([
      ['shape', '2'],
      ['group', '3'],
      ['shape', '4'],
      ['connector', '5'],
      ['picture', '6'],
      ['graphicFrame', '7'],
    ]);
  });

  it('placeholder·문단·런·텍스트를 문단 단위로 읽는다', () => {
    const title = shapes[0]!;
    expect(title.placeholderType).toBe('title');
    expect(title.paragraphCount).toBe(2);
    expect(title.runCount).toBe(3);
    expect(title.text).toBe('HelloField\nSecond');
    expect(title.geometry).toMatchObject({ x: 100, y: 200, cx: 3000, cy: 400 });
  });

  it('그룹은 회전·자식 깊이·부모 id를 보고한다', () => {
    const group = shapes[1]!;
    expect(group.geometry?.rotation).toBe(90);
    expect(group.depth).toBe(0);
    const child = shapes[2]!;
    expect(child.depth).toBe(1);
    expect(child.parentShapeId).toBe('3');
    expect(child.text).toBe('Child text');
  });

  it('표는 p:xfrm 위치와 행/열을 읽는다', () => {
    const table = shapes[5]!;
    expect(table.table).toEqual({ rows: 2, cols: 3 });
    expect(table.geometry).toMatchObject({ x: 5, y: 6, cx: 700, cy: 800 });
    expect(table.graphicUri).toContain('/table');
  });

  it('원본 오프셋이 요소 경계와 정확히 맞는다', () => {
    for (const shape of shapes) {
      const tagName = shape.elementKind === 'shape' ? 'p:sp' : shape.elementKind === 'group' ? 'p:grpSp' : shape.elementKind === 'picture' ? 'p:pic' : shape.elementKind === 'connector' ? 'p:cxnSp' : 'p:graphicFrame';
      const slice = SYNTHETIC.slice(shape.start, shape.end);
      expect(slice.startsWith(`<${tagName}`)).toBe(true);
      expect(slice.endsWith(`</${tagName}>`)).toBe(true);
    }
  });
});
