/**
 * R1.3 Contract v1.3.0 — PPTX 기본 도형 추가·채우기/선·텍스트 서식 회귀(WO-R13-A).
 *
 * 실제 export 바이트를 다시 열어(save/reopen) 구조·내용을 단언하고, 비대상 파트 바이트 보존을 확인한다.
 */
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { unzipMap } from '@pkpilot0026/opc';
import { PptxDocument } from '@pkpilot0026/pptx';

const fixture = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../../../fixtures/pptx/${name}`, import.meta.url))));
const sha = (bytes: Uint8Array): string => createHash('sha256').update(bytes).digest('hex');
const text = (bytes: Uint8Array): string => new TextDecoder().decode(bytes);

function diffParts(before: Uint8Array, after: Uint8Array): string[] {
  const a = unzipMap(before);
  const b = unzipMap(after);
  const changed: string[] = [];
  for (const [name, bytes] of a) {
    const other = b.get(name);
    if (other === undefined || sha(bytes) !== sha(other)) changed.push(name);
  }
  for (const name of b.keys()) if (!a.has(name)) changed.push(name);
  return changed.sort();
}

describe('R1.3 PPTX 기본 도형·서식 — save/reopen 정합', () => {
  it('pptx.shape.add: 기본 도형을 추가하고 재개방·검증에서 유지된다', async () => {
    const input = fixture('base-deck.pptx');
    const doc = PptxDocument.open(input, { documentId: 'r13-shape-add' });
    const added = await doc.execute<{ shapeId: string; ref: string; partName: string }>({
      functionId: 'pptx.shape.add',
      request: {
        slideIndex: 1,
        prst: 'roundRect',
        x: 914400,
        y: 914400,
        cx: 2743200,
        cy: 1371600,
        rotation: 15,
        text: 'R1.3 Shape',
        fill: '#FF0000',
        line: { color: '#00FF00', widthPt: 2 },
      },
    });
    expect(added.ok).toBe(true);
    if (!added.ok) return;
    expect(added.meta.changedParts).toEqual(['ppt/slides/slide1.xml']);
    expect(added.value.ref.startsWith('pkref1:pptx:shape:')).toBe(true);

    const out = await doc.export();
    expect(diffParts(input, out)).toEqual(['ppt/slides/slide1.xml']);
    const reopened = PptxDocument.open(out, { documentId: 'r13-shape-add-reopen' });
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.validate().stats.danglingRelationships).toEqual([]);
    const xml = text(unzipMap(out).get('ppt/slides/slide1.xml')!);
    expect(xml).toContain(`id="${added.value.shapeId}"`);
    expect(xml).toContain('prst="roundRect"');
    expect(xml).toContain('<a:srgbClr val="FF0000"/>');
    expect(xml).toContain('<a:ln w="25400"><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></a:ln>');
    expect(xml).toContain('R1.3 Shape');
    // 비대상 슬라이드·노트·테마 파트는 바이트 동일
    expect(diffParts(input, out)).not.toContain('ppt/slides/slide2.xml');
  });

  it('채우기·선·텍스트 서식: 저장·재개방 뒤에도 서식이 남고 다른 도형은 그대로다', async () => {
    const input = fixture('base-deck.pptx');
    const doc = PptxDocument.open(input, { documentId: 'r13-format' });
    const added = await doc.execute<{ shapeId: string }>({
      functionId: 'pptx.shape.add',
      request: { slideIndex: 1, prst: 'ellipse', x: 100000, y: 100000, cx: 914400, cy: 914400, text: 'Format me' },
    });
    expect(added.ok).toBe(true);
    if (!added.ok) return;
    const shapeId = added.value.shapeId;

    const fill = await doc.execute<{ changed: boolean }>({
      functionId: 'pptx.shape.setFill',
      request: { slideIndex: 1, shapeId, fill: { kind: 'solid', color: '#112233' } },
    });
    expect(fill.ok).toBe(true);
    if (fill.ok) expect(fill.value.changed).toBe(true);

    const line = await doc.execute<{ changed: boolean }>({
      functionId: 'pptx.shape.setLine',
      request: { slideIndex: 1, shapeId, line: { color: '#445566', widthPt: 3 } },
    });
    expect(line.ok).toBe(true);

    const format = await doc.execute<{ changed: boolean; paragraphs: number; runs: number }>({
      functionId: 'pptx.text.format',
      request: {
        slideIndex: 1,
        shapeId,
        paragraphIndex: 0,
        runIndex: 0,
        align: 'center',
        fontSizePt: 24,
        bold: true,
        italic: true,
        underline: true,
        color: '#AABBCC',
        fontFamily: 'Pretendard',
      },
    });
    expect(format.ok).toBe(true);
    if (format.ok) expect(format.value).toMatchObject({ changed: true, paragraphs: 1, runs: 1 });

    // 두 번째 변경: 채우기 none + 선 none
    const fillNone = await doc.execute({ functionId: 'pptx.shape.setFill', request: { slideIndex: 1, shapeId, fill: { kind: 'none' } } });
    expect(fillNone.ok).toBe(true);
    const lineNone = await doc.execute({ functionId: 'pptx.shape.setLine', request: { slideIndex: 1, shapeId, line: { none: true } } });
    expect(lineNone.ok).toBe(true);

    const out = await doc.export();
    const reopened = PptxDocument.open(out, { documentId: 'r13-format-reopen' });
    expect(reopened.validate().ok).toBe(true);
    const xml = text(unzipMap(out).get('ppt/slides/slide1.xml')!);
    const shapeXml = xml.slice(xml.indexOf(`id="${shapeId}" name=`), xml.indexOf(`id="${shapeId}" name=`) + 1600);
    expect(shapeXml).toContain('<a:prstGeom prst="ellipse">');
    expect(shapeXml).toContain('<a:noFill/>');
    expect(shapeXml).toContain('<a:ln w="38100"><a:noFill/></a:ln>');
    expect(shapeXml).toContain('algn="ctr"');
    expect(shapeXml).toContain('sz="2400"');
    expect(shapeXml).toContain('b="1"');
    expect(shapeXml).toContain('i="1"');
    expect(shapeXml).toContain('u="sng"');
    expect(shapeXml).toContain('<a:srgbClr val="AABBCC"/>');
    expect(shapeXml).toContain('typeface="Pretendard"');
    // 원래 슬라이드 1의 다른 도형 텍스트는 그대로
    expect(xml).toContain('Office Standalone');
    expect(reopened.inspect().objects.some((entry) => entry.object.partName === 'ppt/slides/slide1.xml' && entry.text === 'Format me')).toBe(true);
  });

  it('실패 케이스: 잘못된 색·그림/표 대상·빈 서식 요청은 명시 오류로 거부되고 문서가 변하지 않는다', async () => {
    const input = fixture('complex-deck.pptx');
    const doc = PptxDocument.open(input, { documentId: 'r13-errors' });
    const before = doc.revision.revision;

    const badColor = await doc.execute({
      functionId: 'pptx.shape.setFill',
      request: { slideIndex: 1, shapeId: '2', fill: { kind: 'solid', color: 'red' } },
    });
    expect(badColor.ok).toBe(false);
    if (!badColor.ok) expect(badColor.error.code).toBe('INVALID_REQUEST');

    const emptyFormat = await doc.execute({
      functionId: 'pptx.text.format',
      request: { slideIndex: 1, shapeId: '2' },
    });
    expect(emptyFormat.ok).toBe(false);
    if (!emptyFormat.ok) expect(emptyFormat.error.code).toBe('INVALID_REQUEST');

    const runOnly = await doc.execute({
      functionId: 'pptx.text.format',
      request: { slideIndex: 1, shapeId: '2', runIndex: 0, bold: true },
    });
    expect(runOnly.ok).toBe(false);
    if (!runOnly.ok) expect(runOnly.error.code).toBe('INVALID_REQUEST');

    const missingParagraph = await doc.execute({
      functionId: 'pptx.text.format',
      request: { slideIndex: 1, shapeId: '2', paragraphIndex: 99, align: 'left' },
    });
    expect(missingParagraph.ok).toBe(false);
    if (!missingParagraph.ok) expect(missingParagraph.error.code).toBe('TARGET_NOT_FOUND');

    // complex-deck 표(graphicFrame)에 채우기 시도 → UNSUPPORTED_FEATURE
    const table = doc.inspect().objects.find((entry) => entry.object.kind === 'table' || entry.object.kind === 'graphicFrame');
    if (table && typeof table.object.locator['slideIndex'] === 'number' && typeof table.object.locator['shapeId'] === 'string') {
      const rejected = await doc.execute({
        functionId: 'pptx.shape.setFill',
        request: {
          slideIndex: table.object.locator['slideIndex'],
          shapeId: table.object.locator['shapeId'],
          fill: { kind: 'solid', color: '#000000' },
        },
      });
      expect(rejected.ok).toBe(false);
      if (!rejected.ok) expect(rejected.error.code).toBe('UNSUPPORTED_FEATURE');
    }
    expect(doc.revision.revision).toBe(before);
  });

  it('혼합 run 미편집 스타일·비대상 파트 보존 — 한 run을 서식해도 같은 문단의 다른 run과 다른 슬라이드가 바이트 동일이다', async () => {
    const input = fixture('base-deck.pptx');
    const doc = PptxDocument.open(input, { documentId: 'r13-pptx-preserve-mixed' });
    const beforeXml = text(unzipMap(input).get('ppt/slides/slide3.xml')!);
    const paragraphBefore = /<a:p>(?:(?!<\/a:p>)[\s\S])*?Sprint[\s\S]*?<\/a:p>/.exec(beforeXml)?.[0] ?? '';
    expect(paragraphBefore.length).toBeGreaterThan(0);
    const runsBefore = paragraphBefore.match(/<a:r>[\s\S]*?<\/a:r>/g) ?? [];
    expect(runsBefore).toHaveLength(5);

    // runIndex 1('32')만 서식한다.
    const formatted = await doc.execute<{ changed: boolean; paragraphs: number; runs: number }>({
      functionId: 'pptx.text.format',
      request: {
        slideIndex: 3,
        shapeId: '3',
        paragraphIndex: 0,
        runIndex: 1,
        bold: false,
        italic: true,
        color: '#123456',
        fontSizePt: 22,
        fontFamily: 'Georgia',
      },
    });
    expect(formatted.ok).toBe(true);
    if (formatted.ok) expect(formatted.value).toMatchObject({ changed: true, paragraphs: 1, runs: 1 });

    const out = await doc.export();
    const reopened = PptxDocument.open(out, { documentId: 'r13-pptx-preserve-mixed-reopen' });
    expect(reopened.validate().ok).toBe(true);
    expect(diffParts(input, out)).toEqual(['ppt/slides/slide3.xml']);

    const afterXml = text(unzipMap(out).get('ppt/slides/slide3.xml')!);
    const paragraphAfter = /<a:p>(?:(?!<\/a:p>)[\s\S])*?Sprint[\s\S]*?<\/a:p>/.exec(afterXml)?.[0] ?? '';
    const runsAfter = paragraphAfter.match(/<a:r>[\s\S]*?<\/a:r>/g) ?? [];
    expect(runsAfter).toHaveLength(5);
    // 편집하지 않은 run 0·2·3·4는 바이트 동일하게 남는다.
    for (const index of [0, 2, 3, 4]) {
      expect(runsAfter[index], `run ${index}`).toBe(runsBefore[index]);
    }
    // 편집한 run 1만 새 서식이 반영된다.
    expect(runsAfter[1]).toContain('sz="2200"');
    expect(runsAfter[1]).toContain('i="1"');
    expect(runsAfter[1]).toContain('b="0"');
    expect(runsAfter[1]).toContain('<a:srgbClr val="123456"/>');
    expect(runsAfter[1]).toContain('typeface="Georgia"');
    expect(runsAfter[1]).not.toBe(runsBefore[1]);
    // 다른 문단·도형 텍스트와 차트/노트 파트도 그대로다(diffParts가 slide3만 바뀜을 확인).
    expect(afterXml).toContain('Target run: ');
    expect(unzipMap(out).has('ppt/notesSlides/notesSlide1.xml') || unzipMap(out).size === unzipMap(input).size).toBe(true);
  });

  it('undo/redo가 도형 추가·서식 변경을 원래 상태로 되돌린다', async () => {
    const input = fixture('base-deck.pptx');
    const doc = PptxDocument.open(input, { documentId: 'r13-undo' });
    const before = doc.revision.revision;
    const added = await doc.execute<{ shapeId: string }>({
      functionId: 'pptx.shape.add',
      request: { slideIndex: 1, prst: 'rect', x: 0, y: 0, cx: 100000, cy: 100000, text: 'undo me' },
    });
    expect(added.ok).toBe(true);
    if (!added.ok) return;
    const after = doc.revision.revision;
    const formatted = await doc.execute({
      functionId: 'pptx.text.format',
      request: { slideIndex: 1, shapeId: added.value.shapeId, align: 'right', bold: true },
    });
    expect(formatted.ok).toBe(true);
    expect(doc.revision.revision).not.toBe(after);

    const undo1 = await doc.execute<{ ok: boolean; revisionAfter: string }>({ functionId: 'pptx.history.undo', request: {} });
    expect(undo1.ok).toBe(true);
    if (undo1.ok) expect(undo1.value.revisionAfter).toBe(after);
    const undo2 = await doc.execute<{ ok: boolean; revisionAfter: string }>({ functionId: 'pptx.history.undo', request: {} });
    expect(undo2.ok).toBe(true);
    if (undo2.ok) expect(undo2.value.revisionAfter).toBe(before);
    expect(sha(await doc.export())).toBe(sha(input));

    const redo = await doc.execute({ functionId: 'pptx.history.redo', request: {} });
    expect(redo.ok).toBe(true);
    expect(doc.revision.revision).toBe(after);
  });
});
